#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
个税汇总工具
==================
支持拖拽 Excel/ZIP 文件，利用 LLM 识别非标准表头，自动汇总成标准格式工资表。

依赖安装: pip install PyQt6 pandas openpyxl openai
"""

import sys
import os
import json
import time
import zipfile
import tempfile
import shutil
import re
from datetime import datetime
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Dict, Any, Optional, Tuple
import threading

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from env_config import get_api_config, update_api_config

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QTextEdit, QProgressBar,
    QFileDialog, QMessageBox, QFrame, QDialog, QListWidget, QListWidgetItem,
    QDialogButtonBox, QInputDialog, QCheckBox
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QMimeData, QStandardPaths
from PyQt6.QtGui import QDragEnterEvent, QDropEvent, QFont, QCursor, QIcon, QPixmap

# ============================================================================
# 配置常量
# ============================================================================

TARGET_COLUMNS = [
    "内勤", "单位全称", "月份", "*姓名", "*证件号码", "本期收入", "个税", 
    "补退个税", "实发工资", "银行卡号", "电话号码", "开户行", 
    "基本养老保险费", "基本医疗保险费", "失业保险费", "住房公积金", "大病保险"
]

# 垃圾关键字列表（基于红色标记行特征分析）
DEFAULT_GARBAGE_KEYWORDS = [
    "--", "合计", "总计", "汇总", "小计",
    "开户", "银行", "开户行", "开户名称", "见票付款",
    "备注", "说明", "请贵公司", "地址", "邮寄", "邮编", "业务：",
    "服务费", "体检费", "服装费", "管理费", "工资结余", "结余", "产假",
    "制表", "日期", "签字", "审批", "复核", "单位", "部门", "项目", "类别"
]

# 加载配置时使用的垃圾关键字
GARBAGE_KEYWORDS = []

# 关键字段列表（用于判断是否为真正的空数据行）
KEY_FIELDS = ["*姓名", "*证件号码", "本期收入", "实发工资"]

# ============================================================================
# 数据筛选逻辑
# ============================================================================

def is_empty_value(value):
    """
    判断一个值是否为空值
    """
    s = str(value).strip().lower()
    return not s or s in ["nan", "none", "null", ""]

def is_real_empty_row(row):
    """
    判断一行数据是否为真正的空数据行
    """
    # 检查关键字段是否全为空
    key_fields_empty = True
    for field in KEY_FIELDS:
        if field in row.index:
            if not is_empty_value(row[field]):
                key_fields_empty = False
                break
    
    if not key_fields_empty:
        return False
    
    # 检查整行是否基本为空（除了元数据字段）
    meta_fields = ["内勤", "单位全称", "月份", "来源文件"]
    non_meta_empty = True
    for col in row.index:
        if col not in meta_fields:
            if not is_empty_value(row[col]):
                non_meta_empty = False
                break
    
    return non_meta_empty

def is_garbage_row(row):
    """
    判断一行数据是否为垃圾行（包含用户配置的关键词）
    """
    # 首先检查是否为真正的空数据行（不是垃圾行）
    if is_real_empty_row(row):
        return False
    
    # 使用全局的垃圾关键字列表（从配置加载）
    keywords = GARBAGE_KEYWORDS if GARBAGE_KEYWORDS else DEFAULT_GARBAGE_KEYWORDS
    
    # 检查整行是否包含垃圾关键字 (跳过元数据列)
    metadata_cols = ["来源文件", "内勤", "单位全称", "月份"]
    
    # 首先检查姓名和证件号列（优先级最高）
    target_cols = []
    if "*姓名" in row.index:
        target_cols.append("*姓名")
    if "*证件号码" in row.index:
        target_cols.append("*证件号码")
    
    for col in target_cols:
        value = row[col]
        if not is_empty_value(value):
            value_str = str(value).strip()
            # 支持带空格的变体（如"合  计" → "合计"）
            value_str_no_space = value_str.replace(' ', '')
            for keyword in keywords:
                if keyword in value_str or keyword in value_str_no_space:
                    return True
    
    # 然后检查其他列
    for col in row.index:
        if col in metadata_cols or col in target_cols:
            continue
            
        value = row[col]
        if not is_empty_value(value):
            value_str = str(value).strip()
            value_str_no_space = value_str.replace(' ', '')
            for keyword in keywords:
                if keyword in value_str or keyword in value_str_no_space:
                    return True
    
    # 检查姓名字段是否包含垃圾信息
    if "*姓名" in row.index:
        name_val = row["*姓名"]
        if not is_empty_value(name_val):
            # 智能过滤规则：检查原始文本中是否包含非姓名的特征词
            orig_name = str(name_val).strip()
            orig_name_ns = orig_name.replace(' ', '').replace('　', '')
            invalid_kw = ['姓名', '公司', '开户', '邮寄', '合计', '费', '工资', '社保', '结余', '产假', '--', 'None', '账号', '帐号']
            for kw in invalid_kw:
                if kw in orig_name_ns:
                    return True
            
            clean_s = re.sub(r'[^\u4e00-\u9fa5·]', '', orig_name_ns)
            
            # 正常姓名一般2-15个中文字符
            if len(clean_s) < 2 or len(clean_s) > 15:
                return True
    
    # 检查是否为没有任何关键数据的行
    data_fields = ["*姓名", "*证件号码", "本期收入", "实发工资"]
    has_key_data = False
    for field in data_fields:
        if field in row.index:
            if not is_empty_value(row[field]):
                has_key_data = True
                break
    
    if not has_key_data:
        # 检查除元数据外是否有其他任何有效值
        other_val = False
        for col in row.index:
            if col not in metadata_cols and col != "来源文件":
                if not is_empty_value(row[col]):
                    other_val = True
                    break
        if not other_val:
            return True
            
    return False

def filter_dataframe(df):
    """
    过滤DataFrame中的不合理数据（优化版本：使用apply替代iterrows）
    """
    if df.empty:
        return df
    
    # 使用 df.apply() 替代 iterrows()，性能提升明显
    garbage_mask = df.apply(is_garbage_row, axis=1)
    real_empty_mask = df.apply(is_real_empty_row, axis=1)
    
    # 保留：不是垃圾行 或者 是真正的空行
    mask = ~garbage_mask | real_empty_mask
    
    # 应用过滤掩码
    filtered_df = df[mask].copy()
    
    return filtered_df

DEFAULT_API_BASE, DEFAULT_API_KEY = get_api_config("summary")
DEFAULT_MODEL = ""  # 留空，由智能体自动处理

# ============================================================================
# 配置管理
# ============================================================================

class ConfigManager:
    """持久化配置管理器"""
    
    @staticmethod
    def get_config_path():
        """获取配置文件路径，支持打成 exe 后定位到 exe 同级目录"""
        if getattr(sys, 'frozen', False):
            # 如果是打成 exe (PyInstaller)
            base_dir = os.path.dirname(sys.executable)
        else:
            # 如果是直接运行脚本
            base_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base_dir, "config_summary.json")

    @staticmethod
    def get_log_path():
        """获取日志文件路径，支持打成 exe 后定位到 exe 同级目录"""
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base_dir, "log.txt")

    CONFIG_FILE = get_config_path.__func__()
    LOG_FILE = get_log_path.__func__()
    
    @staticmethod
    def load() -> Dict[str, Any]:
        """加载配置"""
        default_config = {
            "api_base": DEFAULT_API_BASE,
            "api_key": DEFAULT_API_KEY,
            "output_dir": os.path.dirname(ConfigManager.CONFIG_FILE),
            "garbage_keywords": DEFAULT_GARBAGE_KEYWORDS.copy()
        }
        
        config_path = ConfigManager.CONFIG_FILE
        
        # 如果 EXE 同级目录不存在配置，尝试从打包内部读取
        if not os.path.exists(config_path):
            if getattr(sys, 'frozen', False):
                # PyInstaller 运行时将数据解压到 _MEIPASS
                bundle_config = os.path.join(sys._MEIPASS, "config_summary.json")
                if os.path.exists(bundle_config):
                    config_path = bundle_config
                else:
                    return default_config
            else:
                return default_config
            
        try:
            with open(config_path, 'r', encoding='utf-8') as f:
                saved_config = json.load(f)
                # 合并配置，确保所有键都存在
                for k, v in saved_config.items():
                    if k not in ("api_base", "api_key"):
                        default_config[k] = v
                return default_config
        except Exception as e:
            print(f"解析配置文件失败: {e}")
            return default_config
            
    @staticmethod
    def save(config: Dict[str, Any]):
        """保存配置"""
        try:
            update_api_config("summary", config.get("api_base", ""), config.get("api_key", ""))
            safe_config = {k: v for k, v in config.items() if k not in ("api_base", "api_key")}
            config_path = ConfigManager.CONFIG_FILE
            with open(config_path, 'w', encoding='utf-8') as f:
                json.dump(safe_config, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"保存配置文件失败: {e}")

# ============================================================================
# Excel 处理逻辑
# ============================================================================

class ExcelCleaner:
    """Excel 文件清洗器：处理合并单元格、截取数据、脱敏"""
    
    @staticmethod
    def unmerge_and_fill(file_path: str) -> pd.DataFrame:
        """
        读取 Excel 文件，拆分合并单元格并填充值
        支持 .xlsx 和 .xls 格式
        
        Args:
            file_path: Excel 文件路径
            
        Returns:
            处理后的 DataFrame
        """
        file_ext = Path(file_path).suffix.lower()
        
        if file_ext == '.xls':
            # 使用 xlrd 读取旧版 .xls 格式
            return ExcelCleaner._read_xls_file(file_path)
        elif file_ext == '.csv':
            # 读取 CSV 格式
            return ExcelCleaner._read_csv_file(file_path)
        else:
            # 使用 openpyxl 读取 .xlsx 格式
            return ExcelCleaner._read_xlsx_file(file_path)
    
    @staticmethod
    def _read_csv_file(file_path: str) -> pd.DataFrame:
        """读取 CSV 文件，尝试多种常用编码"""
        encodings = ['utf-8', 'gbk', 'gb18030', 'utf-8-sig']
        for enc in encodings:
            try:
                df = pd.read_csv(file_path, encoding=enc, dtype=str)
                # 将 NaN 转换为 ""
                df = df.fillna("")
                return df
            except Exception:
                continue
        
        # 如果所有编码都失败，抛出异常
        raise ValueError(f"无法以常用编码({', '.join(encodings)})读取 CSV 文件: {file_path}")
    
    @staticmethod
    def _format_cell_value(cell: Any) -> str:
        """标准化单元格值：处理 .0、None、NaN、大数科学计数法等"""
        if pd.isna(cell) or cell is None:
            return ""
        
        # 处理数值类型，防止科学计数法 (特别是身份证号和银行卡号)
        if isinstance(cell, (float, int)):
            # 如果是浮点数且没有小数部分，或者是一个非常大的数（可能是ID/卡号）
            # 使用 format(cell, '.0f') 来保留所有数字
            if isinstance(cell, float):
                if cell.is_integer():
                    return format(cell, '.0f')
                # 对于非整数的小数，如果很大，也尝试格式化
                if abs(cell) > 1e10:
                    return format(cell, '.0f')
                return str(cell)
            return str(cell)
            
        s_val = str(cell).strip()
        
        # 过滤 Pandas 产生的 "nan" 字符串
        if s_val.lower() == "nan":
            return ""
            
        # 处理字符串形式的 ".0" (针对已经变成字符串的情况)
        if s_val.endswith(".0"):
            # 如果去掉 ".0" 后是纯数字，则去除
            if s_val[:-2].replace('-','',1).isdigit():
                return s_val[:-2]
                
        return s_val

    @staticmethod
    def _read_xlsx_file(file_path: str) -> pd.DataFrame:
        """使用 openpyxl 读取 .xlsx 文件"""
        wb = load_workbook(file_path, data_only=True)
        ws = wb.active
        
        # 获取所有合并单元格区域
        merged_ranges = list(ws.merged_cells.ranges)
        
        # 记录合并单元格的值
        merge_values = {}
        for merged_range in merged_ranges:
            # 获取合并区域的起始单元格值
            min_row, min_col = merged_range.min_row, merged_range.min_col
            value = ws.cell(row=min_row, column=min_col).value
            
            # 记录这个区域内所有单元格应该有的值
            for row in range(merged_range.min_row, merged_range.max_row + 1):
                for col in range(merged_range.min_col, merged_range.max_col + 1):
                    merge_values[(row, col)] = value
        
        # 读取所有数据 - 显式指定从第一列 (min_col=1) 开始，防止跳过空列
        data = []
        max_col = ws.max_column
        for row_idx, row in enumerate(ws.iter_rows(min_row=1, min_col=1, max_col=max_col), start=1):
            row_data = []
            for col_idx, cell in enumerate(row, start=1):
                # 如果是合并单元格，使用记录的值
                if (row_idx, col_idx) in merge_values:
                    row_data.append(merge_values[(row_idx, col_idx)])
                else:
                    row_data.append(cell.value)
            data.append(row_data)
        
        wb.close()
        
        if not data:
            return pd.DataFrame()
        
        # 使用统一的格式化逻辑
        data_str = [[ExcelCleaner._format_cell_value(cell) for cell in row] for row in data]
        
        # 创建 DataFrame
        df = pd.DataFrame(data_str)
        return df
    
    @staticmethod
    def _read_xls_file(file_path: str) -> pd.DataFrame:
        """使用 xlrd 读取 .xls 文件"""
        try:
            import xlrd
        except ImportError:
            raise ImportError("需要安装 xlrd 库来读取 .xls 文件: pip install xlrd")
        
        wb = xlrd.open_workbook(file_path, formatting_info=True)
        ws = wb.sheet_by_index(0)
        
        # 获取合并单元格信息
        merge_values = {}
        for crange in ws.merged_cells:
            rlo, rhi, clo, chi = crange
            value = ws.cell_value(rlo, clo)
            for row in range(rlo, rhi):
                for col in range(clo, chi):
                    merge_values[(row, col)] = value
        
        # 读取所有数据
        data = []
        for row_idx in range(ws.nrows):
            row_data = []
            for col_idx in range(ws.ncols):
                if (row_idx, col_idx) in merge_values:
                    row_data.append(merge_values[(row_idx, col_idx)])
                else:
                    cell = ws.cell(row_idx, col_idx)
                    value = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            value = xlrd.xldate_as_datetime(value, wb.datemode)
                        except:
                            pass
                    row_data.append(value)
            data.append(row_data)
        
        if not data:
            return pd.DataFrame()
        
        # 使用统一的格式化逻辑
        data_str = [[ExcelCleaner._format_cell_value(cell) for cell in row] for row in data]
        
        df = pd.DataFrame(data_str)
        return df
    
    @staticmethod
    def sanitize_data(df: pd.DataFrame, keep_rows: int = 10, ffill_header: bool = False) -> pd.DataFrame:
        """
        截取前 N 行并脱敏数据
        
        Args:
            df: 原始 DataFrame
            keep_rows: 保留的行数
            ffill_header: 是否对表头区域（前5行）进行横向填充（用于优化多级表头识别）
            
        Returns:
            脱敏后的 DataFrame
        """
        if df.empty:
            return df
        
        # 只保留前 N 行
        df_sample = df.head(keep_rows).copy()
        
        # 横向填充表头（前5行），以便 LLM 理解多级表头
        if ffill_header:
            header_rows = min(5, len(df_sample))
            # 仅对前几行进行横向填充
            df_sample.iloc[:header_rows] = df_sample.iloc[:header_rows].ffill(axis=1)
        
        # 尝试识别表头行（第一行或前几行通常是表头）
        # 简单策略：保留第一行作为表头，其余行脱敏
        
        # 逐单元格处理，避免类型错误
        for col in df_sample.columns:
            for idx in df_sample.index:
                try:
                    value = df_sample.at[idx, col]
                    
                    # 跳过空值
                    if pd.isna(value) or value is None:
                        df_sample.at[idx, col] = ""
                        continue
                    
                    # 安全处理不同类型的值
                    if isinstance(value, (int, float)):
                        if pd.isna(value):
                            df_sample.at[idx, col] = ""
                        else:
                            # 对数值类型数据进行脱敏
                            df_sample.at[idx, col] = "MOCK_DATA"
                    elif isinstance(value, str):
                        # 对字符串类型数据进行分析
                        str_value = value.strip()
                        if ExcelCleaner._is_sensitive_data(str_value, value):
                            df_sample.at[idx, col] = "MOCK_DATA"
                    else:
                        # 对其他类型数据，先转为字符串再处理
                        try:
                            str_value = str(value).strip()
                            if ExcelCleaner._is_sensitive_data(str_value, value):
                                df_sample.at[idx, col] = "MOCK_DATA"
                            else:
                                df_sample.at[idx, col] = str_value
                        except:
                            df_sample.at[idx, col] = ""
                except Exception as e:
                    # 捕获所有异常，确保处理不会中断
                    df_sample.at[idx, col] = ""
        
        # 最后将所有列转换为字符串类型
        for col in df_sample.columns:
            df_sample[col] = df_sample[col].astype(str)
        
        return df_sample
    
    @staticmethod
    def _is_numeric_string(s: str) -> bool:
        """判断字符串是否为数字"""
        try:
            float(s.replace(',', '').replace('¥', '').replace('￥', ''))
            return True
        except:
            return False
    
    @staticmethod
    def _is_sensitive_data(str_value: str, original_value: Any) -> bool:
        """
        判断数据是否为敏感数据（需要脱敏）
        
        敏感数据包括：数字、日期、身份证号、电话号码等
        非敏感数据：表头文字（通常是短文本描述）
        """
        # 纯数字或浮点数
        if isinstance(original_value, (int, float)):
            return True
        
        # 日期类型
        if hasattr(original_value, 'strftime'):
            return True
        
        # 长数字字符串（如身份证、银行卡、电话）
        digits_only = re.sub(r'\D', '', str_value)
        if len(digits_only) >= 6:
            return True
        
        # 包含大量数字的字符串
        if len(digits_only) > len(str_value) * 0.5 and len(str_value) > 3:
            return True
        
        # 货币格式
        if re.match(r'^[¥￥$]?\s*[\d,]+\.?\d*$', str_value):
            return True
        
        # 日期格式字符串
        date_patterns = [
            r'\d{4}[-/年]\d{1,2}[-/月]\d{1,2}',
            r'\d{1,2}[-/]\d{1,2}[-/]\d{2,4}',
        ]
        for pattern in date_patterns:
            if re.search(pattern, str_value):
                return True
        
        return False
    
    @staticmethod
    def extract_creator(df: pd.DataFrame) -> Optional[str]:
        """
        全量搜索（重点关注尾部）提取制表人信息
        通常格式为 "制表人：张三"
        """
        if df.empty:
            return None
        
        # 重点检查最后 30 行
        tail_df = df.tail(30)
        
        # 遍历所有单元格
        for r_idx in range(len(tail_df)):
            for c_idx in range(tail_df.shape[1]):
                val = str(tail_df.iloc[r_idx, c_idx]).strip()
                if "制表" in val:
                    # 使用正则匹配：制表人、制表、以及后面可能的冒号/空格和结果
                    # 允许匹配中间可能有空格的情况，例如 "制表人 ： 张三"
                    match = re.search(r'制表[人]?[:：\s]*\s*(\S+)', val)
                    if match:
                        name = match.group(1).strip()
                        # 排除掉类似于“制表日期”这样的干扰
                        if "日期" not in val and len(name) < 10:
                            return name
        
        # 如果尾部没找到，尝试全第一列搜索代码
        first_col = df.iloc[:, 0].astype(str).tolist()
        for val in first_col:
            if "制表" in val and "日期" not in val:
                match = re.search(r'制表[人]?[:：\s]*\s*(\S+)', val)
                if match: return match.group(1).strip()
                
        return None

    @staticmethod
    def validate_id_card(id_str: str) -> bool:
        """校验身份证号 (18位 + 校验码)"""
        id_str = str(id_str).strip().upper()
        if not re.match(r'^\d{17}[\dX]$', id_str):
            return False
        
        # 权重因子
        weight = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
        # 校验码对应值
        check_code = "10X98765432"
        
        try:
            sum_val = sum(int(id_str[i]) * weight[i] for i in range(17))
            return check_code[sum_val % 11] == id_str[17]
        except:
            return False

    @staticmethod
    def validate_bank_card(card_str: str) -> bool:
        """校验银行卡号 (Luhn 算法, 13-19位)"""
        card_str = re.sub(r'\D', '', str(card_str).strip())
        if not (13 <= len(card_str) <= 19):
            return False
        
        # Luhn 算法
        try:
            digits = [int(d) for d in card_str]
            checksum = digits[-1]
            payload = digits[:-1][::-1]
            
            total = checksum
            for i, digit in enumerate(payload):
                if i % 2 == 0:
                    multiplied = digit * 2
                    total += multiplied if multiplied < 10 else multiplied - 9
                else:
                    total += digit
            return total % 10 == 0
        except:
            return False

    @staticmethod
    def to_json(df: pd.DataFrame) -> str:
        """将 DataFrame 转换为 JSON 字符串"""
        # 将 DataFrame 转为字典列表
        records = df.fillna('').astype(str).values.tolist()
        return json.dumps(records, ensure_ascii=False, indent=2)
    
    @staticmethod
    def get_sandwich_sample(df: pd.DataFrame, head_rows: int = 20, tail_rows: int = 5, max_columns: int = 50) -> Dict[str, Any]:
        """
        **核心修改**: 获取“三明治”样本（头部 + 尾部）
        并进行简单的脱敏处理
        
        Args:
            df: 原始 DataFrame
            head_rows: 头部保留行数
            tail_rows: 尾部保留行数
            max_columns: 最大保留列数，默认50列
        """
        if df.empty:
            return {"error": "Empty Dataframe"}

        # 限制列数，避免LLM输入超出限制
        if len(df.columns) > max_columns:
            # 只保留前max_columns列
            df = df.iloc[:, :max_columns].copy()

        # 如果总行数少于 head + tail，直接发全部
        if len(df) <= (head_rows + tail_rows):
            return {
                "type": "full",
                "data": ExcelCleaner._sanitize_slice(df).values.tolist()
            }
        
        # 提取头部 (包含表头逻辑)
        head_df = df.head(head_rows).copy()
        # 横向填充头部前几行，帮助 AI 识别多级表头
        fill_limit = min(5, len(head_df))
        head_df.iloc[:fill_limit] = head_df.iloc[:fill_limit].ffill(axis=1)
        
        # 提取尾部 (包含制表人/备注)
        tail_df = df.tail(tail_rows).copy()
        
        return {
            "type": "sandwich",
            "head_data": ExcelCleaner._sanitize_slice(head_df).values.tolist(),
            "tail_data": ExcelCleaner._sanitize_slice(tail_df).values.tolist(),
            "total_rows": len(df),
            "total_columns": len(df.columns)
        }
    
    @staticmethod
    def _sanitize_slice(df_slice: pd.DataFrame) -> pd.DataFrame:
        """对切片进行脱敏处理"""
        df_safe = df_slice.copy()
        for col in df_safe.columns:
            for idx in df_safe.index:
                val = str(df_safe.at[idx, col]).strip()
                # 简单脱敏：如果是纯长数字(>6位)或包含“身份证”等字样，替换为 MOCK
                # 实际上 AI 需要看到表头，所以只脱敏看起来像数据的内容
                if ExcelCleaner._is_sensitive(val):
                    df_safe.at[idx, col] = "DATA_MASKED"
        return df_safe
    
    @staticmethod
    def _is_sensitive(val: str) -> bool:
        """判断是否敏感数据"""
        # 排除空值
        if not val: return False
        # 排除可能是表头的短中文
        if re.match(r'^[\u4e00-\u9fa5]{1,10}$', val): return False
        
        # 身份证/手机号 (长数字)
        digits = re.sub(r'\D', '', val)
        if len(digits) > 6: return True
        # 金额 (带小数点的数字)
        if re.match(r'^[¥￥]?\s*[\d,]+\.\d{2}$', val): return True
        return False
    
    @staticmethod
    def aggressive_trim_footer(df: pd.DataFrame, target_columns: list) -> pd.DataFrame:
        """
        激进的底部清洗：不管 AI 说有几行 footer，代码再倒着检查一遍。
        如果倒数第一行包含用户配置的关键词，就切掉，直到遇到有效数据。
        """
        if df.empty:
            return df

        # 1. 确定用于判断有效性的列（优先用姓名，其次用实发工资）
        check_col = "*姓名" if "*姓名" in df.columns else None
        if not check_col and "实发工资" in df.columns:
            check_col = "实发工资"
            
        # 使用用户配置的垃圾关键词
        footer_keywords = GARBAGE_KEYWORDS if GARBAGE_KEYWORDS else DEFAULT_GARBAGE_KEYWORDS

        while len(df) > 0:
            last_idx = df.index[-1]
            row = df.iloc[-1]
            
            # 将整行转为字符串，方便查找关键字
            row_str = row.astype(str).str.cat(sep=" ").strip()
            row_str_no_space = row_str.replace(' ', '')
            
            should_drop = False
            
            # 判断 A: 行中包含 Footer 关键字（支持带空格的变体）
            for keyword in footer_keywords:
                if keyword in row_str or keyword in row_str_no_space:
                    should_drop = True
                    break
            
            # 判断 B: 关键列（如姓名）为空或是关键字
            if not should_drop and check_col:
                val = str(row[check_col]).strip()
                val_no_space = val.replace(' ', '')
                if not val or val.lower() == "nan" or val == "None" or val == "":
                    should_drop = True
                else:
                    # 如果关键列里包含垃圾关键词，也得删
                    for keyword in footer_keywords:
                        if keyword in val or keyword in val_no_space:
                            should_drop = True
                            break
            
            # 判断 C: 纯空行
            if not should_drop and not row_str:
                should_drop = True

            if should_drop:
                df = df.drop(last_idx)
            else:
                # 遇到第一行"正常数据"，停止删除
                break
                
        return df


# ============================================================================
# LLM 交互逻辑
# ============================================================================

class LLMClient:
    """LLM API 客户端 - 使用 requests 直接调用 API"""
    
    def __init__(self, api_key: str, api_base: str = DEFAULT_API_BASE, model: str = DEFAULT_MODEL):
        self.api_key = api_key
        self.api_base = api_base
        self.model = model
    
    def analyze_excel_structure(self, filename: str, json_data: str, max_retries: int = 3) -> Optional[Dict]:
        """
        调用 LLM 分析 Excel 结构
        
        Args:
            filename: 文件名
            json_data: Excel 数据的 JSON 字符串
            max_retries: 最大重试次数
            
        Returns:
            LLM 返回的映射结果字典，失败返回 None
        """
        import time
        
        for retry in range(max_retries):
            try:
                import requests
                import uuid
                
                user_message = f"文件名: {filename}\nExcel 数据片段:\n{json_data}"
                
                # 构建请求头 - 根据积墨 AI 文档格式
                headers = {
                    "Content-Type": "application/json",
                    "Authorization": self.api_key  # 直接传 token，不加 Bearer/Basic 前缀
                }
                
                # 构建请求体 - 根据积墨 AI 文档格式
                payload = {
                    "messages": [
                        {"role": "user", "content": user_message}
                    ],
                    "sessionId": str(uuid.uuid4()),  # 生成唯一会话ID
                    "source": "api",
                    "extra": {}
                }
                
                # 发送请求 - 开启流式模式
                response = requests.post(
                    self.api_base,
                    headers=headers,
                    json=payload,
                    timeout=120,
                    stream=True  # 开启流式响应
                )
                
                if response.status_code != 200:
                    if retry < max_retries - 1:
                        print(f"API 请求失败: {response.status_code} - {response.text}")
                        print(f"正在重试 ({retry + 1}/{max_retries})...")
                        time.sleep(2 ** retry)  # 指数退避
                        continue
                    else:
                        print(f"API 请求失败: {response.status_code} - {response.text}")
                        return None
                
                # 解析 SSE 流式响应
                content = ""
                for line in response.iter_lines():
                    if line:
                        decoded_line = line.decode('utf-8')
                        if decoded_line.startswith('data:'):
                            data_str = decoded_line[5:].strip()
                            if data_str == '[DONE]':
                                break
                            try:
                                data_json = json.loads(data_str)
                                # 提取 content
                                if isinstance(data_json, dict):
                                    if 'choices' in data_json and len(data_json['choices']) > 0:
                                        delta = data_json['choices'][0].get('delta', {})
                                        if 'content' in delta:
                                            content += delta['content']
                                        elif 'message' in data_json['choices'][0]: # 非流式兼容
                                            content += data_json['choices'][0]['message'].get('content', '')
                                    elif 'content' in data_json:
                                        content += data_json['content']
                            except:
                                pass
                
                if not content:
                    if retry < max_retries - 1:
                        print(f"API 返回内容为空")
                        print(f"正在重试 ({retry + 1}/{max_retries})...")
                        time.sleep(2 ** retry)
                        continue
                    else:
                        print(f"API 返回内容为空")
                        return None
                
                content = content.strip()
                
                # 尝试提取 JSON
                result = self._extract_json(content)
                
                if result and self._validate_result(result):
                    result['filename'] = filename
                    
                    # 兼容性处理：将新格式转换为旧格式，以便后续逻辑统一处理
                    if 'header_row_index' in result and 'start_row' not in result:
                        result['start_row'] = result['header_row_index']
                    
                    if 'mapping' in result and 'column_mapping' not in result:
                        result['column_mapping'] = result['mapping']
                    
                    return result
                else:
                    if retry < max_retries - 1:
                        print(f"LLM 返回内容无法解析为 JSON: {content[:200]}")
                        print(f"正在重试 ({retry + 1}/{max_retries})...")
                        time.sleep(2 ** retry)
                        continue
                    else:
                        print(f"LLM 返回内容无法解析为 JSON: {content[:200]}")
                        return None
                        
            except Exception as e:
                if retry < max_retries - 1:
                    print(f"LLM API 调用失败: {e}")
                    print(f"正在重试 ({retry + 1}/{max_retries})...")
                    time.sleep(2 ** retry)
                    continue
                else:
                    print(f"LLM API 调用失败: {e}")
                    return None
    
    @staticmethod
    def _extract_json(text: str) -> Optional[Dict]:
        """从文本中提取 JSON"""
        # 初步尝试解析
        def try_parse(s):
            try:
                return json.loads(s)
            except:
                return None

        # 1. 尝试直接解析
        res = try_parse(text)
        if res and isinstance(res, dict): return res

        # 2. 尝试提取 ```json ``` 代码块
        json_match = re.search(r'```(?:json)?\s*([\s\S]*?)```', text)
        if json_match:
            res = try_parse(json_match.group(1))
            if res and isinstance(res, dict): return res

        # 3. 尝试提取最外层的 { ... }
        brace_match = re.search(r'\{[\s\S]*\}', text)
        if brace_match:
            res = try_parse(brace_match.group(0))
            if res and isinstance(res, dict): return res
            
        return None
    
    @staticmethod
    def _validate_result(result: Dict) -> bool:
        """验证 LLM 返回结果格式，如果不符合基本格式，尝试看是不是多包裹了一层对象"""
        if not isinstance(result, dict):
            return False
        
        def is_valid_mapping(r):
            has_start = 'start_row' in r or 'header_row_index' in r
            has_map = 'column_mapping' in r or 'mapping' in r
            if not has_start or not has_map:
                return False
            mapping = r.get('column_mapping') or r.get('mapping')
            return isinstance(mapping, dict)

        if is_valid_mapping(result):
            return True
            
        # 兼容 LLM 愚蠢的多套了一层 { "Sheet1": { ... } } 的情况 (和金汇总独有的毛病)
        for key, value in result.items():
            if isinstance(value, dict) and is_valid_mapping(value):
                # 把里面的东西提到外层
                result.clear()
                result.update(value)
                return True
                
        return False


# ============================================================================
# 文件处理逻辑
# ============================================================================

class FileProcessor:
    """文件处理器：解压、查找、处理文件"""
    
    # 进度分配（总进度 1000）
    # 按照用户要求：汇总阶段占20%，文件处理阶段占80%
    WEIGHT_COLLECT_FILES = 50          # 收集文件阶段 (5%)
    WEIGHT_PROCESS_FILES = 750         # 处理文件阶段 (75%)
    WEIGHT_AGGREGATE_RESULTS = 200     # 汇总结果阶段 (20%)
    
    def __init__(self, llm_client: LLMClient, progress_callback=None, log_callback=None, stop_flag=None):
        self.llm_client = llm_client
        self.progress_callback = progress_callback
        self.log_callback = log_callback
        self.stop_flag = stop_flag
        self.temp_dirs = []  # 记录临时目录以便清理
        self.log_file_path = ConfigManager.LOG_FILE
        # 进度跟踪
        self.total_progress = 0
        self.max_progress = 1000
        self.excel_files_count = 0
        self.files_processed = 0
        self.progress_lock = threading.Lock()  # 添加线程锁用于进度更新
        self.completed_steps = 0
        # 每次初始化时清空旧日志
        try:
            with open(self.log_file_path, 'w', encoding='utf-8') as f:
                f.write(f"--- {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} 开始汇总任务 ---\n")
        except:
            pass
    
    def log(self, message: str, level: str = "info"):
        """记录日志并发送状态更新
        
        Args:
            message: 日志消息
            level: 日志级别 (debug, info, warning, error)
        """
        # 写入文件
        try:
            with open(self.log_file_path, 'a', encoding='utf-8') as f:
                f.write(f"[{datetime.now().strftime('%H:%M:%S')}] [{level.upper()}] {message}\n")
        except:
            pass
        
        # 只将重要消息发送给 UI
        if self.log_callback and level in ["info", "warning", "error"]:
            self.log_callback(message)
        
        # 只打印重要消息到控制台
        if level in ["info", "warning", "error"]:
            print(f"[{level.upper()}] {message}")
    
    def update_progress(self, value: int, maximum: int = 100):
        """更新进度（兼容旧接口）"""
        with self.progress_lock:
            if self.progress_callback:
                # 计算百分比
                percent = int((value / maximum) * 100) if maximum > 0 else 0
                # 确保百分比在合理范围内
                percent = max(0, min(100, percent))
                # 发送进度更新，包含值、最大值和百分比
                self.progress_callback(value, maximum, percent)
                
    def _advance_progress(self, steps: int, total_steps: int):
        with self.progress_lock:
            self.completed_steps += steps
            if self.progress_callback:
                self.progress_callback(min(self.completed_steps, total_steps), total_steps)
    
    def update_total_progress(self, progress_delta: int):
        """更新总进度"""
        with self.progress_lock:
            self.total_progress += progress_delta
            self.total_progress = max(0, min(self.max_progress, self.total_progress))
            if self.progress_callback:
                self.progress_callback(self.total_progress, self.max_progress)
    
    def set_excel_files_count(self, count: int):
        """设置Excel文件总数"""
        self.excel_files_count = count
    
    def update_file_progress(self, file_index: int, file_stage: int):
        """
        更新单个文件的进度
        
        Args:
            file_index: 文件索引（从0开始）
            file_stage: 文件处理阶段（0-100）
        """
        if self.excel_files_count == 0:
            return
        
        # 计算该文件在总进度中的起始位置
        file_start = self.WEIGHT_COLLECT_FILES
        file_weight = self.WEIGHT_PROCESS_FILES / self.excel_files_count
        current_file_progress = file_start + file_index * file_weight + (file_weight * file_stage / 100)
        
        # 更新总进度，确保进度只能增加
        with self.progress_lock:
            new_progress = int(current_file_progress)
            new_progress = max(0, min(self.max_progress, new_progress))
            if new_progress > self.total_progress:
                self.total_progress = new_progress
                if self.progress_callback:
                    self.progress_callback(self.total_progress, self.max_progress)
    
    def collect_excel_files(self, file_paths: List[str]) -> List[str]:
        """
        收集所有 Excel 文件（解压 ZIP 并递归查找）
        
        Args:
            file_paths: 用户拖入的文件路径列表
            
        Returns:
            所有 Excel 文件路径列表
        """
        excel_files = []
        total_files = len(file_paths)
        
        for idx, file_path in enumerate(file_paths):
            path = Path(file_path)
            
            if path.suffix.lower() == '.zip':
                # 解压 ZIP 文件
                self.log(f"解压 ZIP 文件: {path.name}")
                extracted_dir = self._extract_zip(file_path)
                if extracted_dir:
                    excel_files.extend(self._find_excel_files(extracted_dir))
            elif path.suffix.lower() in ['.xlsx', '.xls', '.csv']:
                excel_files.append(file_path)
            else:
                self.log(f"跳过不支持的文件: {path.name}")
            
            # 更新收集文件阶段的进度
            if total_files > 0:
                collect_progress = int((idx + 1) / total_files * self.WEIGHT_COLLECT_FILES)
                with self.progress_lock:
                    self.total_progress = collect_progress
                    if self.progress_callback:
                        self.progress_callback(self.total_progress, self.max_progress)
        
        # 设置 Excel 文件总数
        self.set_excel_files_count(len(excel_files))
        
        return excel_files
    
    def _extract_zip(self, zip_path: str) -> Optional[str]:
        """解压 ZIP 文件到临时目录"""
        try:
            temp_dir = tempfile.mkdtemp(prefix="salary_summary_")
            self.temp_dirs.append(temp_dir)
            
            with zipfile.ZipFile(zip_path, 'r') as zf:
                # 处理中文文件名编码
                for info in zf.infolist():
                    try:
                        # 尝试修复中文文件名
                        info.filename = info.filename.encode('cp437').decode('gbk')
                    except:
                        pass
                    zf.extract(info, temp_dir)
            
            return temp_dir
        except Exception as e:
            self.log(f"解压失败: {e}")
            return None
    
    def _find_excel_files(self, directory: str) -> List[str]:
        """递归查找目录中的 Excel 文件"""
        excel_files = []
        for root, dirs, files in os.walk(directory):
            # 跳过隐藏目录
            dirs[:] = [d for d in dirs if not d.startswith('.') and not d.startswith('__')]
            
            for file in files:
                if file.lower().endswith(('.xlsx', '.xls', '.csv')) and not file.startswith('~$'):
                    excel_files.append(os.path.join(root, file))
        
        return excel_files
    
    def process_single_file(self, file_path: str, file_index: int = 0) -> Tuple[str, Optional[Dict]]:
        """
        处理单个 Excel 文件
        
        Args:
            file_path: Excel 文件路径
            file_index: 文件索引（用于进度计算）
            
        Returns:
            (文件路径, LLM 分析结果) 元组
        """
        filename = Path(file_path).name
        self.log(f"处理文件: {filename}")
        
        # 初始化该文件的进度
        current_file_progress = 0
        self.update_file_progress(file_index, current_file_progress)
        
        try:
            # 1. 读取并处理合并单元格
            try:
                df = ExcelCleaner.unmerge_and_fill(file_path)
                current_file_progress = 20
                self.update_file_progress(file_index, current_file_progress)
            except Exception as e:
                self.log(f"  ✗ 读取文件失败: {e}")
                return (file_path, None)
            
            if df.empty:
                self.log(f"  ⚠️ 文件为空: {filename}")
                # 返回一个基本的结果对象，包含文件路径和空的metadata
                # 这样在汇总时可以处理这种情况
                empty_result = {
                    'file_path': file_path,
                    'metadata': {},
                    'header_row_index': 0,
                    'mapping': {}
                }
                self.update_file_progress(file_index, 100)
                return (file_path, empty_result)
            
            # 2. 三明治采样 (20头 + 5尾)
            try:
                sample = ExcelCleaner.get_sandwich_sample(df, head_rows=20, tail_rows=20)
                current_file_progress = 40
                self.update_file_progress(file_index, current_file_progress)
            except Exception as e:
                self.log(f"  ✗ 采样处理失败: {e}")
                return (file_path, None)
            
            # 3. 转换为 JSON 格式供 LLM 分析
            try:
                if sample.get("type") == "sandwich":
                    json_data = json.dumps({
                        "HEAD_SECTION (First 20 rows)": sample["head_data"],
                        "TAIL_SECTION (Last 5 rows)": sample["tail_data"],
                        "TOTAL_COLUMNS": sample.get("total_columns", len(df.columns)),
                        "NOTE": "包含所有列数据，包括右侧灰色区域的列"
                    }, ensure_ascii=False)
                else:
                    json_data = json.dumps({
                        "data": sample["data"],
                        "TOTAL_COLUMNS": len(df.columns),
                        "NOTE": "包含所有列数据，包括右侧灰色区域的列"
                    }, ensure_ascii=False)
                current_file_progress = 60
                self.update_file_progress(file_index, current_file_progress)
            except Exception as e:
                self.log(f"  ✗ 转换 JSON 失败: {e}")
                return (file_path, None)
            
            # 4. 调用 LLM 分析
            try:
                result = self.llm_client.analyze_excel_structure(filename, json_data)
                current_file_progress = 90
                self.update_file_progress(file_index, current_file_progress)
            except Exception as e:
                self.log(f"  ✗ LLM 分析失败: {e}")
                return (file_path, None)
            
            if result:
                self.log(f"  ✓ 分析成功: {filename}")
                self.log(f"  LLM 结果: {result}")
                result['file_path'] = file_path
                result['cached_dataframe'] = df
                self.log(f"  Metadata: {result.get('metadata', {})}")
            else:
                self.log(f"  ⚠️ LLM 分析失败: {filename}")
            
            # 文件处理完成
            current_file_progress = 100
            self.update_file_progress(file_index, current_file_progress)
            
            return (file_path, result)
            
        except Exception as e:
            self.log(f"  ✗ 处理失败: {filename} - {e}")
            import traceback
            traceback.print_exc()
            return (file_path, None)
    
    def process_files_parallel(self, excel_files: List[str], max_workers: int = None, stop_flag=None) -> Tuple[List[Dict], List[str]]:
        """
        并行处理多个文件
        
        Args:
            excel_files: Excel 文件路径列表
            max_workers: 最大线程数 (默认根据CPU核心数和文件数量动态计算)
            stop_flag: 停止标志，用于检测用户是否终止处理
            
        Returns:
            (成功的分析结果列表, 失败的文件路径列表)
        """
        import os
        # 动态计算线程池大小
        if max_workers is None:
            # 获取CPU核心数
            cpu_count = os.cpu_count() or 2
            # 计算最大线程数：CPU核心数的2倍，不超过8，且不超过文件数量
            max_workers = min(cpu_count * 2, 8, len(excel_files))
            # 确保至少有1个线程
            max_workers = max(1, max_workers)
        self.log(f"使用线程池大小: {max_workers}")
        results = []
        failed_files = []
        total = len(excel_files)
        completed = 0
        
        # 创建文件索引映射
        file_to_index = {f: i for i, f in enumerate(excel_files)}
        
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = {executor.submit(self.process_single_file, f, file_to_index[f]): f for f in excel_files}
            
            for future in as_completed(futures):
                # 检查是否需要停止
                if stop_flag:
                    self.log("用户终止处理，正在取消所有任务...")
                    # 取消所有未完成的任务
                    for f in futures:
                        if not f.done():
                            f.cancel()
                    break
                
                completed += 1
                # 兼容原有 UI 需要的 update_progress 发送 0-total 逻辑 或 0-max_progress 的逻辑
                # self.update_progress(completed, total) 
                # (暂时不在这发避免覆盖后面 aggregate 逻辑，改为由 process_single_file 内部自己 update_file_progress)
                
                try:
                    file_path, result = future.result()
                    if result:
                        results.append(result)
                    else:
                        failed_files.append(file_path)
                except Exception as e:
                    file_path = futures[future]
                    failed_files.append(file_path)
                    self.log(f"任务执行异常: {e}")
        
        return results, failed_files
    
    def aggregate_results(self, results: List[Dict], output_dir: str, failed_files: List[str] = None, stop_flag=None, filename_base: str = "汇总结果", add_timestamp: bool = True) -> Tuple[Optional[str], int, int, List[str]]:
        """
        汇总所有结果并导出
        
        Args:
            results: LLM 分析结果列表
            output_dir: 输出目录
            failed_files: 失败的文件路径列表
            filename_base: 输出文件名基础部分
            add_timestamp: 是否添加时间戳
            
        Returns:
            (输出文件路径, 成功文件数, 失败文件数, 失败文件路径列表)
        """
        if failed_files is None:
            failed_files = []
        
        self.log("=" * 50)
        self.log(f"开始汇总处理，共 {len(results)} 个文件")
        self.log("=" * 50)
        
        # 初始化汇总阶段进度
        aggregate_start = self.WEIGHT_COLLECT_FILES + self.WEIGHT_PROCESS_FILES
        
        # 检查终止标志
        if stop_flag:
            self.log("处理已被用户终止")
            return None, 0, len(failed_files), failed_files
        
        if not results:
            self.log("没有成功处理的文件，无法汇总")
            return None, 0, len(failed_files), failed_files
        
        success_count = 0
        failure_count = 0
        failure_files = []
        all_dataframes = []  # 收集所有DataFrame，最后一次性合并
        
        total_results = len(results)
        for idx, result in enumerate(results):
                # 检查终止标志
                if stop_flag:
                    self.log("处理已被用户终止")
                    return None, 0, len(failed_files), failed_files
                
                # 更新汇总阶段进度（80% 用于处理各个文件）
                if total_results > 0:
                    aggregate_progress = aggregate_start + int((idx / total_results) * self.WEIGHT_AGGREGATE_RESULTS * 0.8)
                    with self.progress_lock:
                        if aggregate_progress > self.total_progress:
                            self.total_progress = aggregate_progress
                            if self.progress_callback:
                                self.progress_callback(self.total_progress, self.max_progress)
                
                file_path = result.get('file_path')
                filename = Path(file_path).name
                self.log(f"\n[{idx + 1}/{len(results)}] 处理文件: {filename}")
                
                # 优先使用新字段名 header_row_index
                start_row = result.get('header_row_index', result.get('start_row', 0))
                # 优先使用新字段名 mapping
                column_mapping = result.get('mapping', result.get('column_mapping', {}))
                metadata = result.get('metadata', {})
                
                self.log(f"  元数据: {metadata}")
                self.log(f"  起始行: {start_row}")
                
                try:
                    # 检查文件大小
                    max_file_size = 50 * 1024 * 1024  # 50MB
                    if os.path.getsize(file_path) > max_file_size:
                        self.log(f"  ⚠️ 文件过大，跳过处理: {filename}")
                        failure_count += 1
                        failure_files.append(filename)
                        continue
                    
                    self.log(f"  读取完整数据...")
                    
                    # 使用缓存的 DataFrame，避免重复读取
                    if 'cached_dataframe' in result:
                        df_full = result['cached_dataframe']
                        self.log(f"  使用缓存的 DataFrame")
                    else:
                        df_full = ExcelCleaner.unmerge_and_fill(file_path)
                    
                    self.log(f"  原始文件行数: {len(df_full)}")
                    
                    if df_full.empty:
                        self.log(f"  ⚠️ 文件为空: {filename}")
                        # 为空白文件创建一个空的DataFrame，但包含文件信息
                        empty_df = pd.DataFrame(columns=TARGET_COLUMNS)
                        # 填充文件信息
                        empty_df['内勤'] = metadata.get('制表人', '')
                        empty_df['单位全称'] = metadata.get('单位全称', '')
                        empty_df['月份'] = metadata.get('月份', '')
                        empty_df['来源文件'] = filename
                        all_dataframes.append(empty_df)
                        continue
                except Exception as e:
                    self.log(f"  处理文件时出错: {e}")
                    failure_count += 1
                    failure_files.append(filename)
                    continue
                
                # 确保 start_row 是有效的整数
                try:
                    start_row = int(start_row)
                except:
                    start_row = 0
                    self.log(f"  起始行转换失败，使用默认值: 0")
                
                # 获取footer_row_count
                footer_row_count = result.get('footer_row_count', 0)
                try:
                    footer_row_count = int(footer_row_count)
                    # 限制 AI 返回的 footer 行数，防止它误伤有效数据（社保表经常有 9 行之多的错判）
                    if footer_row_count > 3:
                        self.log(f"  ⚠️ AI 建议切除 {footer_row_count} 行底部，由于过大，代码限制为 3 行并依靠内容清洗")
                        footer_row_count = 3
                except:
                    footer_row_count = 0
                    self.log(f"  底部行数转换失败，使用默认值: 0")
                
                # 跳过起始行之前的行，并使用起始行作为表头
                if start_row >= 0 and start_row < len(df_full):
                    # 使用 start_row 行作为表头
                    new_header = df_full.iloc[start_row].astype(str).tolist()
                    # 数据从 start_row + 1 开始，到 len(df_full) - footer_row_count 结束
                    end_row = len(df_full) - footer_row_count
                    if end_row <= start_row + 1:
                        end_row = len(df_full)
                    df_data = df_full.iloc[start_row + 1:end_row].copy()
                    df_data.columns = new_header
                    self.log(f"  使用第 {start_row} 行作为表头，数据从第 {start_row + 1} 行开始，到第 {end_row - 1} 行结束")
                else:
                    # 处理底部无效数据
                    end_row = len(df_full) - footer_row_count
                    if end_row <= 0:
                        end_row = len(df_full)
                    df_data = df_full.iloc[:end_row].copy()
                    self.log(f"  使用默认表头，数据到第 {end_row - 1} 行结束")
                
                # 手动处理重复列名
                new_columns = []
                seen_columns = {}
                for col in df_data.columns:
                    col_str = str(col).strip()
                    if col_str in seen_columns:
                        seen_columns[col_str] += 1
                        new_columns.append(f"{col_str}.{seen_columns[col_str]}")
                    else:
                        seen_columns[col_str] = 0
                        new_columns.append(col_str)
                df_data.columns = new_columns
                
                self.log(f"  处理后列数: {len(df_data.columns)}")
                self.log(f"  处理后前5列: {list(df_data.columns[:5])}")
                
                df_data = df_data.reset_index(drop=True)
                
                # 处理AI返回的字段名不匹配问题
                normalized_mapping = {}
                for key, value in column_mapping.items():
                    if key == "姓名": normalized_mapping["*姓名"] = value
                    elif key == "证件号码": normalized_mapping["*证件号码"] = value
                    else: normalized_mapping[key] = value
                
                # -------------------------------------------------------------------------
                
                self.log(f"  提取数据并应用列映射...")
                
                # -------------------------------------------------------------------------

                # -------------------------------------------------------------------------
                # 核心处理：基于 LLM 返回的索引及其建议名进行映射
                # -------------------------------------------------------------------------
                self.log(f"  正在根据 AI 建议匹配目标列与原始列...")
                
                # 创建一个与目标列数一致的空 DataFrame
                df_final = pd.DataFrame(index=range(len(df_data)), columns=TARGET_COLUMNS)
                
                # 预先清理原始列名
                orig_cols_clean = [str(c).strip() for c in df_data.columns]
                
                for target_col in TARGET_COLUMNS:
                    if target_col == "内勤": continue
                    
                    assigned_idx = None
                    reason = ""
                    
                    # 1. 精确名称匹配 (去除标点和空格的影响)
                    clean_target = target_col.lstrip('*')
                    for idx, orig_header in enumerate(orig_cols_clean):
                        if orig_header == clean_target or orig_header == target_col:
                            assigned_idx = idx
                            reason = "精确匹配"
                            break
                    
                    # 2. AI 建议映射匹配 (如果名称没匹配上，则尝试 AI 提供的索引)
                    if assigned_idx is None and target_col in normalized_mapping:
                        src_idx_hint = normalized_mapping[target_col]
                        if src_idx_hint is not None:
                            try:
                                h_idx = int(src_idx_hint)
                                if 0 <= h_idx < len(df_data.columns):
                                    assigned_idx = h_idx
                                    reason = "AI 索引"
                            except:
                                pass
                                
                    # 执行数据填充
                    if assigned_idx is not None:
                        orig_name = df_data.columns[assigned_idx]
                        self.log(f"    映射: {target_col} <- 索引 {assigned_idx} ('{orig_name}') [{reason}]")
                        df_final[target_col] = df_data.iloc[:, assigned_idx].values
                    else:
                        self.log(f"    ⚠️ 未能匹配目标列: {target_col}")

                # -------------------------------------------------------------------------
                # 填充元数据
                # -------------------------------------------------------------------------
                creator = metadata.get('制表人')
                
                # 逻辑补救：如果 AI 没返回制表人，尝试代码自动提取（搜索全文/尾部）
                if not creator or str(creator).strip() == "":
                    creator = ExcelCleaner.extract_creator(df_full)
                    if creator:
                        self.log(f"    AI 漏识别，通过程序补救提取到制表人: {creator}")
                
                if creator:
                    df_final["内勤"] = creator
                    # 同时剔除姓名列等于制表人的行
                    if "*姓名" in df_final.columns:
                         df_final = df_final[df_final["*姓名"].astype(str).str.strip() != creator]

                if "单位全称" in metadata:
                    df_final["单位全称"] = metadata["单位全称"]
                if "月份" in metadata:
                    df_final["月份"] = metadata["月份"]
                
                df_final['来源文件'] = filename
                
                # 清洗无效行（根据姓名、证件、工资等）
                self.log(f"  清洗无效行 (当前 {len(df_final)} 行)...")
                
                def is_valid_data_row(row):
                    # --- 核心过滤规则 (优先级最高) ---
                    
                    def is_empty_val(v):
                        s = str(v).strip().lower()
                        return not s or s in ["nan", "none", "0", "0.0", "null"]

                    # 1. 提取关键字段
                    name = str(row.get("*姓名", "")).strip()
                    id_card = str(row.get("*证件号码", "")).strip()

                    # 规则 A: 关键字段全空删除规则（放宽）
                    # 只要姓名或证件号码有一个非空即可
                    if is_empty_val(name) and is_empty_val(id_card):
                        return False

                    # 规则 B: 使用用户配置的垃圾关键词过滤
                    keywords = GARBAGE_KEYWORDS if GARBAGE_KEYWORDS else DEFAULT_GARBAGE_KEYWORDS
                    
                    # 检查姓名列
                    if not is_empty_val(name):
                        name_no_space = name.replace(' ', '')
                        for keyword in keywords:
                            if keyword in name or keyword in name_no_space:
                                return False
                    
                    # 检查证件号列
                    if not is_empty_val(id_card):
                        id_card_no_space = id_card.replace(' ', '')
                        for keyword in keywords:
                            if keyword in id_card or keyword in id_card_no_space:
                                return False

                    # 规则 C: 格式校验 (放宽)
                    # 移除姓名正则校验，只检查长度
                    if not is_empty_val(name):
                        if len(name) > 50:
                            return False

                    # 规则 D: 移除数值范围校验，以保留更多数据

                    return True

                # 执行初步有效性过滤
                mask = df_final.apply(is_valid_data_row, axis=1)
                df_final = df_final[mask]
                
                # 显式二次过滤：专门针对“合计”字样的行
                if "*姓名" in df_final.columns:
                    df_final = df_final[~df_final["*姓名"].astype(str).str.contains("合计|汇总|总计")]

                all_dataframes.append(df_final)
                self.log(f"  ✓ 成功提取 {len(df_final)} 行有效数据")
                success_count += 1

        # 一次性合并所有DataFrame
        df_merged = None
        if all_dataframes:
            # 更新进度：合并数据阶段（85%）
            merge_progress = aggregate_start + int(self.WEIGHT_AGGREGATE_RESULTS * 0.85)
            with self.progress_lock:
                if merge_progress > self.total_progress:
                    self.total_progress = merge_progress
                    if self.progress_callback:
                        self.progress_callback(self.total_progress, self.max_progress)
            
            self.log(f"合并所有 {len(all_dataframes)} 个DataFrame...")
            df_merged = pd.concat(all_dataframes, ignore_index=True)
            # 应用数据筛选逻辑
            df_merged = filter_dataframe(df_merged)
        
        # 显示汇总统计信息
        self.log("\n" + "=" * 50)
        self.log(f"汇总处理完成")
        self.log(f"成功: {success_count} 个文件")
        self.log(f"失败: {failure_count} 个文件")
        if failure_files:
            self.log(f"失败文件: {', '.join(failure_files)}")
        self.log("=" * 50)
        
        if df_merged is None or df_merged.empty:
            self.log("没有可汇总的数据")
            total_failure_count = len(failed_files) + failure_count
            return None, 0, total_failure_count, failed_files
        
        # 合并所有数据
        self.log("合并所有数据...")
        
        # 确保列顺序
        final_columns = [col for col in TARGET_COLUMNS if col in df_merged.columns]
        final_columns.append('来源文件')
        df_merged = df_merged[final_columns]
        
        # -------------------------------------------------------------------------
        # 修正汇总后的数据精度问题：手机号、银行卡、证件号不应有小数点，也不应有科学计数法
        # -------------------------------------------------------------------------
        clean_cols = ["电话号码", "银行卡号", "*证件号码"]
        for col in clean_cols:
            if col in df_merged.columns:
                df_merged[col] = df_merged[col].apply(ExcelCleaner._format_cell_value)
        
        # 生成输出文件名
        if add_timestamp:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_filename = f"{filename_base}_{timestamp}.xlsx"
        else:
            output_filename = f"{filename_base}.xlsx"
        output_path = os.path.join(output_dir, output_filename)
        
        # 更新进度：导出阶段（95%）
        export_progress = aggregate_start + int(self.WEIGHT_AGGREGATE_RESULTS * 0.95)
        with self.progress_lock:
            if export_progress > self.total_progress:
                self.total_progress = export_progress
                if self.progress_callback:
                    self.progress_callback(self.total_progress, self.max_progress)
        
        # 导出
        self.log(f"导出到: {output_filename}")
        df_merged.to_excel(output_path, index=False, engine='openpyxl')
        
        # 更新进度到100%
        with self.progress_lock:
            self.total_progress = self.max_progress
            if self.progress_callback:
                self.progress_callback(self.total_progress, self.max_progress)
        
        self.log(f"✓ 汇总完成！共 {len(df_merged)} 行数据")
        
        # 最终失败文件数 = 传入的失败文件数 + 处理过程中的失败数
        total_failure_count = len(failed_files) + failure_count
        
        return output_path, success_count, total_failure_count, failed_files
    
    def cleanup(self):
        """清理临时目录"""
        for temp_dir in self.temp_dirs:
            try:
                shutil.rmtree(temp_dir)
            except:
                pass
        self.temp_dirs.clear()


# ============================================================================
# GUI 界面
# ============================================================================

# ============================================================================
# GUI 增加项: 带删除按钮的文件列表项
# ============================================================================

class FileItemWidget(QWidget):
    """带删除按钮的列表项"""
    removeClicked = pyqtSignal(str) # 发送文件路径以便删除
    
    def __init__(self, file_path: str, parent=None):
        super().__init__(parent)
        self.setMinimumHeight(38)
        self.setMaximumHeight(38)
        self.file_path = file_path
        self.setup_ui()
        
    def setup_ui(self):
        layout = QHBoxLayout(self)
        layout.setContentsMargins(10, 0, 10, 10) # 缩小边距使整体更精致
        layout.setSpacing(10)
        
        # 删除按钮
        self.del_btn = QPushButton("×")
        self.del_btn.setFixedSize(24, 24)
        self.del_btn.setCursor(QCursor(Qt.CursorShape.PointingHandCursor))
        self.del_btn.setStyleSheet("""
            QPushButton {
                background-color: transparent;
                color: #e74c3c;
                border: none;
                font-family: "Microsoft YaHei", "Arial", sans-serif;
                font-size: 14px;
                font-weight: bold;
                padding: 0px;
                margin: 0px;
            }
            QPushButton:hover {
                color: #c0392b; 
                background-color: rgba(52, 73, 94, 0.3);
                border-radius: 2px;
            }
        """)
        self.del_btn.clicked.connect(lambda: self.removeClicked.emit(self.file_path))
        layout.addWidget(self.del_btn)
        
        # 文件名
        name_label = QLabel(Path(self.file_path).name)
        name_label.setFont(QFont("Microsoft YaHei", 10))
        name_label.setStyleSheet("background: transparent; color: inherit;" )
        name_label.setAlignment(Qt.AlignmentFlag.AlignVCenter)
        layout.addWidget(name_label, 1)

class DropArea(QFrame):
    """拖拽区域组件 - 支持拖拽和点击选择文件"""
    
    filesDropped = pyqtSignal(list)
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setCursor(QCursor(Qt.CursorShape.ArrowCursor))
        self.setup_ui()
        self.files = []
    
    def setup_ui(self):
        self.setMinimumSize(400, 150)
        self.setStyleSheet("""
            DropArea {
                border: 3px dashed #2980b9;
                border-radius: 15px;
                background-color: transparent;
            }
            DropArea:hover {
                border-color: #3498db;
                background-color: rgba(44, 62, 80, 0.5);
            }
        """)
        
        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setContentsMargins(5, 5, 5, 5)
        
        # 图标标签
        self.icon_label = QLabel("📁", self)
        self.icon_label.setFont(QFont("Segoe UI Emoji", 36))
        self.icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.icon_label)
        
        # 提示文字
        self.hint_label = QLabel("拖拽文件到这里", self)
        self.hint_label.setFont(QFont("Microsoft YaHei", 11))
        self.hint_label.setStyleSheet("color: #bdc3c7;")
        self.hint_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.hint_label)
        
        # 支持格式提示
        self.format_label = QLabel("支持 .xlsx, .xls, .csv, .zip 格式\n支持多个文件，内容类型为工资表数据", self)
        self.format_label.setFont(QFont("Microsoft YaHei", 9))
        self.format_label.setStyleSheet("color: #95a5a6;")
        self.format_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.format_label)
    
    def set_compact(self, compact: bool):
        """切换紧凑模式"""
        if compact:
            self.icon_label.setVisible(False)
            self.format_label.setVisible(False)
            self.setMinimumHeight(60)
            self.setMaximumHeight(80)
            if self.files:
                self.hint_label.setText(f"已选择 {len(self.files)} 个文件 (拖拽继续添加)")
        else:
            self.icon_label.setVisible(True)
            self.format_label.setVisible(True)
            self.setMinimumHeight(150)
            self.setMaximumHeight(16777215) # 无限制
            if not self.files:
                self.hint_label.setText("拖拽文件到这里")
            else:
                 self.hint_label.setText(f"已选择 {len(self.files)} 个文件")
    
    def mousePressEvent(self, event):
        event.ignore()
    
    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.setStyleSheet("""
                DropArea {
                    border: 3px dashed #3498db;
                    border-radius: 15px;
                    background-color: rgba(44, 62, 80, 0.5);
                }
            """)
    
    def dragLeaveEvent(self, event):
        self.setStyleSheet("""
            DropArea {
                border: 3px dashed #2980b9;
                border-radius: 15px;
                background-color: transparent;
            }
            DropArea:hover {
                border-color: #3498db;
                background-color: rgba(44, 62, 80, 0.5);
            }
        """)
    
    def dropEvent(self, event: QDropEvent):
        self.dragLeaveEvent(None)  # 恢复默认样式
        
        urls = event.mimeData().urls()
        file_paths = []
        
        for url in urls:
            path = url.toLocalFile()
            if path.lower().endswith(('.xlsx', '.xls', '.csv', '.zip')):
                file_paths.append(path)
        
        if file_paths:
            self.add_files(file_paths)
    
    def add_files(self, new_files: list):
        """添加文件（避免重复）"""
        for f in new_files:
            if f not in self.files:
                self.files.append(f)
        
        # 更新状态交给 set_compact 或手动更新
        self.filesDropped.emit(self.files)
    
    def clear(self):
        """清除已选文件"""
        self.files = []
        self.set_compact(False)
        self.hint_label.setText("拖拽文件到这里")
        self.hint_label.setStyleSheet("color: #7f8c8d;")


class ConfigDialog(QDialog):
    """API 配置和筛选规则对话框"""
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("配置")
        self.setMinimumWidth(550)
        self.setMinimumHeight(600)
        # 从父窗口获取当前配置
        self.current_config = parent.config if parent else ConfigManager.load()
        self.setup_ui()
    
    def setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(15)
        
        # API Base URL
        base_label = QLabel("API 地址:")
        base_label.setFont(QFont("Microsoft YaHei", 10))
        layout.addWidget(base_label)
        
        self.api_base_input = QLineEdit()
        self.api_base_input.setPlaceholderText("留空使用默认值")
        # 不预填任何值，只显示占位符提示
        # 用户如果想自定义，自己输入；留空就用默认值
        layout.addWidget(self.api_base_input)
        
        # API Key
        key_label = QLabel("API Key:")
        key_label.setFont(QFont("Microsoft YaHei", 10))
        layout.addWidget(key_label)
        
        self.api_key_input = QLineEdit()
        self.api_key_input.setPlaceholderText("留空使用默认值")
        # 不预填任何值，只显示占位符提示
        # 用户如果想自定义，自己输入；留空就用默认值
        layout.addWidget(self.api_key_input)
        
        # 筛选规则部分
        rules_label = QLabel("筛选规则关键词（包含以下关键词的行将被筛除）:")
        rules_label.setFont(QFont("Microsoft YaHei", 10))
        layout.addWidget(rules_label)
        
        # 规则列表
        self.rules_list = QListWidget()
        self.rules_list.setMinimumHeight(200)
        self.rules_list.setStyleSheet("""
            QListWidget {
                border: 1px solid #bdc3c7;
                border-radius: 8px;
                background-color: #ffffff;
                font-size: 11px;
                color: #2c3e50;
                padding: 4px;
            }
            QListWidget::item {
                padding: 6px 8px;
                border-radius: 4px;
                margin: 2px;
            }
            QListWidget::item:selected {
                background-color: #3498db;
                color: white;
            }
            QListWidget::item:hover:!selected {
                background-color: #ecf0f1;
            }
        """)
        # 加载当前配置的关键词
        keywords = self.current_config.get("garbage_keywords", DEFAULT_GARBAGE_KEYWORDS.copy())
        for kw in keywords:
            self.rules_list.addItem(kw)
        layout.addWidget(self.rules_list)
        
        # 规则操作按钮
        rules_button_layout = QHBoxLayout()
        
        self.add_rule_btn = QPushButton("添加关键词")
        self.add_rule_btn.setStyleSheet("""
            QPushButton {
                padding: 8px 16px;
                background-color: #27ae60;
                color: white;
                border: none;
                border-radius: 6px;
                font-size: 12px;
            }
            QPushButton:hover {
                background-color: #2ecc71;
            }
        """)
        self.add_rule_btn.clicked.connect(self.on_add_rule)
        rules_button_layout.addWidget(self.add_rule_btn)
        
        self.remove_rule_btn = QPushButton("删除选中")
        self.remove_rule_btn.setStyleSheet("""
            QPushButton {
                padding: 8px 16px;
                background-color: #e74c3c;
                color: white;
                border: none;
                border-radius: 6px;
                font-size: 12px;
            }
            QPushButton:hover {
                background-color: #c0392b;
            }
        """)
        self.remove_rule_btn.clicked.connect(self.on_remove_rule)
        rules_button_layout.addWidget(self.remove_rule_btn)
        
        self.reset_rules_btn = QPushButton("重置默认")
        self.reset_rules_btn.setStyleSheet("""
            QPushButton {
                padding: 8px 16px;
                background-color: #f39c12;
                color: white;
                border: none;
                border-radius: 6px;
                font-size: 12px;
            }
            QPushButton:hover {
                background-color: #e67e22;
            }
        """)
        self.reset_rules_btn.clicked.connect(self.on_reset_rules)
        rules_button_layout.addWidget(self.reset_rules_btn)
        
        rules_button_layout.addStretch()
        layout.addLayout(rules_button_layout)
        
        # 按钮
        button_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)
    
    def on_add_rule(self):
        """添加新关键词"""
        dialog = QDialog(self)
        dialog.setWindowTitle("添加关键词")
        dialog.setMinimumWidth(300)
        dialog.setStyleSheet("""
            QDialog { background-color: #2c3e50; }
            QLabel { color: #ecf0f1; }
            QLineEdit {
                background-color: #34495e; color: #ecf0f1;
                border: 1px solid #3498db; border-radius: 6px; padding: 6px 8px;
            }
            QLineEdit:focus { border-color: #3498db; }
            QPushButton {
                background-color: transparent; border: 1px solid #7f8c8d;
                border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
            }
            QPushButton:hover { background-color: #34495e; }
            QPushButton#btn_ok { border: 1px solid #3498db; }
            QPushButton#btn_ok:hover { background-color: #34495e; }
            QPushButton#btn_cancel { border: 1px solid #7f8c8d; }
            QPushButton#btn_cancel:hover { background-color: #34495e; }
        """)
        
        layout = QVBoxLayout(dialog)
        layout.addWidget(QLabel("请输入要添加的筛选关键词:", dialog))
        
        input_edit = QLineEdit(dialog)
        layout.addWidget(input_edit)
        
        button_box = QDialogButtonBox()
        btn_ok = button_box.addButton("确认", QDialogButtonBox.ButtonRole.AcceptRole)
        btn_cancel = button_box.addButton("取消", QDialogButtonBox.ButtonRole.RejectRole)
        btn_ok.setObjectName("btn_ok")
        btn_cancel.setObjectName("btn_cancel")
        button_box.accepted.connect(dialog.accept)
        button_box.rejected.connect(dialog.reject)
        layout.addWidget(button_box)
        
        if dialog.exec() == QDialog.DialogCode.Accepted:
            text = input_edit.text().strip()
            if text:
                self.rules_list.addItem(text)
    
    def on_remove_rule(self):
        """删除选中的关键词"""
        current_item = self.rules_list.currentItem()
        if current_item:
            row = self.rules_list.row(current_item)
            self.rules_list.takeItem(row)
    
    def on_reset_rules(self):
        """重置为默认关键词"""
        msg = QMessageBox(self)
        msg.setWindowTitle("确认重置")
        msg.setText("确定要重置为默认筛选规则吗？\n当前自定义的规则将丢失。")
        msg.setIcon(QMessageBox.Icon.Question)
        msg.setStyleSheet("""
            QMessageBox { background-color: #2c3e50; }
            QLabel { color: #ecf0f1; }
            QPushButton {
                background-color: transparent; border: 1px solid #7f8c8d;
                border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
            }
            QPushButton:hover { background-color: #34495e; }
            QPushButton#btn_ok { border: 1px solid #3498db; }
            QPushButton#btn_ok:hover { background-color: #34495e; }
            QPushButton#btn_cancel { border: 1px solid #7f8c8d; }
            QPushButton#btn_cancel:hover { background-color: #34495e; }
        """)
        cancel_btn = msg.addButton("取消", QMessageBox.ButtonRole.RejectRole)
        cancel_btn.setObjectName("btn_cancel")
        ok_btn = msg.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
        ok_btn.setObjectName("btn_ok")
        msg.setDefaultButton(ok_btn)
        
        if msg.exec() == QMessageBox.DialogCode.Accepted: # exec returns clicked button role? No, exec returns standard button enum if standard buttons used. But with addButton it returns... wait.
            # exec() returns standard button value. With addButton, we check clickedButton().
            pass
            
        if msg.clickedButton() == ok_btn:
            self.rules_list.clear()
            for kw in DEFAULT_GARBAGE_KEYWORDS:
                self.rules_list.addItem(kw)
    
    def get_values(self):
        """获取输入的值"""
        # 获取API配置
        api_base = self.api_base_input.text().strip()
        api_key = self.api_key_input.text().strip()
        
        # 获取筛选规则
        garbage_keywords = []
        for i in range(self.rules_list.count()):
            garbage_keywords.append(self.rules_list.item(i).text())
        
        return api_base, api_key, garbage_keywords



class WorkerThread(QThread):
    """后台处理线程"""
    
    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int, int)
    finished_signal = pyqtSignal(str, int, int, list) # output_path, success_count, failure_count, failed_files
    error_signal = pyqtSignal(str)
    
    def __init__(self, file_paths: List[str], api_key: str, api_base: str, model: str, output_dir: str, filename_base: str = "汇总结果", add_timestamp: bool = True):
        super().__init__()
        self.file_paths = file_paths
        self.api_key = api_key
        self.api_base = api_base
        self.model = model
        self.output_dir = output_dir
        self.filename_base = filename_base
        self.add_timestamp = add_timestamp
        self.stop_flag = False
    
    def stop(self):
        """停止线程"""
        self.stop_flag = True
    
    def run(self):
        try:
            # 创建 LLM 客户端
            llm_client = LLMClient(
                api_key=self.api_key,
                api_base=self.api_base,
                model=self.model
            )
            
            # 创建文件处理器
            processor = FileProcessor(
                llm_client=llm_client,
                progress_callback=lambda v, m, p=0: self.progress_signal.emit(v, m),
                log_callback=lambda msg: self.log_signal.emit(msg),
                stop_flag=self.stop_flag
            )
            
            try:
                # 1. 收集所有 Excel 文件
                self.log_signal.emit("正在扫描文件...")
                
                if self.stop_flag:
                    self.error_signal.emit("处理已被用户终止。")
                    return
                
                excel_files = processor.collect_excel_files(self.file_paths)
                
                if not excel_files:
                    self.error_signal.emit("未找到可处理的 Excel 文件，请检查文件格式。")
                    return
                
                self.log_signal.emit(f"检测到 {len(excel_files)} 个有效文件，准备处理...")
                
                # 2. 并行处理文件
                self.log_signal.emit("开始智能分析文件结构...")
                results, failed_files = processor.process_files_parallel(excel_files, stop_flag=self.stop_flag)
                
                if self.stop_flag:
                    self.error_signal.emit("处理已被用户终止。")
                    return
                
                self.log_signal.emit(f"分析完成：成功处理 {len(results)} 个，失败 {len(failed_files)} 个。")
                
                # 3. 汇总结果
                if results:
                    self.log_signal.emit("正在生成汇总报表...")
                    output_path, success, failure, failed_files = processor.aggregate_results(
                        results, self.output_dir, failed_files, stop_flag=self.stop_flag,
                        filename_base=self.filename_base, add_timestamp=self.add_timestamp
                    )
                    
                    if self.stop_flag:
                        self.error_signal.emit("处理已被用户终止。")
                        return
                    
                    if output_path:
                        self.finished_signal.emit(output_path, success, failure, failed_files)
                    else:
                        if success > 0:
                            self.error_signal.emit("没有可汇总的有效数据，请检查数据源或调整清洗规则。")
                        else:
                            self.error_signal.emit("报表生成失败，请检查输出目录权限。")
                else:
                    self.error_signal.emit("所有文件均处理失败，请检查网络或 API 配置。")
                    
            finally:
                # 清理临时文件
                processor.cleanup()
                
        except Exception as e:
            self.error_signal.emit(f"处理异常: {str(e)}")


class MainWindow(QMainWindow):
    """主窗口"""
    
    def __init__(self):
        super().__init__()
        self.worker = None
        self.last_output_path = None
        # 加载持久化配置
        self.config = ConfigManager.load()
        self.api_base = self.config.get("api_base", DEFAULT_API_BASE)
        self.api_key = self.config.get("api_key", DEFAULT_API_KEY)
        self.output_dir = self.config.get("output_dir", os.path.dirname(ConfigManager.CONFIG_FILE))
        # 输出文件名相关配置
        self.output_filename_base = "汇总结果"  # 输出文件名基础部分
        self.add_timestamp = True  # 是否添加时间戳
        # 加载筛选规则到全局变量
        global GARBAGE_KEYWORDS
        GARBAGE_KEYWORDS = self.config.get("garbage_keywords", DEFAULT_GARBAGE_KEYWORDS.copy())
        
        # 计时器相关
        from PyQt6.QtCore import QTimer
        self.process_timer = QTimer()
        self.process_timer.timeout.connect(self.update_processing_timer)
        self.processing_start_time = 0
        
        self.setup_ui()
    
    def setup_ui(self):
        self.setWindowTitle("个税汇总工具")
        
        # 移除图标区域并禁用其双击关闭功能 (Windows 标准行为)
        # 先获取默认 flag，然后移除 SystemMenuHint，这会隐藏图标
        flags = self.windowFlags()
        flags |= Qt.WindowType.CustomizeWindowHint
        flags &= ~Qt.WindowType.WindowSystemMenuHint
        # 补回最小化、最大化和关闭按钮（防止被 CustomizeWindowHint 移除）
        flags |= Qt.WindowType.WindowMinimizeButtonHint
        flags |= Qt.WindowType.WindowMaximizeButtonHint
        flags |= Qt.WindowType.WindowCloseButtonHint
        self.setWindowFlags(flags)
        
        # 双重保险：设置一个 1x1 透明图标
        transparent_pixmap = QPixmap(1, 1)
        transparent_pixmap.fill(Qt.GlobalColor.transparent)
        self.setWindowIcon(QIcon(transparent_pixmap))
        
        self.setMinimumSize(600, 750)
        self.setStyleSheet("""
            QMainWindow {
                background-color: #2c3e50;
            }
            QLabel {
                color: #ecf0f1;
            }
            QLineEdit {
                padding: 8px 12px;
                border: 2px solid #34495e;
                border-radius: 8px;
                font-size: 13px;
                background-color: #34495e;
                color: #ecf0f1;
            }
            QLineEdit:focus {
                border-color: #3498db;
            }
            QPushButton {
                padding: 12px 24px;
                background-color: #3498db;
                color: white;
                border: none;
                border-radius: 8px;
                font-size: 14px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #2980b9;
            }
            QPushButton:pressed {
                background-color: #2472a4;
            }
            QPushButton:disabled {
                background-color: #bdc3c7;
            }
            QTextEdit {
                border: 2px solid #34495e;
                border-radius: 8px;
                padding: 8px;
                font-family: Consolas, 'Microsoft YaHei';
                font-size: 12px;
                background-color: #1a252f;
                color: #ecf0f1;
            }
            QProgressBar {
                border: 2px solid #34495e;
                border-radius: 8px;
                text-align: center;
                font-weight: bold;
                background-color: #34495e;
                color: #ecf0f1;
            }
            QProgressBar::chunk {
                background-color: #27ae60;
                border-radius: 6px;
            }
            QListWidget {
                border: 1px solid #34495e;
                border-radius: 8px;
                background-color: #34495e;
                font-size: 11px;
                color: #ecf0f1;
            }
            QListWidget::item {
                padding: 4px;
                color: #ecf0f1;
            }
            QListWidget::item:selected {
                background-color: #3498db;
                color: white;
            }
            QMessageBox, QDialog {
                background-color: #2c3e50;
            }
            QMessageBox QLabel, QDialog QLabel {
                color: #ecf0f1;
            }
            QDialog QLineEdit {
                background-color: #34495e;
                color: #ecf0f1;
                border: 1px solid #3498db;
            }
            QMessageBox QPushButton, QDialog QPushButton {
                padding: 8px 20px;
                min-width: 60px;
            }
        """)
        
        # 中央部件
        central = QWidget()
        self.setCentralWidget(central)
        
        layout = QVBoxLayout(central)
        layout.setSpacing(5)
        layout.setContentsMargins(20, 8, 20, 20)
        
        # 顶部栏：配置按钮 + 标题 + 查看日志按钮
        top_layout = QHBoxLayout()
        
        # 配置按钮（左上角）
        self.config_btn = QPushButton("配置")
        self.config_btn.setStyleSheet("""
            QPushButton {
                padding: 8px 16px;
                background-color: #95a5a6;
                font-size: 12px;
                min-width: 80px;
            }
            QPushButton:hover {
                background-color: #7f8c8d;
            }
        """)
        self.config_btn.clicked.connect(self.on_config)
        top_layout.addWidget(self.config_btn)
        
        top_layout.addStretch()
        
        # 标题
        self.title = QLabel("个税汇总工具")
        self.title.setFont(QFont("Microsoft YaHei", 18, QFont.Weight.Bold))
        top_layout.addWidget(self.title)
        
        top_layout.addStretch()
        
        # 查看详细日志按钮 (右上角)
        self.view_log_btn = QPushButton("查看详细日志")
        self.view_log_btn.setStyleSheet("""
            QPushButton {
                padding: 8px 16px;
                background-color: #95a5a6;
                font-size: 12px;
                min-width: 80px;
            }
            QPushButton:hover {
                background-color: #7f8c8d;
            }
        """)
        self.view_log_btn.clicked.connect(self.on_view_log)
        top_layout.addWidget(self.view_log_btn)
        
        layout.addLayout(top_layout)
        
        # --- 中间区域 (可伸展) ---
        middle_container = QWidget()
        middle_layout = QVBoxLayout(middle_container)
        middle_layout.setContentsMargins(0, 0, 0, 5)
        middle_layout.setSpacing(5)
        
        # 拖拽区域
        self.drop_area = DropArea()
        self.drop_area.filesDropped.connect(self.on_files_changed)
        middle_layout.addWidget(self.drop_area)
        
        # 已选文件列表
        self.file_list_label = QLabel("已选文件:")
        self.file_list_label.setFont(QFont("Microsoft YaHei", 10))
        self.file_list_label.setVisible(False)
        middle_layout.addWidget(self.file_list_label)
        
        self.file_list = QListWidget()
        from PyQt6.QtWidgets import QSizePolicy
        self.file_list.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.file_list.setVisible(False)
        middle_layout.addWidget(self.file_list)
        
        # 清除文件按钮
        self.clear_btn = QPushButton("清除文件列表")
        self.clear_btn.setStyleSheet("""
            QPushButton {
                padding: 6px 12px;
                background-color: #e74c3c;
                font-size: 11px;
            }
            QPushButton:hover {
                background-color: #c0392b;
            }
        """)
        self.clear_btn.clicked.connect(self.on_clear_files)
        self.clear_btn.setVisible(False)
        middle_layout.addWidget(self.clear_btn)
        
        # 处理消耗提示
        self.cost_label = QLabel("处理消耗：0")
        self.cost_label.setFont(QFont("Microsoft YaHei", 10))
        self.cost_label.setStyleSheet("color: #e67e22; font-weight: bold;")
        self.cost_label.setVisible(False)
        middle_layout.addWidget(self.cost_label)
        
        # 设置中间区域为主布局中唯一拉伸的部分
        layout.addWidget(middle_container, 1)
        
        # --- 底部区域 (固定在底) ---
        footer_container = QWidget()
        footer_layout = QVBoxLayout(footer_container)
        footer_layout.setContentsMargins(0, 5, 0, 0)
        footer_layout.setSpacing(10)
        
        # 输出目录和文件名区域（分为左右两部分）
        output_container_layout = QHBoxLayout()
        output_container_layout.setAlignment(Qt.AlignmentFlag.AlignBottom)
        
        # 左侧：输出目录部分
        left_output_layout = QVBoxLayout()
        left_output_layout.setSpacing(8)
        left_output_layout.setAlignment(Qt.AlignmentFlag.AlignBottom)
        
        self.output_dir_label = QLabel(f"输出目录: {self.output_dir}")
        self.output_dir_label.setFont(QFont("Microsoft YaHei", 9))
        self.output_dir_label.setStyleSheet("color: #bdc3c7;")
        self.output_dir_label.setWordWrap(True)
        left_output_layout.addWidget(self.output_dir_label)
        
        self.select_dir_btn = QPushButton("选择目录")
        self.select_dir_btn.setStyleSheet("""
            QPushButton {
                padding: 6px 12px;
                background-color: #95a5a6;
                font-size: 11px;
            }
            QPushButton:hover {
                background-color: #7f8c8d;
            }
        """)
        self.select_dir_btn.clicked.connect(self.on_select_output_dir)
        left_output_layout.addWidget(self.select_dir_btn)
        
        output_container_layout.addLayout(left_output_layout, 1)
        
        # 右侧：输出文件名部分
        right_output_layout = QVBoxLayout()
        right_output_layout.setSpacing(8)
        right_output_layout.setAlignment(Qt.AlignmentFlag.AlignBottom)
        
        # 输出文件名显示行（包含标签、文件名和时间戳开关）
        filename_row_layout = QHBoxLayout()
        
        self.output_filename_label = QLabel("输出文件名:")
        self.output_filename_label.setFont(QFont("Microsoft YaHei", 9))
        self.output_filename_label.setStyleSheet("color: #7f8c8d;")
        filename_row_layout.addWidget(self.output_filename_label)
        
        self.output_filename_display = QLabel(self.output_filename_base)
        self.output_filename_display.setFont(QFont("Microsoft YaHei", 9))
        self.output_filename_display.setStyleSheet("color: #2c3e50; font-weight: bold;")
        filename_row_layout.addWidget(self.output_filename_display, 1)
        
        filename_row_layout.addSpacing(10)
        
        # 时间戳标签和复选框
        timestamp_label = QLabel("时间戳")
        timestamp_label.setFont(QFont("Microsoft YaHei", 9))
        timestamp_label.setStyleSheet("color: #7f8c8d;")
        filename_row_layout.addWidget(timestamp_label)
        
        filename_row_layout.addSpacing(5)
        
        self.timestamp_checkbox = QCheckBox()
        self.timestamp_checkbox.setChecked(self.add_timestamp)
        self.timestamp_checkbox.setStyleSheet("""
            QCheckBox::indicator {
                width: 14px;
                height: 14px;
                border: 1px solid #d0d0d0;
                border-radius: 3px;
                background-color: white;
            }
            QCheckBox::indicator:hover {
                border: 1px solid #3498db;
            }
            QCheckBox::indicator:checked {
                background-color: #3498db;
                border: 1px solid #3498db;
            }
        """)
        self.timestamp_checkbox.stateChanged.connect(self.on_timestamp_changed)
        filename_row_layout.addWidget(self.timestamp_checkbox)
        
        right_output_layout.addLayout(filename_row_layout)
        
        # 重命名按钮
        self.rename_btn = QPushButton("重命名输出文件")
        self.rename_btn.setStyleSheet("""
            QPushButton {
                padding: 6px 12px;
                background-color: #95a5a6;
                font-size: 11px;
            }
            QPushButton:hover {
                background-color: #7f8c8d;
            }
        """)
        self.rename_btn.clicked.connect(self.on_rename_output_file)
        right_output_layout.addWidget(self.rename_btn)
        
        output_container_layout.addLayout(right_output_layout, 1)
        
        footer_layout.addLayout(output_container_layout)
        
        # 执行按钮和终止按钮
        button_layout = QHBoxLayout()
        self.execute_btn = QPushButton("开始汇总")
        self.execute_btn.clicked.connect(self.on_execute)
        button_layout.addWidget(self.execute_btn)
        
        self.stop_btn = QPushButton("终止处理")
        self.stop_btn.setEnabled(False)
        self.stop_btn.setStyleSheet("""
            QPushButton {
                padding: 12px 24px;
                background-color: #e74c3c;
                color: white;
                border: none;
                border-radius: 8px;
                font-size: 14px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #c0392b;
            }
            QPushButton:pressed {
                background-color: #a93226;
            }
            QPushButton:disabled {
                background-color: #bdc3c7;
                color: #7f8c8d;
            }
        """)
        self.stop_btn.clicked.connect(self.on_stop)
        button_layout.addWidget(self.stop_btn)
        footer_layout.addLayout(button_layout)
        
        # 生成后的操作按钮
        action_layout = QHBoxLayout()
        self.open_file_btn = QPushButton("打开处理文件")
        self.open_file_btn.setEnabled(False)
        self.open_file_btn.setStyleSheet("""
            QPushButton { background-color: #16a085; font-size: 12px; padding: 10px; }
            QPushButton:hover { background-color: #1abc9c; }
            QPushButton:pressed { background-color: #148f77; }
            QPushButton:disabled { background-color: #bdc3c7; color: #7f8c8d; }
        """)
        self.open_file_btn.clicked.connect(self.on_open_file)
        
        self.open_dir_btn = QPushButton("打开所在目录")
        self.open_dir_btn.setEnabled(False)
        self.open_dir_btn.setStyleSheet("""
            QPushButton { background-color: #f39c12; font-size: 12px; padding: 10px; }
            QPushButton:hover { background-color: #f1c40f; }
            QPushButton:pressed { background-color: #d68910; }
            QPushButton:disabled { background-color: #bdc3c7; color: #7f8c8d; }
        """)
        self.open_dir_btn.clicked.connect(self.on_open_dir)
        
        action_layout.addWidget(self.open_file_btn)
        action_layout.addWidget(self.open_dir_btn)
        footer_layout.addLayout(action_layout)
        
        # 进度条
        self.progress_bar = QProgressBar()
        self.progress_bar.setMinimum(0)
        self.progress_bar.setMaximum(100)
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(False)
        self.progress_bar.setFixedHeight(20)
        # 启用文本显示
        self.progress_bar.setFormat("准备就绪")
        self.progress_bar.setTextVisible(True)
        footer_layout.addWidget(self.progress_bar)
        
        layout.addWidget(footer_container)
    
    def on_view_log(self):
        """打开日志文件"""
        log_path = ConfigManager.LOG_FILE
        if os.path.exists(log_path):
            try:
                os.startfile(os.path.normpath(log_path))
            except Exception as e:
                dialog = QDialog(self)
                dialog.setWindowTitle("提示")
                dialog.setWindowFlags(Qt.WindowType.Dialog | Qt.WindowType.WindowCloseButtonHint)
                dialog.setFixedWidth(250)
                # 使用dialog_style属性设置样式
                if hasattr(self, 'dialog_style'):
                    dialog.setStyleSheet(self.dialog_style)
                else:
                    # 默认样式
                    dialog.setStyleSheet("""
                        QDialog { background-color: #2c3e50; }
                        QLabel { color: #ecf0f1; }
                        QPushButton {
                            background-color: transparent; border: 1px solid #7f8c8d;
                            border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
                        }
                        QPushButton:hover { background-color: #34495e; }
                        QPushButton#btn_ok { border: 1px solid #3498db; }
                        QPushButton#btn_ok:hover { background-color: #3498db; }
                    """)
                layout = QVBoxLayout(dialog)
                text_label = QLabel(f"无法打开日志: {e}", dialog)
                text_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
                text_label.setWordWrap(True)
                layout.addWidget(text_label)
                button_layout = QHBoxLayout()
                button_layout.addStretch()
                btn_ok = QPushButton("确认", dialog)
                btn_ok.setObjectName("btn_ok")
                btn_ok.clicked.connect(dialog.accept)
                button_layout.addWidget(btn_ok)
                button_layout.addStretch()
                layout.addLayout(button_layout)
                dialog.exec()
        else:
            dialog = QDialog(self)
            dialog.setWindowTitle("提示")
            dialog.setWindowFlags(Qt.WindowType.Dialog | Qt.WindowType.WindowCloseButtonHint)
            dialog.setFixedWidth(250)
            # 使用dialog_style属性设置样式
            if hasattr(self, 'dialog_style'):
                dialog.setStyleSheet(self.dialog_style)
            else:
                # 默认样式
                dialog.setStyleSheet("""
                    QDialog { background-color: #2c3e50; }
                    QLabel { color: #ecf0f1; }
                    QPushButton {
                        background-color: transparent; border: 1px solid #7f8c8d;
                        border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
                    }
                    QPushButton:hover { background-color: #34495e; }
                    QPushButton#btn_ok { border: 1px solid #3498db; }
                    QPushButton#btn_ok:hover { background-color: #34495e; }
                """)
            layout = QVBoxLayout(dialog)
            text_label = QLabel("尚未生成日志文件。", dialog)
            text_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            text_label.setWordWrap(True)
            layout.addWidget(text_label)
            button_layout = QHBoxLayout()
            button_layout.addStretch()
            btn_ok = QPushButton("确认", dialog)
            btn_ok.setObjectName("btn_ok")
            btn_ok.clicked.connect(dialog.accept)
            button_layout.addWidget(btn_ok)
            button_layout.addStretch()
            layout.addLayout(button_layout)
            dialog.exec()
    
    def check_write_permission(self, directory: str) -> bool:
        """检查目录是否有写入权限"""
        if not directory or not os.path.exists(directory):
            return False
        
        test_file = os.path.join(directory, f".write_test_{int(time.time())}")
        try:
            with open(test_file, 'w') as f:
                f.write('test')
            os.remove(test_file)
            return True
        except (OSError, PermissionError):
            return False

    def on_config(self):
        """打开配置对话框"""
        dialog = ConfigDialog(self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            runtime_base, runtime_key, garbage_keywords = dialog.get_values()
            
            # 如果用户输入为空，则使用默认值
            config_changed = False
            
            # 处理 API 地址
            if runtime_base:
                if self.api_base != runtime_base:
                    self.api_base = runtime_base
                    self.config["api_base"] = runtime_base
                    config_changed = True
            else:
                if self.api_base != DEFAULT_API_BASE:
                    self.api_base = DEFAULT_API_BASE
                    self.config["api_base"] = DEFAULT_API_BASE
                    config_changed = True
            
            # 处理 API Key
            if runtime_key:
                if self.api_key != runtime_key:
                    self.api_key = runtime_key
                    self.config["api_key"] = runtime_key
                    config_changed = True
            else:
                if self.api_key != DEFAULT_API_KEY:
                    self.api_key = DEFAULT_API_KEY
                    self.config["api_key"] = DEFAULT_API_KEY
                    config_changed = True
            
            # 更新筛选规则
            self.config["garbage_keywords"] = garbage_keywords
            # 更新全局变量
            global GARBAGE_KEYWORDS
            GARBAGE_KEYWORDS = garbage_keywords
            config_changed = True
            
            if config_changed:
                ConfigManager.save(self.config)
                msg = QMessageBox(self)
                msg.setWindowTitle("配置已保存")
                msg.setText("配置已更新并保存。")
                msg.setIcon(QMessageBox.Icon.Information)
                msg.setStyleSheet("""
                    QMessageBox { background-color: #2c3e50; }
                    QLabel { color: #ecf0f1; }
                    QPushButton {
                        background-color: transparent; border: 1px solid #7f8c8d;
                        border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
                    }
                    QPushButton:hover { background-color: #34495e; }
                    QPushButton#btn_ok { border: 1px solid #3498db; }
                    QPushButton#btn_ok:hover { background-color: #34495e; }
                """)
                btn_ok = msg.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
                btn_ok.setObjectName("btn_ok")
                msg.exec()
            else:
                msg = QMessageBox(self)
                msg.setWindowTitle("配置未变")
                msg.setText("未输入任何更改。")
                msg.setIcon(QMessageBox.Icon.Information)
                msg.setStyleSheet("""
                    QMessageBox { background-color: #2c3e50; }
                    QLabel { color: #ecf0f1; }
                    QPushButton {
                        background-color: transparent; border: 1px solid #7f8c8d;
                        border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
                    }
                    QPushButton:hover { background-color: #34495e; }
                    QPushButton#btn_ok { border: 1px solid #3498db; }
                    QPushButton#btn_ok:hover { background-color: #34495e; }
                """)
                btn_ok = msg.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
                btn_ok.setObjectName("btn_ok")
                msg.exec()
            
    def on_select_output_dir(self):
        """选择输出目录"""
        new_dir = QFileDialog.getExistingDirectory(
            self, "选择输出文件夹", self.output_dir,
            QFileDialog.Option.ShowDirsOnly | QFileDialog.Option.DontUseNativeDialog
        )
        if new_dir:
            # 检查权限
            if not self.check_write_permission(new_dir):
                msg = QMessageBox(self)
                msg.setWindowTitle("目录访问受限")
                msg.setText("无法在所选输出目录中写入文件。\n\n请选择一个您有读写权限的文件夹（通常不建议直接保存在 C 盘根目录）。")
                msg.setIcon(QMessageBox.Icon.Critical)
                msg.setStyleSheet("""
                    QMessageBox { background-color: #2c3e50; }
                    QLabel { color: #ecf0f1; }
                    QPushButton {
                        background-color: transparent; border: 1px solid #7f8c8d;
                        border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
                    }
                    QPushButton:hover { background-color: #34495e; }
                    QPushButton#btn_ok { border: 1px solid #3498db; }
                    QPushButton#btn_ok:hover { background-color: #34495e; }
                """)
                btn_ok = msg.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
                btn_ok.setObjectName("btn_ok")
                msg.exec()
                return
                
            self.output_dir = new_dir
            self.output_dir_label.setText(f"输出目录: {self.output_dir}")
            # 保存配置
            self.config["output_dir"] = self.output_dir
            ConfigManager.save(self.config)
    
    def on_rename_output_file(self):
        """重命名输出文件"""
        dialog = QDialog(self)
        dialog.setWindowTitle("重命名输出文件")
        dialog.setMinimumWidth(400)
        # 统一深色样式
        dialog.setStyleSheet("""
            QDialog { background-color: #2c3e50; }
            QLabel { color: #ecf0f1; }
            QLineEdit {
                background-color: #34495e; color: #ecf0f1;
                border: 1px solid #3498db; border-radius: 6px; padding: 6px 8px;
            }
            QLineEdit:focus { border-color: #3498db; }
            QPushButton {
                background-color: transparent; border: 1px solid #7f8c8d;
                border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
            }
            QPushButton:hover { background-color: #34495e; }
            QPushButton#btn_ok { border: 1px solid #3498db; }
            QPushButton#btn_ok:hover { background-color: #34495e; }
            QPushButton#btn_cancel { border: 1px solid #7f8c8d; }
            QPushButton#btn_cancel:hover { background-color: #34495e; }
        """)
        
        layout = QVBoxLayout(dialog)
        
        label = QLabel("请输入输出文件名（不含扩展名）:")
        label.setFont(QFont("Microsoft YaHei", 9))
        layout.addWidget(label)
        
        input_edit = QLineEdit(self.output_filename_base)
        input_edit.setFont(QFont("Microsoft YaHei", 9))
        input_edit.selectAll()
        layout.addWidget(input_edit)
        
        button_box = QDialogButtonBox()
        btn_ok = button_box.addButton("确认", QDialogButtonBox.ButtonRole.AcceptRole)
        btn_cancel = button_box.addButton("取消", QDialogButtonBox.ButtonRole.RejectRole)
        btn_ok.setObjectName("btn_ok")
        btn_cancel.setObjectName("btn_cancel")
        
        button_box.accepted.connect(dialog.accept)
        button_box.rejected.connect(dialog.reject)
        layout.addWidget(button_box)
        
        if dialog.exec() == QDialog.DialogCode.Accepted:
            text = input_edit.text().strip()
            if text:
                self.output_filename_base = text
                self.output_filename_display.setText(self.output_filename_base)
    
    def on_timestamp_changed(self, state):
        """时间戳开关变化"""
        self.add_timestamp = (state == Qt.CheckState.Checked.value)
    
    def on_files_changed(self, files):
        """文件列表变化时更新显示"""
        has_files = len(files) > 0
        self.drop_area.set_compact(has_files)
        
        self.file_list.clear()
        for f in files:
            # 使用自定义 Widget 以支持删除按钮
            item = QListWidgetItem(self.file_list)
            widget = FileItemWidget(f)
            widget.removeClicked.connect(self.on_remove_file)
            item.setSizeHint(widget.sizeHint())
            self.file_list.addItem(item)
            self.file_list.setItemWidget(item, widget)
        
        self.file_list_label.setVisible(has_files)
        self.file_list.setVisible(has_files)
        self.clear_btn.setVisible(has_files)
        self.cost_label.setVisible(has_files)
        # 消耗计算：文件数量 * 5
        self.cost_label.setText(f"处理消耗：{len(files) * 5}")
        
    def on_remove_file(self, file_path):
        """处理单个文件删除"""
        if file_path in self.drop_area.files:
            self.drop_area.files.remove(file_path)
            # 更新 hint 并重新渲染列表
            if not self.drop_area.files:
                self.drop_area.hint_label.setText("拖拽文件到这里")
                self.drop_area.hint_label.setStyleSheet("color: #7f8c8d;")
            else:
                self.drop_area.hint_label.setText(f"已选择 {len(self.drop_area.files)} 个文件")
            self.on_files_changed(self.drop_area.files)
    
    def on_clear_files(self):
        """清除文件列表"""
        self.drop_area.clear()
        self.file_list.clear()
        self.file_list_label.setVisible(False)
        self.file_list.setVisible(False)
        self.clear_btn.setVisible(False)
        self.cost_label.setVisible(False)
        self.cost_label.setText("处理消耗：0")
    
    def custom_msg_box(self, type_str, title, text):
        msg = QMessageBox(self)
        msg.setWindowTitle(title)
        msg.setText(text)
        msg.setStyleSheet("""
            QMessageBox { background-color: #2c3e50; }
            QLabel { color: #ecf0f1; }
            QPushButton {
                background-color: transparent; border: 1px solid #7f8c8d;
                border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
            }
            QPushButton:hover { background-color: #34495e; }
            QPushButton#btn_ok { border: 1px solid #3498db; }
            QPushButton#btn_ok:hover { background-color: #34495e; }
        """)
        
        if type_str == "warning":
            msg.setIcon(QMessageBox.Icon.Warning)
        elif type_str == "critical":
            msg.setIcon(QMessageBox.Icon.Critical)
        else:
            msg.setIcon(QMessageBox.Icon.Information)
            
        btn_ok = msg.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
        btn_ok.setObjectName("btn_ok")
        msg.exec()

    def on_execute(self):
        """执行汇总"""
        # 检查文件
        if not self.drop_area.files:
            self.custom_msg_box("warning", "提示", "请先拖入要处理的文件")
            return
        
        # 弹出确认对话框
        cost = len(self.drop_area.files) * 5  # 消耗计算：文件数量 * 5
        confirm = QMessageBox(self)
        confirm.setWindowTitle("确认处理")
        confirm.setText(f"本次处理会消耗：{cost}次会话次数")
        confirm.setIcon(QMessageBox.Icon.Question)
        confirm.setStyleSheet("""
            QMessageBox { background-color: #2c3e50; }
            QLabel { color: #ecf0f1; }
            QPushButton {
                background-color: transparent; border: 1px solid #7f8c8d;
                border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
            }
            QPushButton:hover { background-color: #34495e; }
            QPushButton#btn_ok { border: 1px solid #3498db; }
            QPushButton#btn_ok:hover { background-color: #34495e; }
            QPushButton#btn_cancel { border: 1px solid #7f8c8d; }
            QPushButton#btn_cancel:hover { background-color: #34495e; }
        """)
        cancel_btn = confirm.addButton("取消", QMessageBox.ButtonRole.RejectRole)
        cancel_btn.setObjectName("btn_cancel")
        ok_btn = confirm.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
        ok_btn.setObjectName("btn_ok")
        confirm.setDefaultButton(ok_btn)
        confirm.exec()
        if confirm.clickedButton() == cancel_btn:
            return
        
        # 检查 API 配置 - 每次执行时重新加载配置文件以确保获取最新数据
        current_config = ConfigManager.load()
        
        # 优先级：1. 当前 session 的 api_key/base (由上一次对话框成功设置) 
        #         2. 配置文件中的内容
        #         3. 默认值 (ConfigManager.load 会在没配置时返回默认)
        api_key = self.api_key or current_config.get("api_key")
        api_base = self.api_base or current_config.get("api_base")
        
        if not api_key:
            msg = QMessageBox(self)
            msg.setWindowTitle("")
            msg.setText("未找到 API Key，请先点击配置进行设置。")
            msg.setIcon(QMessageBox.Icon.Warning)
            msg.setStyleSheet("""
                QMessageBox { background-color: #2c3e50; }
                QLabel { color: #ecf0f1; }
                QPushButton {
                    background-color: transparent; border: 1px solid #7f8c8d;
                    border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
                }
                QPushButton:hover { background-color: #34495e; }
                QPushButton#btn_ok { border: 1px solid #3498db; }
                QPushButton#btn_ok:hover { background-color: #34495e; }
            """)
            btn_ok = msg.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
            btn_ok.setObjectName("btn_ok")
            msg.exec()
            self.on_config()
            return
        
        model = DEFAULT_MODEL
        
        # 使用持久化配置中的输出目录
        output_dir = self.output_dir or current_config.get("output_dir")
        if not output_dir or not os.path.exists(output_dir):
            output_dir = os.path.dirname(ConfigManager.CONFIG_FILE)
            
        # 检查最终输出目录的写入权限
        if not self.check_write_permission(output_dir):
            msg = QMessageBox(self)
            msg.setWindowTitle("目录访问受限")
            msg.setText(f"输出目录无写入权限：\n{output_dir}\n\n请点击“选择目录”选择其他文件夹。")
            msg.setIcon(QMessageBox.Icon.Critical)
            msg.setStyleSheet("""
                QMessageBox { background-color: #2c3e50; }
                QLabel { color: #ecf0f1; }
                QPushButton {
                    background-color: transparent; border: 1px solid #7f8c8d;
                    border-radius: 4px; color: #ecf0f1; padding: 6px 16px; min-width: 60px;
                }
                QPushButton:hover { background-color: #34495e; }
                QPushButton#btn_ok { border: 1px solid #3498db; }
                QPushButton#btn_ok:hover { background-color: #34495e; }
            """)
            btn_ok = msg.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
            btn_ok.setObjectName("btn_ok")
            msg.exec()
            return
        
        # 禁用执行按钮，启用终止按钮
        self.execute_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.progress_bar.setFormat("处理进度: 0%")
        
        # 创建并启动工作线程
        self.worker = WorkerThread(
            file_paths=self.drop_area.files,
            api_key=api_key,
            api_base=api_base,
            model=model,
            output_dir=output_dir,
            filename_base=self.output_filename_base,
            add_timestamp=self.add_timestamp
        )
        
        # self.worker.log_signal.connect(self.on_log) # 移除 UI 日志更新
        self.worker.progress_signal.connect(self.on_progress)
        self.worker.finished_signal.connect(self.on_finished)
        self.worker.error_signal.connect(self.on_error)
        
        # 启动计时器
        self.processing_start_time = time.time()
        self.process_timer.start(100)  # 每 100ms 更新一次
        
        self.worker.start()

    def update_processing_timer(self):
        """更新处理中的按钮文本"""
        elapsed = time.time() - self.processing_start_time
        self.execute_btn.setText(f"处理中（{elapsed:.1f}秒）")
    
    def on_progress(self, value: int, maximum: int):
        """更新进度条"""
        self.progress_bar.setMaximum(maximum)
        self.progress_bar.setValue(value)
        # 计算并显示百分比
        percent = int((value / maximum) * 100) if maximum > 0 else 0
        self.progress_bar.setFormat(f"处理进度: {percent}%")
    
    def on_finished(self, output_path: str, success: int, failure: int, failed_files: list):
        """处理完成"""
        elapsed = time.time() - self.processing_start_time
        self.process_timer.stop()
        self.execute_btn.setText("开始汇总")
        self.execute_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.progress_bar.setValue(self.progress_bar.maximum())
        
        # 启用操作按钮
        self.last_output_path = output_path
        self.open_file_btn.setEnabled(True)
        self.open_dir_btn.setEnabled(True)
        
        # 弹窗显示汇总信息
        summary_msg = f"汇总处理完成（耗时 {elapsed:.1f} 秒）\n\n成功: {success} 个文件\n失败: {failure} 个文件\n\n导出到: {Path(output_path).name}"
        
        # 如果有失败的文件，添加失败文件列表
        if failed_files:
            summary_msg += "\n\n失败文件：\n"
            for failed_file in failed_files:
                summary_msg += f"- {Path(failed_file).name}\n"
        
        self.custom_msg_box("information", "汇总完成", summary_msg)
        
        # 清理已选文件文字
        self.on_clear_files()
        
    def on_open_file(self):
        """打开生成的 Excel"""
        if self.last_output_path and os.path.exists(self.last_output_path):
            try:
                # 规范化 Windows 路径
                path = os.path.normpath(self.last_output_path)
                os.startfile(path)
            except Exception as e:
                self.custom_msg_box("warning", "错误", f"无法打开文件: {e}")
            
    def on_open_dir(self):
        """打开所在目录"""
        if self.last_output_path and os.path.exists(self.last_output_path):
            try:
                # 规范化 Windows 路径
                dir_path = os.path.normpath(os.path.dirname(self.last_output_path))
                os.startfile(dir_path)
            except Exception as e:
                self.custom_msg_box("warning", "错误", f"无法打开目录: {e}")
    
    def on_error(self, error: str):
        """处理错误"""
        self.process_timer.stop()
        self.execute_btn.setText("开始汇总")
        self.execute_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.progress_bar.setValue(0)
        # 弹窗显示错误信息
        self.custom_msg_box("critical", "错误", error)
    
    def closeEvent(self, event):
        """关闭窗口事件"""
        # 如果工作线程正在运行，先终止它
        if hasattr(self, 'worker') and self.worker is not None and self.worker.isRunning():
            self.worker.stop()
            # 等待线程终止，最多等待1秒
            self.worker.wait(1000)
        event.accept()
    
    def on_stop(self):
        """终止处理"""
        if hasattr(self, 'worker') and self.worker is not None and self.worker.isRunning():
            self.worker.stop()
            self.process_timer.stop()
            self.execute_btn.setText("开始汇总")
            self.execute_btn.setEnabled(True)
            self.stop_btn.setEnabled(False)
            self.progress_bar.setValue(0)


# ============================================================================
# 程序入口
# ============================================================================

def main():
    app = QApplication(sys.argv)
    
    # 设置应用样式
    app.setStyle("Fusion")
    
    window = MainWindow()
    window.show()
    
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
