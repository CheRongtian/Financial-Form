#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
代发模版填写工具
==================
支持拖拽 Excel 文件，利用 AI 智能体识别表头，自动转换为建行代发模版格式。

依赖安装: pip install PyQt6 pandas openpyxl requests
"""

import sys
import os
import json
import time
import zipfile
import tempfile
import shutil
import re
import uuid
import threading
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Dict, Any, Optional, Tuple
from decimal import Decimal

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import requests
from requests.adapters import HTTPAdapter
from urllib3.util import retry
from env_config import get_api_config, update_api_config

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QTextEdit, QProgressBar,
    QFileDialog, QMessageBox, QFrame, QDialog, QListWidget, QListWidgetItem,
    QDialogButtonBox, QSizePolicy
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QMimeData, QStandardPaths, QTimer
from PyQt6.QtGui import QDragEnterEvent, QDropEvent, QFont, QCursor, QIcon, QPixmap

# ============================================================================
# 配置常量
# ============================================================================

DEFAULT_API_BASE, DEFAULT_API_KEY = get_api_config("payroll")
DEFAULT_MODEL = ""

# ============================================================================
# 配置管理
# ============================================================================

class ConfigManager:
    """持久化配置管理器"""

    @staticmethod
    def get_config_path():
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base_dir, "config.json")

    @staticmethod
    def get_log_path():
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base_dir, "log.txt")

    CONFIG_FILE = get_config_path.__func__()
    LOG_FILE = get_log_path.__func__()

    @staticmethod
    def load() -> Dict[str, Any]:
        default_config = {
            "api_base": DEFAULT_API_BASE,
            "api_key": DEFAULT_API_KEY,
            "output_dir": os.path.dirname(ConfigManager.CONFIG_FILE)
        }
        config_path = ConfigManager.CONFIG_FILE
        if not os.path.exists(config_path):
            if getattr(sys, 'frozen', False):
                bundle_config = os.path.join(sys._MEIPASS, "config.json")
                if os.path.exists(bundle_config):
                    config_path = bundle_config
                else:
                    return default_config
            else:
                return default_config
        try:
            with open(config_path, 'r', encoding='utf-8') as f:
                saved_config = json.load(f)
                for k, v in saved_config.items():
                    if k not in ("api_base", "api_key"):
                        default_config[k] = v
                return default_config
        except Exception as e:
            print(f"解析配置文件失败: {e}")
            return default_config

    @staticmethod
    def save(config: Dict[str, Any]):
        try:
            update_api_config("payroll", config.get("api_base", ""), config.get("api_key", ""))
            safe_config = {k: v for k, v in config.items() if k not in ("api_base", "api_key")}
            with open(ConfigManager.CONFIG_FILE, 'w', encoding='utf-8') as f:
                json.dump(safe_config, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"保存配置文件失败: {e}")

def get_visible_sheet_names(file_path):
    """获取 Excel 文件中可见的工作表名称列表 (排除隐藏表)"""
    actual_is_xls = is_actual_xls_file(file_path)
    sheet_names = []
    try:
        if actual_is_xls:
            import xlrd
            xls_book = xlrd.open_workbook(file_path)
            # 排除隐藏 (1) 和 非常隐藏 (2)，仅包含可见 (0)
            sheet_names = [s.name for s in xls_book.sheets() if s.visibility == 0]
            xls_book.release_resources()
        else:
            wb = load_workbook(file_path, read_only=False, data_only=True)
            # 仅包含明确标记为可见的sheet，或者sheet_state为None（默认可见）
            sheet_names = [s.title for s in wb.worksheets if s.sheet_state in (None, 'visible')]
            wb.close()
    except Exception as e:
        # 如果获取失败，尝试通过自定义XML解析获取可见sheet
        try:
            with zipfile.ZipFile(file_path, 'r') as z:
                wb_xml = z.read('xl/workbook.xml').decode()
                sheets = re.findall(r'<[^>]*sheet [^>]*>', wb_xml)
                for s in sheets:
                    # 严格过滤隐藏状态
                    if 'state="hidden"' in s or 'state="veryHidden"' in s:
                        continue
                    sheet_name_match = re.search(r'name="([^"]+)"', s)
                    if sheet_name_match:
                        sheet_names.append(sheet_name_match.group(1))
        except:
            # 如果还是失败，尝试通过 pandas 获取所有名称作为兜底
            try:
                xl = pd.ExcelFile(file_path)
                sheet_names = xl.sheet_names
            except:
                pass
    return sheet_names


def is_payroll_sheet(config):
    """判断配置是否为有效的工资表配置"""
    if config is None:
        return False
    mapping = config.get("mapping", {})
    if not mapping:
        return False
    # 检查 mapping 中的值是否不全是 null
    has_non_null = any(v is not None for v in mapping.values())
    return has_non_null


# ============================================================================
# 1.1 逻辑：提取表头结构 JSON
# ============================================================================

def is_actual_xls_file(file_path):
    """检测文件是否为真正的 xls 格式"""
    try:
        with open(file_path, 'rb') as f:
            header = f.read(8)
            return header == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'
    except:
        return False

def extract_header_to_json(data_source_path):
    """
    提取 Excel 文件的前10行数据，返回 JSON 字符串。
    改编自 和金1.1.py 的 extract_header_to_json 函数。
    """
    MAX_COLUMN_LIMIT = 100

    def col_idx_to_letter(idx):
        letter = ''
        while idx > 0:
            idx, remainder = divmod(idx - 1, 26)
            letter = chr(65 + remainder) + letter
        return letter

    def process_single_sheet(sheet_name, data_source_path):
        try:
            # 直接读取前10行数据，不检测数据起始行
            full_df = pd.read_excel(data_source_path, sheet_name=sheet_name, header=None, nrows=10)
            actual_max_column = min(len(full_df.columns), MAX_COLUMN_LIMIT)

            # 构建简化的 JSON 结构，只包含前10行数据
            sheet_json = {
                "rows_data": []
            }

            # 提取前10行数据
            for row_idx in range(len(full_df)):
                row_cells = []
                for col_idx in range(1, actual_max_column + 1):
                    if col_idx - 1 < len(full_df.columns):
                        cell_value = full_df.iloc[row_idx, col_idx - 1]
                        if pd.notna(cell_value):
                            cell_str = str(cell_value).strip()
                            if cell_str:
                                row_cells.append({
                                    "column_index": col_idx,
                                    "column_letter": col_idx_to_letter(col_idx),
                                    "cell_value": cell_str
                                })
                if row_cells:
                    sheet_json["rows_data"].append({"row_index": row_idx + 1, "cells": row_cells})

            return sheet_json
        except Exception as e:
            print(f"处理工作表 {sheet_name} 时出错: {e}")
            return None

    try:
        sheet_names = get_visible_sheet_names(data_source_path)

        all_sheets_json = {}
        for sheet_name in sheet_names:
            sheet_data = process_single_sheet(sheet_name, data_source_path)
            if sheet_data:
                all_sheets_json[sheet_name] = sheet_data

        return json.dumps(all_sheets_json, ensure_ascii=False, indent=2)

    except Exception as e:
        print(f"提取表头结构出错: {e}")
        return None

# ============================================================================
# 1.2 逻辑：建行代发模版转换
# ============================================================================

def clean_json_string(s):
    """清理 JSON 字符串中的代码块标记"""
    s = s.strip()
    s = re.sub(r'^```(?:json)?\s*', '', s)
    s = re.sub(r'\s*```$', '', s)
    return s.strip()

def read_excel_as_text(file_path, filter_sheets=None):
    """自定义 XML 解析器读取 xlsx，解决科学计数法精度问题"""
    def parse_single_sheet(z, ss, sheet_path):
        try:
            data = []
            root = ET.fromstring(z.read(sheet_path.replace('\\', '/')))
            sheet_data = root.find('.//{*}sheetData')
            if sheet_data is None:
                for child in root:
                    if child.tag.endswith('}sheetData'):
                        sheet_data = child
                        break
            if sheet_data is None:
                return pd.DataFrame()

            for row in sheet_data:
                row_dat = {}
                max_c = -1
                for c in row:
                    r = c.get('r')
                    if not r:
                        continue
                    col_part = re.match(r"[A-Z]+", r).group(0)
                    col_idx = 0
                    for char in col_part:
                        col_idx = col_idx * 26 + (ord(char) - 64)
                    col_idx -= 1

                    t = c.get('t', 'n')
                    v_node = None
                    for child in c:
                        if child.tag.endswith('}v'):
                            v_node = child
                        elif child.tag.endswith('}is'):
                            for is_child in child:
                                if is_child.tag.endswith('}t'):
                                    row_dat[col_idx] = is_child.text

                    val = v_node.text if v_node is not None else None
                    if val:
                        if t == 's':
                            val = ss[int(val)] if val.isdigit() and int(val) < len(ss) else val
                        elif t == 'n' and ('E' in val or 'e' in val):
                            try:
                                d = Decimal(val)
                                val = "{:.0f}".format(d) if d % 1 == 0 else str(d)
                            except:
                                pass
                    row_dat[col_idx] = val
                    max_c = max(max_c, col_idx)

                data.append([row_dat.get(i) for i in range(max_c + 1)])

            max_w = max((len(r) for r in data), default=0)
            return pd.DataFrame([r + [None]*(max_w - len(r)) for r in data])
        except Exception as e:
            print(f"解析工作表时出错: {e}")
            return pd.DataFrame()

    try:
        with zipfile.ZipFile(file_path, 'r') as z:
            ss = []
            if 'xl/sharedStrings.xml' in z.namelist():
                root = ET.fromstring(z.read('xl/sharedStrings.xml'))
                ss = [''.join(t.text for t in si.iter() if t.tag.endswith('}t') and t.text)
                      for si in root if si.tag.endswith('}si')]

            wb_xml = z.read('xl/workbook.xml').decode()
            sheets = re.findall(r'<[^>]*sheet [^>]*>', wb_xml)
            rels_xml = z.read('xl/_rels/workbook.xml.rels').decode()

            sheet_data_list = []
            for s in sheets:
                # 严格过滤隐藏状态
                if 'state="hidden"' in s or 'state="veryHidden"' in s:
                    continue
                
                sheet_name_match = re.search(r'name="([^"]+)"', s)
                if not sheet_name_match:
                    continue
                
                sheet_name = sheet_name_match.group(1)
                # 如果指定了过滤列表，且不在其中，则跳过
                if filter_sheets is not None and sheet_name not in filter_sheets:
                    continue

                rid_match = re.search(r'r:id="([^"]+)"', s)
                if rid_match:
                    rid = rid_match.group(1)
                    target_match = re.search(f'Id="{rid}"[^>]*Target="([^"]+)"', rels_xml)
                    if target_match:
                        target = target_match.group(1)
                        path = f"xl/{target}" if not target.startswith('/') else target[1:]
                        df = parse_single_sheet(z, ss, path)
                        sheet_data_list.append((sheet_name, df))

            return sheet_data_list
    except Exception as e:
        print(f"Excel读取错误: {e}")
        return []

def process_single_sheet_data(df_raw, sheet_name, mapping, h_idx):
    """按映射关系将原始数据转换为建行代发模版格式"""
    ccb_cols = [
        "序号（必填）", "账号（必填）", "户名（必填）", "金额（必填）",
        "跨行标识（选填建行填0他行填1）", "行名（跨行业务与联行行号不能同时为空）",
        "联行行号（跨行业务与行名不能同时为空）", "摘要（选填显示在收款账户流水明细中）", "备注（选填）"
    ]
    df_out = pd.DataFrame(columns=ccb_cols)

    if df_raw.empty:
        return df_out

    data_part = df_raw.iloc[h_idx:].reset_index(drop=True)

    def get_by_index(field_name):
        col_idx = mapping.get(field_name)
        if isinstance(col_idx, int) and 0 <= col_idx < data_part.shape[1]:
            return data_part.iloc[:, col_idx]
        return None

    name_series = get_by_index("户名")
    if name_series is not None:
        def clean_name(name):
            if isinstance(name, str):
                if "（" in name:
                    name = name.split("（")[0]
                elif "(" in name:
                    name = name.split("(")[0]
                
                # 智能过滤规则：检查原始文本中是否包含非姓名的特征词
                orig_name = name.replace(' ', '').replace('　', '')
                invalid_keywords = ['姓名', '公司', '开户', '邮寄', '合计', '费', '工资', '社保', '结余', '产假', '--', 'None', '账号', '帐号']
                for kw in invalid_keywords:
                    if kw in orig_name:
                        return "INVALID_NAME_TO_BE_REMOVED"
                
                name = re.sub(r'[^\u4e00-\u9fa5·]', '', name).strip()
                
                # 正常姓名一般2-15个中文字符
                if len(name) < 2 or len(name) > 15:
                    return "INVALID_NAME_TO_BE_REMOVED"
                    
                return name
            return name
        df_out["户名（必填）"] = name_series.apply(clean_name)
    else:
        df_out["户名（必填）"] = ""

    account_series = get_by_index("账号")
    if account_series is not None:
        def convert_account(account):
            if pd.isna(account):
                return ""
            account_str = str(account).strip()
            if 'E' in account_str.upper():
                try:
                    d_val = Decimal(account_str)
                    account_str = "{:.0f}".format(d_val) if d_val % 1 == 0 else "{:f}".format(d_val)
                except:
                    pass
            account_str = ''.join(filter(str.isdigit, account_str))
            return account_str
        df_out["账号（必填）"] = account_series.apply(convert_account)
    else:
        df_out["账号（必填）"] = ""

    bank_code_series = get_by_index("联行行号")
    if bank_code_series is not None:
        def convert_bank_code(code):
            if code is None or pd.isna(code):
                return ""
            code_str = str(code).strip()
            return "" if code_str == "None" else code_str
        df_out["联行行号（跨行业务与行名不能同时为空）"] = bank_code_series.apply(convert_bank_code)
    else:
        df_out["联行行号（跨行业务与行名不能同时为空）"] = ""

    df_out["行名（跨行业务与联行行号不能同时为空）"] = ""
    df_out["跨行标识（选填建行填0他行填1）"] = ""
    df_out["摘要（选填显示在收款账户流水明细中）"] = get_by_index("摘要")

    amount_series = get_by_index("金额")
    if amount_series is not None:
        df_out["金额（必填）"] = pd.to_numeric(amount_series, errors='coerce').fillna(0)
    else:
        df_out["金额（必填）"] = 0.0

    if not df_out.empty:
        df_out = df_out[
            (df_out["账号（必填）"].notna()) & 
            (df_out["账号（必填）"] != "") & 
            (df_out["账号（必填）"].str.isdigit()) &
            (df_out["户名（必填）"] != "INVALID_NAME_TO_BE_REMOVED")
        ].copy()
        df_out["金额（必填）"] = df_out["金额（必填）"].astype(float).round(2)
        df_out = df_out[df_out["金额（必填）"] != 0].copy()
        if len(df_out) > 0:
            df_out["序号（必填）"] = range(1, len(df_out) + 1)

    return df_out

def write_sheet_to_workbook(wb, sheet_name, df_out):
    """将处理后的 DataFrame 写入工作簿的指定工作表"""
    if sheet_name in wb.sheetnames:
        sheet_name = f"{sheet_name}_{len(wb.sheetnames)}"

    ws = wb.create_sheet(title=sheet_name)

    try:
        amount_col_idx = df_out.columns.get_loc("金额（必填）") + 1
        account_col_idx = df_out.columns.get_loc("账号（必填）") + 1
        name_col_idx = df_out.columns.get_loc("户名（必填）") + 1
        bank_code_col_idx = df_out.columns.get_loc("联行行号（跨行业务与行名不能同时为空）") + 1
    except:
        amount_col_idx = 4
        account_col_idx = 2
        name_col_idx = 3
        bank_code_col_idx = 7

    data_rows = list(dataframe_to_rows(df_out, index=False, header=True))
    
    for r_idx, row in enumerate(data_rows, 1):
        ws.append(row)
        if r_idx > 1:
            if amount_col_idx <= len(row) and row[amount_col_idx - 1] is not None:
                try:
                    ws.cell(row=r_idx, column=amount_col_idx).value = float(row[amount_col_idx - 1])
                    ws.cell(row=r_idx, column=amount_col_idx).number_format = '0.00'
                except:
                    pass
            if account_col_idx <= len(row) and row[account_col_idx - 1] is not None:
                try:
                    ws.cell(row=r_idx, column=account_col_idx).value = str(row[account_col_idx - 1])
                    ws.cell(row=r_idx, column=account_col_idx).number_format = '@'
                except:
                    pass
            if name_col_idx <= len(row):
                ws.cell(row=r_idx, column=name_col_idx).number_format = '@'
            if bank_code_col_idx <= len(row) and row[bank_code_col_idx - 1] is not None and row[bank_code_col_idx - 1] != "":
                ws.cell(row=r_idx, column=bank_code_col_idx).number_format = '@'

    # 检查并标记以 0000 结尾的可疑账号
    if not df_out.empty:
        df_0000 = df_out[df_out["账号（必填）"].str.endswith("0000", na=False)].copy()
        if not df_0000.empty:
            start_row = len(df_out) + 3
            ws.cell(row=start_row, column=1, value="请检查以下员工的卡号是否正确")
            header_row = start_row + 1
            for c_idx, col_name in enumerate(df_out.columns, 1):
                ws.cell(row=header_row, column=c_idx, value=col_name)
            data_rows_0000 = list(dataframe_to_rows(df_0000, index=False, header=False))
            for r_idx, row in enumerate(data_rows_0000, header_row + 1):
                ws.append(row)
                if amount_col_idx <= len(row) and row[amount_col_idx - 1] is not None:
                    try:
                        ws.cell(row=r_idx, column=amount_col_idx).value = float(row[amount_col_idx - 1])
                        ws.cell(row=r_idx, column=amount_col_idx).number_format = '0.00'
                    except:
                        pass
                if account_col_idx <= len(row) and row[account_col_idx - 1] is not None:
                    try:
                        ws.cell(row=r_idx, column=account_col_idx).value = str(row[account_col_idx - 1])
                        ws.cell(row=r_idx, column=account_col_idx).number_format = '@'
                    except:
                        pass
                if name_col_idx <= len(row):
                    ws.cell(row=r_idx, column=name_col_idx).number_format = '@'
                if bank_code_col_idx <= len(row) and row[bank_code_col_idx - 1] is not None and row[bank_code_col_idx - 1] != "":
                    ws.cell(row=r_idx, column=bank_code_col_idx).number_format = '@'

def run_conversion(file_path, config, output_path, log_func=None):
    """
    使用 AI 返回的映射配置，将 Excel 文件转换为建行代发模版。
    改编自 和金1.2.py 的 run_conversion 函数。
    """
    def log(msg):
        if log_func:
            log_func(msg)
        print(msg)

    actual_is_xls = is_actual_xls_file(file_path)
    sheet_data_list = []
    visible_sheets = get_visible_sheet_names(file_path)
    log(f"可见工作表: {visible_sheets}")

    if actual_is_xls:
        try:
            log("检测到 xls 格式文件，使用 pandas 读取")
            for sn in visible_sheets:
                try:
                    df_raw = pd.read_excel(file_path, sheet_name=sn, header=None, engine='xlrd')
                    sheet_data_list.append((sn, df_raw))
                except Exception:
                    pass
        except Exception as e:
            log(f"读取 xls 文件错误: {e}")
    else:
        try:
            log("检测到 xlsx 格式文件，使用 pandas 读取")
            for sn in visible_sheets:
                try:
                    df_raw = pd.read_excel(file_path, sheet_name=sn, header=None)
                    sheet_data_list.append((sn, df_raw))
                except Exception:
                    pass
        except Exception as e:
            log(f"读取 xlsx 文件错误: {e}")
            try:
                log("回退到自定义读取器")
                sheet_data_list = read_excel_as_text(file_path, filter_sheets=visible_sheets)
            except Exception as e2:
                log(f"回退读取失败: {e2}")

    if not sheet_data_list:
        log("没有读取到任何工作表数据")
        return None

    wb = Workbook()
    if wb.active:
        wb.remove(wb.active)

    total_rows = 0
    for sheet_name, df_raw in sheet_data_list:
        log(f"处理工作表: {sheet_name}")
        
        # 获取sheet配置
        sheet_config = config.get(sheet_name, {})
        if not sheet_config and config.get("mapping"):
            sheet_config = config
        
        # 检查是否有配置（因为已在之前筛选过，这里做简单检查）
        if not sheet_config:
            log(f"  ✗ 跳过无配置的工作表: {sheet_name}")
            continue
        
        mapping = sheet_config.get("mapping", {})
        h_idx = sheet_config.get("header_row_index", 0)

        if not df_raw.empty:
            log(f"  原始数据行数: {len(df_raw)}")

        df_out = process_single_sheet_data(df_raw, sheet_name, mapping, h_idx)

        if not df_out.empty:
            log(f"  处理后数据行数: {len(df_out)}")
            total_rows += len(df_out)

        write_sheet_to_workbook(wb, sheet_name, df_out)

    try:
        wb.save(output_path)
    except PermissionError:
        now_str = datetime.now().strftime("%H%M%S")
        output_path = output_path.replace(".xlsx", f"_{now_str}.xlsx")
        wb.save(output_path)
        log(f"警告：原文件被占用，已另存为: {output_path}")
    except Exception as e:
        log(f"保存失败：{e}")
        return None

    log(f"处理完成！共 {total_rows} 行数据，文件: {os.path.basename(output_path)}")
    return output_path

# ============================================================================
# LLM 交互逻辑
# ============================================================================

class LLMClient:
    """LLM API 客户端 - 使用 requests 直接调用积墨 AI API"""

    def __init__(self, api_key: str, api_base: str = DEFAULT_API_BASE, model: str = DEFAULT_MODEL):
        self.api_key = api_key
        self.api_base = api_base
        self.model = model

    def analyze_excel_structure(self, filename: str, header_json: str, max_retries: int = 3) -> Optional[Dict]:
        """
        调用 AI 智能体分析 Excel 表头结构，返回列映射配置。

        Args:
            filename: 文件名
            header_json: 1.1 提取的表头结构 JSON 字符串
            max_retries: 最大重试次数

        Returns:
            AI 返回的映射结果字典，失败返回 None
        """
        for retry_num in range(max_retries):
            try:
                user_message = f"文件名: {filename}\n表头结构:\n{header_json}"

                headers = {
                    "Content-Type": "application/json",
                    "Authorization": self.api_key
                }

                payload = {
                    "messages": [
                        {"role": "user", "content": user_message}
                    ],
                    "sessionId": str(uuid.uuid4()),
                    "source": "api",
                    "extra": {}
                }

                response = requests.post(
                    self.api_base,
                    headers=headers,
                    json=payload,
                    timeout=120,
                    stream=True
                )

                if response.status_code != 200:
                    if retry_num < max_retries - 1:
                        print(f"API 请求失败: {response.status_code} - {response.text}")
                        print(f"正在重试 ({retry_num + 1}/{max_retries})...")
                        time.sleep(2 ** retry_num)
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
                                if isinstance(data_json, dict):
                                    if 'choices' in data_json and len(data_json['choices']) > 0:
                                        delta = data_json['choices'][0].get('delta', {})
                                        if 'content' in delta:
                                            content += delta['content']
                                        elif 'message' in data_json['choices'][0]:
                                            content += data_json['choices'][0]['message'].get('content', '')
                                    elif 'content' in data_json:
                                        content += data_json['content']
                            except:
                                pass

                if not content:
                    if retry_num < max_retries - 1:
                        print(f"API 返回内容为空，正在重试 ({retry_num + 1}/{max_retries})...")
                        time.sleep(2 ** retry_num)
                        continue
                    else:
                        print(f"API 返回内容为空")
                        return None

                content = content.strip()

                # 尝试提取 JSON
                result = self._extract_json(content)

                if result and isinstance(result, dict):
                    return result
                else:
                    if retry_num < max_retries - 1:
                        print(f"AI 返回内容无法解析为 JSON: {content[:200]}")
                        print(f"正在重试 ({retry_num + 1}/{max_retries})...")
                        time.sleep(2 ** retry_num)
                        continue
                    else:
                        print(f"AI 返回内容无法解析为 JSON: {content[:200]}")
                        return None

            except Exception as e:
                if retry_num < max_retries - 1:
                    print(f"LLM API 调用失败: {e}")
                    print(f"正在重试 ({retry_num + 1}/{max_retries})...")
                    time.sleep(2 ** retry_num)
                    continue
                else:
                    print(f"LLM API 调用失败: {e}")
                    return None

    @staticmethod
    def _extract_json(text: str) -> Optional[Dict]:
        """从文本中提取 JSON"""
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

        # 3. 尝试提取 { } 内容
        brace_match = re.search(r'\{[\s\S]*\}', text)
        if brace_match:
            res = try_parse(brace_match.group(0))
            if res and isinstance(res, dict): return res

        # 如果提取出的结果多包裹了一层对象，尝试脱壳
        if res and isinstance(res, dict):
            for key, value in res.items():
                if isinstance(value, dict) and ('mapping' in value or 'header_row_index' in value):
                    return res  # 可能是有多个sheet的情形, 保留外层

        return res


# ============================================================================
# 文件处理逻辑
# ============================================================================

class FileProcessor:
    """文件处理器：负责 1.1→AI→1.2 的完整管线"""
    
    # 进度分配（总进度 1000）
    # 按照用户要求：文件收集阶段5%，文件处理阶段75%，结果汇总阶段20%
    WEIGHT_COLLECT_FILES = 50          # 收集文件阶段 (5%)
    WEIGHT_PROCESS_FILES = 750         # 处理文件阶段 (75%)
    WEIGHT_AGGREGATE_RESULTS = 200     # 汇总结果阶段 (20%)
    MAX_PROGRESS = 1000

    def __init__(self, llm_client: LLMClient, output_dir: str, progress_callback=None, log_callback=None):
        self.llm_client = llm_client
        self.output_dir = output_dir
        self.progress_callback = progress_callback
        self.log_callback = log_callback
        self.temp_dirs = []
        self.log_file_path = ConfigManager.LOG_FILE
        self.progress_lock = threading.Lock()  # 添加线程锁用于进度更新
        self.completed_steps = 0
        self.total_progress = 0  # 当前总进度
        self.excel_files_count = 0  # Excel文件总数
        try:
            with open(self.log_file_path, 'w', encoding='utf-8') as f:
                f.write(f"--- {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} 开始代发模版处理任务 ---\n")
        except:
            pass

    def log(self, message: str, level: str = "info"):
        try:
            with open(self.log_file_path, 'a', encoding='utf-8') as f:
                f.write(f"[{datetime.now().strftime('%H:%M:%S')}] [{level.upper()}] {message}\n")
        except:
            pass
        if self.log_callback and level in ["info", "warning", "error"]:
            self.log_callback(message)
        if level in ["info", "warning", "error"]:
            print(f"[{level.upper()}] {message}")

    def update_progress(self, value: int, maximum: int = 100):
        """更新进度，确保进度只能增加"""
        with self.progress_lock:  # 使用线程锁确保进度更新的线程安全性
            # 确保进度值在合理范围内
            value = max(0, min(maximum, value))
            # 只有当新进度大于当前进度时才更新
            if value > self.total_progress:
                self.total_progress = value
                if self.progress_callback:
                    self.progress_callback(self.total_progress, self.MAX_PROGRESS)

    def _advance_progress(self, steps: int, total_steps: int):
        """推进进度，使用新的基于权重的进度计算"""
        with self.progress_lock:
            self.completed_steps += steps
            # 计算当前进度百分比
            if total_steps > 0:
                progress_percent = self.completed_steps / total_steps
                # 映射到文件处理阶段的权重范围
                progress_value = self.WEIGHT_COLLECT_FILES + int(progress_percent * self.WEIGHT_PROCESS_FILES)
                self.update_progress(progress_value, self.MAX_PROGRESS)

    def _update_file_progress(self, file_index: int, total_files: int, file_stage_percent: int):
        """
        更新单个文件的进度
        
        Args:
            file_index: 文件索引（从0开始）
            total_files: 文件总数
            file_stage_percent: 当前文件的处理进度（0-100）
        """
        if total_files == 0:
            return
        
        # 计算该文件在总进度中的起始位置
        file_start = self.WEIGHT_COLLECT_FILES
        file_weight = self.WEIGHT_PROCESS_FILES / total_files
        current_file_progress = file_start + file_index * file_weight + (file_weight * file_stage_percent / 100)
        
        # 更新总进度
        self.update_progress(int(current_file_progress), self.MAX_PROGRESS)

    def collect_excel_files(self, file_paths: List[str]) -> List[str]:
        """收集所有 Excel 文件（解压 ZIP 并递归查找）"""
        excel_files = []
        total_files = len(file_paths)
        for idx, file_path in enumerate(file_paths):
            path = Path(file_path)
            if path.suffix.lower() == '.zip':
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
                self.update_progress(collect_progress, self.MAX_PROGRESS)
        
        # 设置Excel文件总数
        self.excel_files_count = len(excel_files)
        return excel_files

    def _extract_zip(self, zip_path: str) -> Optional[str]:
        try:
            temp_dir = tempfile.mkdtemp(prefix="payroll_template_")
            self.temp_dirs.append(temp_dir)
            with zipfile.ZipFile(zip_path, 'r') as zf:
                for info in zf.infolist():
                    try:
                        info.filename = info.filename.encode('cp437').decode('gbk')
                    except:
                        pass
                    zf.extract(info, temp_dir)
            return temp_dir
        except Exception as e:
            self.log(f"解压失败: {e}")
            return None

    def _find_excel_files(self, directory: str) -> List[str]:
        excel_files = []
        for root, dirs, files in os.walk(directory):
            dirs[:] = [d for d in dirs if not d.startswith('.') and not d.startswith('__')]
            for file in files:
                if file.lower().endswith(('.xlsx', '.xls', '.csv')) and not file.startswith('~$'):
                    excel_files.append(os.path.join(root, file))
        return excel_files

    def process_single_file(self, file_path: str, file_index: int = 0, total_files: int = 1) -> Tuple[str, Optional[str]]:
        """
        处理单个 Excel 文件：1.1 提取 → AI 分析 → 1.2 转换

        Args:
            file_index: 文件索引（从0开始）
            total_files: 文件总数

        Returns:
            (文件路径, 输出文件路径 or None)
        """
        filename = Path(file_path).name
        self.log(f"处理文件: {filename}")

        try:
            # 步骤 1: 调用 1.1 提取表头结构
            self.log(f"  [1/3] 提取表头结构...")
            header_json = extract_header_to_json(file_path)
            if not header_json:
                self.log(f"  ✗ 表头结构提取失败: {filename}")
                return (file_path, None)

            self.log(f"  ✓ 表头结构提取成功")
            self._update_file_progress(file_index, total_files, 33)

            # 步骤 2: 发送给 AI 智能体分析
            self.log(f"  [2/3] AI 智能体分析中...")
            mapping_config = self.llm_client.analyze_excel_structure(filename, header_json)
            if not mapping_config:
                self.log(f"  ✗ AI 分析失败: {filename}")
                return (file_path, None)

            # 筛选工资表：排除 AI 返回 null 或全部值为 null 的 sheet
            filtered_config = {}
            for sheet_name, sheet_cfg in mapping_config.items():
                if is_payroll_sheet(sheet_cfg):
                    filtered_config[sheet_name] = sheet_cfg
                    self.log(f"  ✓ 识别为工资表: {sheet_name}")
                else:
                    self.log(f"  ✗ 识别为非工资表，将跳过: {sheet_name}")
            
            # 处理只有一个 sheet 的情况（没有按 sheet 分组）
            if not filtered_config and "mapping" in mapping_config:
                if is_payroll_sheet(mapping_config):
                    filtered_config = mapping_config
                    self.log(f"  ✓ 识别为工资表（单 sheet）")
                else:
                    self.log(f"  ✗ 识别为非工资表（单 sheet），将跳过")

            if not filtered_config:
                self.log(f"  ✗ 未找到任何工资表，跳过文件: {filename}")
                return (file_path, None)

            self.log(f"  ✓ AI 分析成功，有效映射: {json.dumps(filtered_config, ensure_ascii=False)[:200]}")
            mapping_config = filtered_config
            self._update_file_progress(file_index, total_files, 66)

            # 步骤 3: 调用 1.2 转换为建行代发模版
            self.log(f"  [3/3] 转换为建行代发模版...")
            base_name = os.path.splitext(filename)[0]
            output_filename = f"代发模版_{base_name}.xlsx"
            output_path = os.path.join(self.output_dir, output_filename)

            result_path = run_conversion(file_path, mapping_config, output_path, log_func=self.log)

            if result_path:
                self.log(f"  ✓ 转换成功: {os.path.basename(result_path)}")
                self._update_file_progress(file_index, total_files, 100)
                return (file_path, result_path)
            else:
                self.log(f"  ✗ 转换失败: {filename}")
                return (file_path, None)

        except Exception as e:
            self.log(f"  ✗ 处理失败: {filename} - {e}")
            import traceback
            traceback.print_exc()
            return (file_path, None)

    def process_all_files(self, excel_files: List[str], stop_flag_func=None) -> Tuple[List[str], List[str]]:
        """
        多线程处理所有文件

        Returns:
            (成功输出的文件路径列表, 失败的源文件路径列表)
        """
        success_outputs = []
        failed_files = []
        total_files = len(excel_files)
        processed_files = 0

        # 使用线程池并行处理文件，最大线程数设置为 5
        max_workers = min(5, total_files)
        self.log(f"启动多线程处理，线程数: {max_workers}")

        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            # 提交所有文件处理任务
            future_to_file = {}
            for i, file_path in enumerate(excel_files):
                if stop_flag_func and stop_flag_func():
                    self.log("用户终止处理")
                    break
                future = executor.submit(self.process_single_file, file_path, i, total_files)
                future_to_file[future] = (file_path, i)

            # 收集处理结果
            for future in as_completed(future_to_file):
                if stop_flag_func and stop_flag_func():
                    self.log("用户终止处理")
                    break
                
                file_path, file_index = future_to_file[future]
                try:
                    _, output_path = future.result()
                    processed_files += 1
                    
                    if output_path:
                        success_outputs.append(output_path)
                    else:
                        failed_files.append(file_path)
                except Exception as e:
                    self.log(f"处理文件时发生异常: {file_path} - {e}")
                    failed_files.append(file_path)
                    processed_files += 1

        # 文件处理完成，更新到汇总阶段开始
        aggregate_start = self.WEIGHT_COLLECT_FILES + self.WEIGHT_PROCESS_FILES
        self.update_progress(aggregate_start, self.MAX_PROGRESS)
        return success_outputs, failed_files

    def cleanup(self):
        for temp_dir in self.temp_dirs:
            try:
                shutil.rmtree(temp_dir)
            except:
                pass
        self.temp_dirs.clear()


# ============================================================================
# 后台工作线程
# ============================================================================

class WorkerThread(QThread):
    """后台处理线程"""

    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int, int)
    finished_signal = pyqtSignal(list, int, int, list)  # output_paths, success_count, failure_count, failed_files
    error_signal = pyqtSignal(str)

    def __init__(self, file_paths: List[str], api_key: str, api_base: str, model: str, output_dir: str):
        super().__init__()
        self.file_paths = file_paths
        self.api_key = api_key
        self.api_base = api_base
        self.model = model
        self.output_dir = output_dir
        self.stop_flag = False

    def stop(self):
        self.stop_flag = True

    def run(self):
        try:
            llm_client = LLMClient(
                api_key=self.api_key,
                api_base=self.api_base,
                model=self.model
            )

            processor = FileProcessor(
                llm_client=llm_client,
                output_dir=self.output_dir,
                progress_callback=lambda v, m: self.progress_signal.emit(v, m),
                log_callback=lambda msg: self.log_signal.emit(msg)
            )

            try:
                self.log_signal.emit("正在扫描文件...")

                if self.stop_flag:
                    self.error_signal.emit("处理已被用户终止。")
                    return

                excel_files = processor.collect_excel_files(self.file_paths)

                if not excel_files:
                    self.error_signal.emit("未找到可处理的 Excel 文件，请检查文件格式。")
                    return

                self.log_signal.emit(f"检测到 {len(excel_files)} 个有效文件，开始处理...")

                success_outputs, failed_files = processor.process_all_files(
                    excel_files,
                    stop_flag_func=lambda: self.stop_flag
                )

                if self.stop_flag:
                    self.error_signal.emit("处理已被用户终止。")
                    return

                if success_outputs:
                    # 更新进度到汇总阶段（95%）
                    aggregate_progress = processor.WEIGHT_COLLECT_FILES + processor.WEIGHT_PROCESS_FILES + int(processor.WEIGHT_AGGREGATE_RESULTS * 0.95)
                    self.progress_signal.emit(aggregate_progress, processor.MAX_PROGRESS)
                    
                    self.finished_signal.emit(
                        success_outputs,
                        len(success_outputs),
                        len(failed_files),
                        failed_files
                    )
                    
                    # 任务完成，更新到100%
                    self.progress_signal.emit(processor.MAX_PROGRESS, processor.MAX_PROGRESS)
                else:
                    self.error_signal.emit("所有文件均处理失败，请检查网络或 API 配置。")

            finally:
                processor.cleanup()

        except Exception as e:
            self.error_signal.emit(f"处理异常: {str(e)}")


# ============================================================================
# GUI 界面
# ============================================================================

class FileItemWidget(QWidget):
    """带删除按钮的列表项"""
    removeClicked = pyqtSignal(str)

    def __init__(self, file_path: str, parent=None):
        super().__init__(parent)
        self.setMinimumHeight(38)
        self.setMaximumHeight(38)
        self.file_path = file_path
        self.setup_ui()

    def setup_ui(self):
        layout = QHBoxLayout(self)
        layout.setContentsMargins(10, 0, 10, 10)
        layout.setSpacing(10)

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

        name_label = QLabel(Path(self.file_path).name)
        name_label.setFont(QFont("Microsoft YaHei", 10))
        name_label.setStyleSheet("background: transparent; color: inherit;")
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

        self.icon_label = QLabel("📁", self)
        self.icon_label.setFont(QFont("Segoe UI Emoji", 36))
        self.icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.icon_label)

        self.hint_label = QLabel("拖拽文件到这里", self)
        self.hint_label.setFont(QFont("Microsoft YaHei", 11))
        self.hint_label.setStyleSheet("color: #bdc3c7;")
        self.hint_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.hint_label)

        self.format_label = QLabel("支持 .xlsx, .xls, .csv, .zip 格式\n支持多个文件，内容类型为工资表数据", self)
        self.format_label.setFont(QFont("Microsoft YaHei", 9))
        self.format_label.setStyleSheet("color: #95a5a6;")
        self.format_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.format_label)

    def set_compact(self, compact: bool):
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
            self.setMaximumHeight(16777215)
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
        self.dragLeaveEvent(None)
        urls = event.mimeData().urls()
        file_paths = []
        for url in urls:
            path = url.toLocalFile()
            if path.lower().endswith(('.xlsx', '.xls', '.csv', '.zip')):
                file_paths.append(path)
        if file_paths:
            self.add_files(file_paths)

    def add_files(self, new_files: list):
        for f in new_files:
            if f not in self.files:
                self.files.append(f)
        self.filesDropped.emit(self.files)

    def clear(self):
        self.files = []
        self.set_compact(False)
        self.hint_label.setText("拖拽文件到这里")
        self.hint_label.setStyleSheet("color: #7f8c8d;")


class ConfigDialog(QDialog):
    """API 配置对话框"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("API 配置")
        self.setMinimumWidth(500)
        self.setup_ui()

    def setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(15)

        base_label = QLabel("API 地址:")
        base_label.setFont(QFont("Microsoft YaHei", 10))
        layout.addWidget(base_label)

        self.api_base_input = QLineEdit()
        self.api_base_input.setPlaceholderText("可填入当前 session 的 API 地址 (留空则读取本地配置)")
        layout.addWidget(self.api_base_input)

        key_label = QLabel("API Key:")
        key_label.setFont(QFont("Microsoft YaHei", 10))
        layout.addWidget(key_label)

        self.api_key_input = QLineEdit()
        self.api_key_input.setPlaceholderText("可填入当前 session 的 API Key (留空则读取本地配置)")
        layout.addWidget(self.api_key_input)

        button_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

    def get_values(self):
        return self.api_base_input.text().strip(), self.api_key_input.text().strip()


class MainWindow(QMainWindow):
    """主窗口"""

    def __init__(self):
        super().__init__()
        self.worker = None
        self.last_output_paths = []
        self.config = ConfigManager.load()
        self.api_base = self.config.get("api_base", DEFAULT_API_BASE)
        self.api_key = self.config.get("api_key", DEFAULT_API_KEY)
        self.output_dir = self.config.get("output_dir", os.path.dirname(ConfigManager.CONFIG_FILE))

        self.process_timer = QTimer()
        self.process_timer.timeout.connect(self.update_processing_timer)
        self.processing_start_time = 0

        self.setup_ui()

    def setup_ui(self):
        self.setWindowTitle("代发模版填写工具")

        flags = self.windowFlags()
        flags |= Qt.WindowType.CustomizeWindowHint
        flags &= ~Qt.WindowType.WindowSystemMenuHint
        flags |= Qt.WindowType.WindowMinimizeButtonHint
        flags |= Qt.WindowType.WindowMaximizeButtonHint
        flags |= Qt.WindowType.WindowCloseButtonHint
        self.setWindowFlags(flags)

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
                background-color: #34495e;
                color: #7f8c8d;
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

        central = QWidget()
        self.setCentralWidget(central)

        layout = QVBoxLayout(central)
        layout.setSpacing(5)
        layout.setContentsMargins(20, 8, 20, 20)

        # 顶部栏
        top_layout = QHBoxLayout()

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

        self.title = QLabel("代发模版填写工具")
        self.title.setFont(QFont("Microsoft YaHei", 18, QFont.Weight.Bold))
        top_layout.addWidget(self.title)

        top_layout.addStretch()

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

        # 中间区域
        middle_container = QWidget()
        middle_layout = QVBoxLayout(middle_container)
        middle_layout.setContentsMargins(0, 0, 0, 5)
        middle_layout.setSpacing(5)

        self.drop_area = DropArea()
        self.drop_area.filesDropped.connect(self.on_files_changed)
        middle_layout.addWidget(self.drop_area)

        self.file_list_label = QLabel("已选文件:")
        self.file_list_label.setFont(QFont("Microsoft YaHei", 10))
        self.file_list_label.setVisible(False)
        middle_layout.addWidget(self.file_list_label)

        self.file_list = QListWidget()
        self.file_list.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.file_list.setVisible(False)
        middle_layout.addWidget(self.file_list)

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

        layout.addWidget(middle_container, 1)

        # 底部区域
        footer_container = QWidget()
        footer_layout = QVBoxLayout(footer_container)
        footer_layout.setContentsMargins(0, 10, 0, 0)
        footer_layout.setSpacing(10)

        output_layout = QHBoxLayout()
        self.output_dir_label = QLabel(f"输出目录: {self.output_dir}")
        self.output_dir_label.setFont(QFont("Microsoft YaHei", 9))
        self.output_dir_label.setStyleSheet("color: #bdc3c7;")
        output_layout.addWidget(self.output_dir_label, 1)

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
        output_layout.addWidget(self.select_dir_btn)
        footer_layout.addLayout(output_layout)

        # 按钮
        button_layout = QHBoxLayout()
        self.execute_btn = QPushButton("开始处理")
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

        # 操作按钮
        action_layout = QHBoxLayout()
        self.open_file_btn = QPushButton("打开输出文件")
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
        self.progress_bar.setFormat("准备就绪")
        self.progress_bar.setTextVisible(True)
        footer_layout.addWidget(self.progress_bar)

        layout.addWidget(footer_container)

    def on_view_log(self):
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
                    QPushButton#btn_ok:hover { background-color: #3498db; }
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
        dialog = ConfigDialog(self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            runtime_base, runtime_key = dialog.get_values()
            if runtime_base:
                self.api_base = runtime_base
                self.config["api_base"] = runtime_base
            if runtime_key:
                self.api_key = runtime_key
                self.config["api_key"] = runtime_key
            if runtime_base or runtime_key:
                ConfigManager.save(self.config)
                msg = QMessageBox(self)
                msg.setWindowTitle("配置已保存")
                msg.setText("API 配置已更新并保存。")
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
        new_dir = QFileDialog.getExistingDirectory(
            self, "选择输出文件夹", self.output_dir,
            QFileDialog.Option.ShowDirsOnly | QFileDialog.Option.DontUseNativeDialog
        )
        if new_dir:
            if not self.check_write_permission(new_dir):
                msg = QMessageBox(self)
                msg.setWindowTitle("目录访问受限")
                msg.setText("无法在所选输出目录中写入文件。\n\n请选择一个您有读写权限的文件夹。")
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
            self.config["output_dir"] = self.output_dir
            ConfigManager.save(self.config)

    def on_files_changed(self, files):
        has_files = len(files) > 0
        self.drop_area.set_compact(has_files)

        self.file_list.clear()
        for f in files:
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
        self.cost_label.setText(f"处理消耗：{len(files)}")

    def on_remove_file(self, file_path):
        if file_path in self.drop_area.files:
            self.drop_area.files.remove(file_path)
            if not self.drop_area.files:
                self.drop_area.hint_label.setText("拖拽文件到这里")
                self.drop_area.hint_label.setStyleSheet("color: #7f8c8d;")
            else:
                self.drop_area.hint_label.setText(f"已选择 {len(self.drop_area.files)} 个文件")
            self.on_files_changed(self.drop_area.files)

    def on_clear_files(self):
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
        if not self.drop_area.files:
            self.custom_msg_box("warning", "提示", "请先拖入要处理的文件")
            return

        # 弹出确认对话框
        cost = len(self.drop_area.files) * 1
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

        current_config = ConfigManager.load()
        api_key = self.api_key or current_config.get("api_key")
        api_base = self.api_base or current_config.get("api_base")

        if not api_key:
            self.custom_msg_box("warning", "提示", "未找到 API Key，请先点击配置进行设置。")
            self.on_config()
            return

        model = DEFAULT_MODEL
        output_dir = self.output_dir or current_config.get("output_dir")
        if not output_dir or not os.path.exists(output_dir):
            output_dir = os.path.dirname(ConfigManager.CONFIG_FILE)

        if not self.check_write_permission(output_dir):
            self.custom_msg_box("critical", "目录访问受限",
                f"输出目录无写入权限：\n{output_dir}\n\n请点击“选择目录”选择其他文件夹。")
            return

        self.execute_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.progress_bar.setFormat("处理进度: 0%")

        self.worker = WorkerThread(
            file_paths=self.drop_area.files,
            api_key=api_key,
            api_base=api_base,
            model=model,
            output_dir=output_dir
        )

        self.worker.progress_signal.connect(self.on_progress)
        self.worker.finished_signal.connect(self.on_finished)
        self.worker.error_signal.connect(self.on_error)

        self.processing_start_time = time.time()
        self.process_timer.start(100)

        self.worker.start()

    def update_processing_timer(self):
        elapsed = time.time() - self.processing_start_time
        self.execute_btn.setText(f"处理中（{elapsed:.1f}秒）")

    def on_progress(self, value: int, maximum: int):
        """处理进度更新，支持0-1000的范围"""
        self.progress_bar.setMaximum(maximum)
        self.progress_bar.setValue(value)
        percent = int((value / maximum) * 100) if maximum > 0 else 0
        self.progress_bar.setFormat(f"处理进度: {percent}%")

    def on_finished(self, output_paths: list, success: int, failure: int, failed_files: list):
        elapsed = time.time() - self.processing_start_time
        self.process_timer.stop()
        self.execute_btn.setText("开始处理")
        self.execute_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        # 确保进度条显示100%
        self.progress_bar.setValue(self.progress_bar.maximum())
        self.progress_bar.setFormat("处理进度: 100%")

        self.last_output_paths = output_paths
        self.open_file_btn.setEnabled(True)
        self.open_dir_btn.setEnabled(True)

        summary_msg = f"代发模版处理完成（耗时 {elapsed:.1f} 秒）\n\n成功: {success} 个文件\n失败: {failure} 个文件"

        if output_paths:
            summary_msg += "\n\n生成文件：\n"
            for op in output_paths:
                summary_msg += f"- {Path(op).name}\n"

        if failed_files:
            summary_msg += "\n失败文件：\n"
            for ff in failed_files:
                summary_msg += f"- {Path(ff).name}\n"

        self.custom_msg_box("information", "处理完成", summary_msg)
        self.on_clear_files()

    def on_open_file(self):
        if not self.last_output_paths:
            return
        
        file_count = len(self.last_output_paths)
        
        if file_count > 1:
            confirm = QMessageBox(self)
            confirm.setWindowTitle("确认打开文件")
            confirm.setText(f"即将打开 {file_count} 个文件，是否继续？")
            confirm.setInformativeText("\n".join([f"- {Path(p).name}" for p in self.last_output_paths]))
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
            ok_btn = confirm.addButton("确认打开", QMessageBox.ButtonRole.AcceptRole)
            ok_btn.setObjectName("btn_ok")
            confirm.setDefaultButton(ok_btn)
            confirm.exec()
            if confirm.clickedButton() == cancel_btn:
                return
        
        success_count = 0
        failed_files = []
        
        for output_path in self.last_output_paths:
            try:
                path = os.path.normpath(output_path)
                os.startfile(path)
                success_count += 1
                time.sleep(0.1)
            except Exception as e:
                failed_files.append(f"{Path(output_path).name}: {e}")
        
        if failed_files:
            error_msg = f"成功打开 {success_count} 个文件，以下文件打开失败：\n\n"
            error_msg += "\n".join(failed_files)
            self.custom_msg_box("warning", "部分文件打开失败", error_msg)

    def on_open_dir(self):
        if self.last_output_paths:
            try:
                dir_path = os.path.normpath(os.path.dirname(self.last_output_paths[0]))
                os.startfile(dir_path)
            except Exception as e:
                self.custom_msg_box("warning", "错误", f"无法打开目录: {e}")

    def on_error(self, error: str):
        self.process_timer.stop()
        self.execute_btn.setText("开始处理")
        self.execute_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.progress_bar.setValue(0)
        self.custom_msg_box("critical", "错误", error)

    def closeEvent(self, event):
        if hasattr(self, 'worker') and self.worker is not None and self.worker.isRunning():
            self.worker.stop()
            self.worker.wait(1000)
        event.accept()

    def on_stop(self):
        if hasattr(self, 'worker') and self.worker is not None and self.worker.isRunning():
            self.worker.stop()
            self.process_timer.stop()
            self.execute_btn.setText("开始处理")
            self.execute_btn.setEnabled(True)
            self.stop_btn.setEnabled(False)
            self.progress_bar.setValue(0)


# ============================================================================
# 程序入口
# ============================================================================

def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
