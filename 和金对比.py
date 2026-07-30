import sys
import os
import json
import time
import re
import uuid
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QTextEdit, QProgressBar,
    QFileDialog, QMessageBox, QFrame, QDialog, QListWidget, QListWidgetItem,
    QDialogButtonBox, QSizePolicy, QScrollArea
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QTimer
from PyQt6.QtGui import QDragEnterEvent, QDropEvent, QFont, QCursor, QIcon, QPixmap

import requests
from requests.adapters import HTTPAdapter
from urllib3.util import retry
from env_config import get_api_config, update_api_config

# ============================================================================
# 配置常量
# ============================================================================

DEFAULT_API_BASE, DEFAULT_API_KEY = get_api_config("compare")
DEFAULT_MODEL = ""

# ============================================================================
# 配置和日志管理
# ============================================================================

class ConfigManager:
    """持久化配置管理器"""
    @staticmethod
    def get_config_path():
        base_dir = os.path.dirname(os.path.abspath(__file__)) if not getattr(sys, 'frozen', False) else os.path.dirname(sys.executable)
        return os.path.join(base_dir, "compare_config.json")

    @staticmethod
    def get_log_path():
        base_dir = os.path.dirname(os.path.abspath(__file__)) if not getattr(sys, 'frozen', False) else os.path.dirname(sys.executable)
        return os.path.join(base_dir, "compare_log.txt")

    CONFIG_FILE = get_config_path.__func__()
    LOG_FILE = get_log_path.__func__()

    @staticmethod
    def load() -> Dict[str, Any]:
        default_config = {
            "api_base": DEFAULT_API_BASE,
            "api_key": DEFAULT_API_KEY,
            "output_dir": os.path.dirname(ConfigManager.CONFIG_FILE)
        }
        if os.path.exists(ConfigManager.CONFIG_FILE):
            try:
                with open(ConfigManager.CONFIG_FILE, 'r', encoding='utf-8') as f:
                    saved_config = json.load(f)
                    default_config.update({
                        k: v for k, v in saved_config.items()
                        if k not in ("api_base", "api_key")
                    })
            except Exception as e:
                print(f"解析配置文件失败: {e}")
        return default_config

    @staticmethod
    def save(config: Dict[str, Any]):
        try:
            update_api_config("compare", config.get("api_base", ""), config.get("api_key", ""))
            safe_config = {k: v for k, v in config.items() if k not in ("api_base", "api_key")}
            with open(ConfigManager.CONFIG_FILE, 'w', encoding='utf-8') as f:
                json.dump(safe_config, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"保存配置文件失败: {e}")

# ============================================================================
# 处理逻辑（2.1 提取 和 2.2 比对）
# ============================================================================

TEMPLATE_CONFIG = [
    {"header": "内勤专员", "type": "context", "mapping_id": "internal_staff"},
    {"header": "所属户别", "type": "context", "mapping_id": "household_type"},
    {"header": "客户姓名", "type": "context", "mapping_id": "name"},
    {"header": "客户身份证号", "type": "context", "mapping_id": "id_number"},
    
    {"header": "所属户别比对结果", "type": "compare", "mapping_id": "household_type"}, 
    {"header": "客户姓名比对结果", "type": "compare", "mapping_id": "name"},
    {"header": "客户身份证号比对结果", "type": "compare", "mapping_id": "id_number"}, 
    {"header": "医保基数比对结果", "type": "compare", "mapping_id": "medical_base"},
    {"header": "养老基数比对结果", "type": "compare", "mapping_id": "pension_base"},
    {"header": "工伤基数比对结果", "type": "compare", "mapping_id": "injury_base"},
    {"header": "失业基数比对结果", "type": "compare", "mapping_id": "unemployment_base"},
    {"header": "公积金基数比对结果", "type": "compare", "mapping_id": "provident_base"}
]

def normalize_value(val):
    if pd.isna(val) or val == "":
        return None
    s = str(val).strip()
    s = s.replace(',', '')
    if '.' in s:
        s = s.rstrip('0').rstrip('.') if '.' in s else s
    if s.endswith('.0'):
        return s[:-2]
    return s

def extract_file_info(file_path: str) -> dict:
    """提取文件信息，用于发给智能体"""
    filename = Path(file_path).name
    try:
        if file_path.lower().endswith('.csv'):
            try:
                df = pd.read_csv(file_path, encoding='utf-8-sig', dtype=str)
            except UnicodeDecodeError:
                df = pd.read_csv(file_path, encoding='gbk', dtype=str)
        elif file_path.lower().endswith('.xls'):
            try:
                df = pd.read_excel(file_path, engine='xlrd', dtype=str)
            except:
                df = pd.read_excel(file_path, dtype=str)
        else:
            df = pd.read_excel(file_path, engine='openpyxl', dtype=str)
            
        if df is None or df.empty:
            return {"filename": filename, "success": False, "error": "文件内容为空"}

        df = df.fillna("")
        
        # 寻找包含身份证的行作为数据开始的线索
        id_card_pattern = re.compile(r'\d{17}[\dXx]|\d{15}')
        rows_preview = []
        scan_limit = min(len(df), 100)
        
        for i in range(scan_limit):
            row_values = df.iloc[i].tolist()
            if any(id_card_pattern.search(str(v)) for v in row_values):
                for j in range(i, min(i + 5, len(df))):
                    cells = []
                    for col_idx, val in enumerate(df.iloc[j]):
                        val_str = str(val).strip()
                        if val_str:
                            cells.append({"column_index": col_idx + 1, "cell_value": val_str})
                    rows_preview.append({"row_index": j + 1, "cells": cells})
                break
                
        if not rows_preview:
            for i in range(min(5, len(df))):
                cells = []
                for k, v in enumerate(df.iloc[i]):
                    val_str = str(v).strip()
                    if val_str:
                        cells.append({"column_index": k+1, "cell_value": val_str})
                rows_preview.append({"row_index": i + 1, "cells": cells})

        return {
            "filename": filename,
            "success": True,
            "columns": [{"index": i+1, "name": str(col)} for i, col in enumerate(df.columns)],
            "rows_data": rows_preview
        }
        
    except Exception as e:
        return {"filename": filename, "success": False, "error": str(e)}

def _extract_json_from_text(text: str) -> Optional[List[Dict]]:
    """从AI回复中解析出JSON数组"""
    def try_parse(s):
        try:
            return json.loads(s)
        except:
            return None

    res = try_parse(text)
    if isinstance(res, list): return res

    json_match = re.search(r'```(?:json)?\s*([\s\S]*?)```', text)
    if json_match:
        res = try_parse(json_match.group(1))
        if isinstance(res, list): return res

    brace_match = re.search(r'\[[\s\S]*\]', text)
    if brace_match:
        res = try_parse(brace_match.group(0))
        if isinstance(res, list): return res

    return None

class CompareProcessor:
    """比较两份文件的处理器"""
    def __init__(self, file_paths: List[str], llm_params: dict, output_dir: str, log_cb=None, prog_cb=None):
        self.file_paths = file_paths
        self.api_key = llm_params.get("api_key")
        self.api_base = llm_params.get("api_base")
        self.output_dir = output_dir
        self.log_cb = log_cb
        self.prog_cb = prog_cb
        self.temp_dirs = []
        
    def log(self, msg):
        print(f"[Compare] {msg}")
        if self.log_cb: self.log_cb(msg)
        
    def progress(self, val):
        if self.prog_cb: self.prog_cb(val)
        
    def _extract_zip(self, zip_path: str) -> Optional[str]:
        """解压zip文件"""
        try:
            temp_dir = tempfile.mkdtemp(prefix="compare_tool_")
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
    
    def _find_data_files(self, directory: str) -> List[str]:
        """查找目录中的数据文件"""
        data_files = []
        for root, dirs, files in os.walk(directory):
            dirs[:] = [d for d in dirs if not d.startswith('.') and not d.startswith('__')]
            for file in files:
                if file.lower().endswith(('.xlsx', '.xls', '.csv')) and not file.startswith('~$'):
                    data_files.append(os.path.join(root, file))
        return data_files
    
    def _collect_data_files(self, file_paths: List[str]) -> List[str]:
        """收集所有数据文件（包括解压zip）"""
        data_files = []
        for file_path in file_paths:
            path = Path(file_path)
            if path.suffix.lower() == '.zip':
                self.log(f"解压 ZIP 文件: {path.name}")
                extracted_dir = self._extract_zip(file_path)
                if extracted_dir:
                    data_files.extend(self._find_data_files(extracted_dir))
            elif path.suffix.lower() in ['.xlsx', '.xls', '.csv']:
                data_files.append(file_path)
            else:
                self.log(f"跳过不支持的文件: {path.name}")
        return data_files
        
    def process(self) -> Tuple[bool, Optional[str], str]:
        self.log("===== 开始处理 ====")
        self.log(f"原始文件路径: {self.file_paths}")
        
        # 收集数据文件
        data_files = self._collect_data_files(self.file_paths)
        self.log(f"收集到的数据文件: {data_files}")
        
        if len(data_files) < 2:
            return False, None, "请至少传入两个需要比对的文件。"
            
        self.progress(10)
        self.log("开始提取文件表头结构...")
        
        file_infos = []
        for fp in data_files:
            self.log(f"解析 {Path(fp).name}")
            info = extract_file_info(fp)
            if not info.get("success"):
                return False, None, f"解析文件失败: {info.get('error')} ({Path(fp).name})"
            file_infos.append(info)
            
        self.progress(30)
        
        # 将文件信息发给AI预测映射关系
        json_payload = json.dumps(file_infos, ensure_ascii=False, indent=2)
        user_message = (
            "请读取以下JSON数组中的文件内容和列信息，判定主表和副表并根据要求找到对应的列。"
            "仿造示例返回映射JSON，并注意需要映射的关键字（内勤、户别、姓名、身份证、各险种基数等），"
            "如果有主表文件，通常包含主数据，另外的文件是回盘/核对表。\n"
            f"文件数据如下：\n{json_payload}"
        )
        
        self.log("请求智能体以获取表结构映射...")
        
        headers = {"Content-Type": "application/json", "Authorization": self.api_key}
        payload = {
            "messages": [{"role": "user", "content": user_message}],
            "sessionId": str(uuid.uuid4()),
            "source": "api",
            "extra": {}
        }
        
        try:
            response = requests.post(self.api_base, headers=headers, json=payload, timeout=120)
            response.encoding = 'utf-8'  # 强制使用 utf-8 解码，防止中文乱码
            if response.status_code != 200:
                return False, None, f"API 请求失败: {response.status_code} - {response.text}"
            
            content = ""
            
            # 首先尝试解析为普通JSON响应
            try:
                response_json = response.json()
                self.log(f"API返回JSON: {response_json}")
                if 'choices' in response_json and response_json['choices']:
                    message = response_json['choices'][0].get('message', {})
                    content = message.get('content', '')
                    self.log(f"从JSON中提取内容: {content}")
                else:
                    # 如果JSON格式不符合预期，尝试事件流格式
                    raise Exception("JSON格式不符合预期")
            except Exception as e:
                # 如果不是普通JSON，尝试事件流格式
                self.log(f"解析JSON失败: {e}")
                response_text = response.text
                self.log(f"API返回文本: {response_text}")
                
                # 处理事件流格式
                lines = response_text.split('\n')
                for i, line in enumerate(lines):
                    line = line.strip()
                    if line.startswith('data:'):
                        data_str = line[5:].strip()
                        try:
                            data_json = json.loads(data_str)
                            # 检查是否包含content字段
                            if 'content' in data_json:
                                content += data_json['content']
                                self.log(f"添加内容片段: '{data_json['content']}'，当前content: '{content}'")
                            # 或者检查是否在message中
                            elif 'message' in data_json and 'content' in data_json['message']:
                                content += data_json['message']['content']
                                self.log(f"添加消息内容: '{data_json['message']['content']}'，当前content: '{content}'")
                        except Exception as e:
                            self.log(f"解析数据失败: {e}")
                            pass
                        
            if not content:
                self.log(f"最终content为空")
                return False, None, "API 返回为空"
                
            config_list = _extract_json_from_text(content.strip())
            if not config_list or not isinstance(config_list, list):
                return False, None, f"无法从AI结果中解析JSON映射，AI返回原文部分：{content[:200]}"
                
        except Exception as e:
            return False, None, f"调用 LLM 失败: {e}"
            
        self.progress(60)
        self.log("智能体映射成功，开始进行数据对碰比对...")
        
        # 执行 2.2 比对逻辑
        try:
            return self._run_compare(config_list, data_files)
        finally:
            # 清理临时目录
            for temp_dir in self.temp_dirs:
                try:
                    shutil.rmtree(temp_dir)
                except:
                    pass
            self.temp_dirs.clear()

    def _load_data(self, file_path, header_row=0):
        if file_path.lower().endswith('.csv'):
            try:
                return pd.read_csv(file_path, header=header_row)
            except:
                return pd.read_csv(file_path, header=header_row, encoding='gbk')
        elif file_path.lower().endswith('.xls'):
            try:
                return pd.read_excel(file_path, engine='xlrd', header=header_row)
            except:
                return pd.read_excel(file_path, header=header_row)
        else:
            return pd.read_excel(file_path, engine='openpyxl', header=header_row)

    def _run_compare(self, config_list: list, data_files: list) -> Tuple[bool, Optional[str], str]:
        try:
            # 找到主表配置
            main_conf = next((item for item in config_list if 'main_file' in item or item.get('file_role') == 'main_file' or item.get('role') == 'main_file' or item.get('main_file') == True or item.get('scenario') == 'MainTable'), None)
            if not main_conf:
                main_conf = config_list[-1]  # 通常主表是最后一个
            
            # 找到所有副表配置
            sec_confs = [item for item in config_list if item != main_conf]
            if not sec_confs:
                return False, None, "未在智能体结果中找到副表配置。"
                
            main_fname = main_conf.get('filename') or main_conf.get('main_file') or main_conf.get('file')
            
            def get_path_from_name(name, is_main=False):
                # 打印调试信息
                self.log(f"尝试匹配文件名: {name} (is_main: {is_main})")
                self.log(f"数据文件: {[Path(fp).name for fp in data_files]}")
                self.log(f"原始文件路径: {[Path(fp).name for fp in self.file_paths]}")
                
                # 主表匹配
                if is_main:
                    # 主表应该是花名册大表
                    for fp in data_files:
                        if "五险花名册" in Path(fp).name or "花名册" in Path(fp).name:
                            self.log(f"使用文件名匹配：返回包含'五险花名册'或'花名册'的文件作为主表")
                            return fp
                    # 如果找不到，返回第一个文件
                    if data_files:
                        self.log("使用索引匹配：返回第一个文件作为主表")
                        return data_files[0]
                else:
                    # 副表匹配
                    for fp in data_files:
                        fp_name = Path(fp).name
                        # 简单的模糊匹配：如果文件名包含在路径中，或者路径包含在文件名中
                        if name in fp_name or fp_name in name:
                            self.log(f"匹配成功：{name} 在 {fp_name} 中")
                            return fp
                        # 尝试更宽松的匹配：只匹配文件名的主要部分
                        name_no_ext = name.rsplit('.', 1)[0]
                        fp_name_no_ext = fp_name.rsplit('.', 1)[0]
                        if name_no_ext in fp_name_no_ext or fp_name_no_ext in name_no_ext:
                            self.log(f"匹配成功：{name_no_ext} 在 {fp_name_no_ext} 中")
                            return fp
                    # 如果在数据文件中找不到，尝试在原始文件路径中查找
                    for fp in self.file_paths:
                        fp_name = Path(fp).name
                        if name in fp_name or fp_name in name:
                            self.log(f"匹配成功：{name} 在 {fp_name} 中")
                            return fp
                        name_no_ext = name.rsplit('.', 1)[0]
                        fp_name_no_ext = fp_name.rsplit('.', 1)[0]
                        if name_no_ext in fp_name_no_ext or fp_name_no_ext in name_no_ext:
                            self.log(f"匹配成功：{name_no_ext} 在 {fp_name_no_ext} 中")
                            return fp
                
                # 如果所有匹配都失败，尝试返回第一个文件
                if data_files:
                    self.log("所有匹配都失败，返回第一个数据文件")
                    return data_files[0]
                elif self.file_paths:
                    self.log("所有匹配都失败，返回第一个原始文件")
                    return self.file_paths[0]
                
                self.log("没有找到匹配的文件")
                return None
                
            # 获取主表路径
            main_path = get_path_from_name(main_fname, is_main=True)
            if not main_path:
                return False, None, "智能体返回的主表文件名与实际上传文件不匹配，映射失败。"
                
            # 加载主表数据
            df_main = self._load_data(main_path, main_conf.get('header_row', 0))
            
            # 打印主表的前几个记录，以便调试
            self.log(f"主表的前5个记录: {df_main.head().to_dict('records')}")
            
            # 由于 pandas 提取的 columns 可能有偏移，需要适配 column_index，统一先减 1 （如果智能体按 1-based 返回）
            def safe_map(cols):
                res = {}
                for c in cols:
                    mid = c.get('mapping_id')
                    idx = c.get('column_index')
                    if mid and idx is not None:
                        # 智能体返回的是 0-based 索引，直接使用即可
                        res[mid] = int(idx)
                return res
            
            # 处理主表映射
            main_idx_map = safe_map(main_conf.get('mappings', []) or main_conf.get('columns', []) or main_conf.get('column_mappings', []))
            
            # 检查主表是否有 id_number 或 name 映射
            if 'id_number' not in main_idx_map and 'name' not in main_idx_map:
                return False, None, "映射失败：没有成功识别主表的【身份证号】或【姓名】关联列"
            
            # 打印主表映射，以便调试
            self.log(f"主表映射: {main_idx_map}")
            
            # 确定主表关联列
            main_id_key = 'id_number' if 'id_number' in main_idx_map else 'name'
            
            # 处理副表映射和数据加载
            sec_data = []
            
            # 为每个数据文件创建一个映射，根据文件名判断险种类型
            file_type_map = {}
            for fp in data_files:
                if "五险花名册" in Path(fp).name or "花名册" in Path(fp).name:
                    continue  # 跳过主表
                
                insurance_type = ""
                fp_name = Path(fp).name
                if "医疗" in fp_name or "医保" in fp_name or "医疗回盘" in fp_name:
                    insurance_type = "medical"
                elif "工伤" in fp_name or "工伤回盘" in fp_name:
                    insurance_type = "injury"
                elif "失业" in fp_name or "失业回盘" in fp_name:
                    insurance_type = "unemployment"
                elif "养老" in fp_name or "养老回盘" in fp_name:
                    insurance_type = "pension"
                elif "公积金" in fp_name or "公积金回盘" in fp_name:
                    insurance_type = "housing_fund"
                
                if insurance_type:
                    file_type_map[insurance_type] = fp
            
            # 打印file_type_map，以便调试
            self.log(f"file_type_map: {file_type_map}")
            
            # 处理每个副表配置
            for sec_conf in sec_confs:
                # 从副表配置中提取险种类型
                insurance_type = ""
                scenario = sec_conf.get('scenario', '').lower()
                if 'medical' in scenario:
                    insurance_type = "medical"
                elif 'injury' in scenario:
                    insurance_type = "injury"
                elif 'unemployment' in scenario:
                    insurance_type = "unemployment"
                elif 'pension' in scenario:
                    insurance_type = "pension"
                elif 'provident' in scenario or 'fund' in scenario:
                    insurance_type = "housing_fund"
                
                # 根据险种类型找到对应的文件路径
                sec_path = file_type_map.get(insurance_type)
                if not sec_path:
                    # 如果找不到，尝试使用文件名匹配
                    sec_fname = sec_conf.get('filename') or sec_conf.get('file')
                    sec_path = get_path_from_name(sec_fname, is_main=False)
                    if not sec_path:
                        self.log(f"警告：智能体返回的副表 {sec_fname} 与实际上传文件不匹配，跳过此副表")
                        continue
                else:
                    self.log(f"使用险种类型 {insurance_type} 匹配到文件 {sec_path}")
                
                # 加载副表数据
                df_sec = self._load_data(sec_path, sec_conf.get('header_row', 0))
                
                # 处理副表映射
                sec_idx_map = safe_map(sec_conf.get('mappings', []) or sec_conf.get('columns', []) or sec_conf.get('column_mappings', []))
                
                # 检查副表是否有与主表相同的关联列
                if main_id_key not in sec_idx_map:
                    self.log(f"警告：副表 {Path(sec_path).name} 没有成功识别【{ '身份证号' if main_id_key == 'id_number' else '姓名' }】关联列，跳过此副表")
                    continue
                
                # 创建副表的 lookup 表
                sec_id_idx = sec_idx_map[main_id_key]
                sec_lookup = {}
                for idx in range(len(df_sec)):
                    try:
                        val = normalize_value(df_sec.iloc[idx, sec_id_idx])
                        if val: sec_lookup[val] = df_sec.iloc[idx]
                    except IndexError:
                        continue
                
                # 打印副表 lookup 表的前几个记录，以便调试
                self.log(f"副表 {Path(sec_path).name} 的 lookup 表前5个记录: {list(sec_lookup.items())[:5]}")
                
                sec_data.append({
                    'conf': sec_conf,
                    'path': sec_path,
                    'df': df_sec,
                    'idx_map': sec_idx_map,
                    'lookup': sec_lookup,
                    'insurance_type': insurance_type
                })
                
                # 从映射中移除已使用的文件
                if insurance_type in file_type_map:
                    del file_type_map[insurance_type]
            
            if not sec_data:
                return False, None, "没有成功加载任何副表数据"
                
            output_rows = []
            main_id_idx = main_idx_map[main_id_key]
            
            self.progress(80)
            
            for idx in range(len(df_main)):
                main_row = df_main.iloc[idx]
                try:
                    main_id_val = normalize_value(main_row.iloc[main_id_idx])
                except IndexError:
                    continue
                    
                row_dict = {}
                
                # 处理上下文列
                for t_col in TEMPLATE_CONFIG:
                    if t_col['type'] == 'context':
                        header_name = t_col['header']
                        m_id = t_col['mapping_id']
                        val_main = None
                        if m_id in main_idx_map:
                            try: val_main = normalize_value(main_row.iloc[main_idx_map[m_id]])
                            except: pass
                        row_dict[header_name] = val_main if val_main is not None else ""
                
                # 处理比对列
                for t_col in TEMPLATE_CONFIG:
                    if t_col['type'] == 'compare':
                        header_name = t_col['header']
                        m_id = t_col['mapping_id']
                        
                        # 跳过不需要比对的列
                        if m_id not in main_idx_map and m_id != 'household_type':
                            row_dict[header_name] = ""
                            continue
                        
                        # 获取主表值
                        val_main = None
                        if m_id in main_idx_map:
                            try: val_main = normalize_value(main_row.iloc[main_idx_map[m_id]])
                            except: pass
                        
                        # 查找对应的副表
                        sec_info = None
                        # 处理公积金的特殊映射
                        lookup_type = m_id.split('_')[0]
                        if lookup_type == 'provident':
                            lookup_type = 'housing_fund'
                        
                        for info in sec_data:
                            if info['insurance_type'] == lookup_type:
                                sec_info = info
                                break
                        
                        if not sec_info:
                            row_dict[header_name] = "未找到对应系统盘"
                            continue
                        
                        # 从副表中查找对应的值
                        sec_row = sec_info['lookup'].get(main_id_val)
                        val_sec = None
                        if sec_row is not None and m_id in sec_info['idx_map']:
                            try: val_sec = normalize_value(sec_row.iloc[sec_info['idx_map'][m_id]])
                            except: pass
                        
                        # 生成比对结果
                        if sec_row is None:
                            row_dict[header_name] = "系统盘未找到人"
                        elif val_main == val_sec:
                            row_dict[header_name] = "对"
                        else:
                            v_m = val_main if val_main is not None else "空"
                            v_s = val_sec if val_sec is not None else "空"
                            row_dict[header_name] = f"错 (表:{v_m} | 系:{v_s})"
                            
                output_rows.append(row_dict)
                
            self.progress(90)
            
            # 生成结果
            output_headers = [t['header'] for t in TEMPLATE_CONFIG]
            self.log(f"输出表头: {output_headers}")
            self.log(f"输出数据行数: {len(output_rows)}")
            if output_rows:
                self.log(f"第一行数据: {output_rows[0]}")
            
            df_result = pd.DataFrame(output_rows, columns=output_headers)
            
            now_str = datetime.now().strftime("%H%M%S")
            out_file = os.path.join(self.output_dir, f"比对结果_{now_str}.xlsx")
            
            self.log(f"生成Excel文件: {out_file}")
            df_result.to_excel(out_file, index=False)
            self.log("Excel文件生成成功")
            
            # 开始上色
            compare_cols = [t['header'] for t in TEMPLATE_CONFIG if t['header'].endswith("比对结果")]
            cell_highlight_cols = []
            for t in TEMPLATE_CONFIG:
                h = t['header']
                m = t.get('mapping_id')
                if not h.endswith("比对结果") or "姓名" in h or "身份证" in h:
                    continue
                if m:
                    cell_highlight_cols.append(h)
                    
            try:
                wb = load_workbook(out_file)
                ws = wb.active
                red_fill = PatternFill(start_color="FFE5E5", end_color="FFE5E5", fill_type="solid")
                
                # 表头上色
                for cell in ws[1]:
                    if cell.value in cell_highlight_cols:
                        cell.fill = red_fill
                        
                # 错误数据上色
                for col in compare_cols:
                    if col in df_result.columns:
                        col_idx = df_result.columns.get_loc(col) + 1
                        for row in range(2, ws.max_row + 1):
                            cell = ws.cell(row=row, column=col_idx)
                            if str(cell.value).startswith("错 (") or str(cell.value) == "系统盘未找到人" or str(cell.value) == "未找到对应系统盘":
                                cell.fill = red_fill
                wb.save(out_file)
            except Exception as e:
                self.log(f"样式保存失败: {e}")
                
            self.progress(100)
            return True, out_file, f"比对完成，输出 {len(df_result)} 行数据"
            
        except Exception as e:
            return False, None, f"数据处理中发生异常: {str(e)}"

# ============================================================================
# 后台工作线程
# ============================================================================

class WorkerThread(QThread):
    """后台处理线程"""
    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int)
    finished_signal = pyqtSignal(bool, str, str)  # success, output_path, msg
    error_signal = pyqtSignal(str)

    def __init__(self, file_paths: List[str], api_key: str, api_base: str, output_dir: str):
        super().__init__()
        self.file_paths = file_paths
        self.api_key = api_key
        self.api_base = api_base
        self.output_dir = output_dir
        self.stop_flag = False

    def stop(self):
        self.stop_flag = True

    def run(self):
        try:
            processor = CompareProcessor(
                file_paths=self.file_paths,
                llm_params={"api_key": self.api_key, "api_base": self.api_base},
                output_dir=self.output_dir,
                log_cb=lambda msg: self.log_signal.emit(msg),
                prog_cb=lambda v: self.progress_signal.emit(v)
            )
            success, output_path, msg = processor.process()
            if self.stop_flag:
                return
            self.finished_signal.emit(success, output_path or "", msg)
        except Exception as e:
            if not self.stop_flag:
                self.finished_signal.emit(False, "", f"线程意外崩溃: {str(e)}")

# ============================================================================
# GUI 界面
# ============================================================================

class FileItemWidget(QWidget):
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
        self.files = []
        self.setup_ui()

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

        self.format_label = QLabel("支持 .xlsx, .xls, .csv, .zip 格式\n支持多个文件，内容类型为单花名册与多系统盘", self)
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
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("API 配置")
        self.setMinimumWidth(500)
        self.setup_ui()

    def setup_ui(self):
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("API 地址:"))
        self.api_base_input = QLineEdit()
        layout.addWidget(self.api_base_input)
        
        layout.addWidget(QLabel("API Key:"))
        self.api_key_input = QLineEdit()
        layout.addWidget(self.api_key_input)
        
        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        layout.addWidget(box)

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
        self.setWindowTitle("对比工具")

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

        self.title = QLabel("对比工具")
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
        self.execute_btn = QPushButton("开始比对")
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
        self.progress_bar.setMaximum(1000)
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
        # 每次对比固定消耗5次
        self.cost_label.setText("处理消耗：5")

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

    def on_execute(self):
        if len(self.drop_area.files) < 2:
            msg = QMessageBox(self)
            msg.setWindowTitle("")
            msg.setText("请拖入至少两个文件进行比对！")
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
            return

        # 弹出确认对话框
        # 每次对比固定消耗5次
        confirm = QMessageBox(self)
        confirm.setWindowTitle("确认处理")
        confirm.setText("本次处理会消耗：5次会话次数")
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

        output_dir = self.output_dir or current_config.get("output_dir")
        if not output_dir or not os.path.exists(output_dir):
            output_dir = os.path.dirname(ConfigManager.CONFIG_FILE)

        if not self.check_write_permission(output_dir):
            msg = QMessageBox(self)
            msg.setWindowTitle("目录访问受限")
            msg.setText(f"输出目录无写入权限：\n{output_dir}\n\n请点击'选择目录'选择其他文件夹。")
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

        self.execute_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.progress_bar.setFormat("处理进度: 0%")

        self.worker = WorkerThread(
            file_paths=self.drop_area.files,
            api_key=api_key,
            api_base=api_base,
            output_dir=output_dir
        )

        self.worker.progress_signal.connect(self.on_progress)
        self.worker.finished_signal.connect(self.on_finished)
        self.worker.error_signal.connect(self.on_error)
        self.worker.log_signal.connect(self.on_log)

        self.processing_start_time = time.time()
        self.process_timer.start(100)

        self.worker.start()

    def update_processing_timer(self):
        elapsed = time.time() - self.processing_start_time
        self.execute_btn.setText(f"处理中（{elapsed:.1f}秒）")

    def on_progress(self, value: int):
        """处理进度更新，支持0-100的范围"""
        self.progress_bar.setValue(value * 10)  # 转换为0-1000范围显示
        self.progress_bar.setFormat(f"处理进度: {value}%")

    def on_finished(self, success, out_path, msg):
        elapsed = time.time() - self.processing_start_time
        self.process_timer.stop()
        self.execute_btn.setText("开始比对")
        self.execute_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        # 确保进度条显示100%
        self.progress_bar.setValue(1000 if success else 0)
        self.progress_bar.setFormat("处理进度: 100%" if success else "处理进度: 0%")

        if success:
            self.last_output_paths = [out_path] if out_path else []
            self.open_file_btn.setEnabled(True)
            self.open_dir_btn.setEnabled(True)
            msg_box = QMessageBox(self)
            msg_box.setWindowTitle("处理完成")
            msg_box.setText(msg)
            msg_box.setIcon(QMessageBox.Icon.Information)
            msg_box.setStyleSheet("""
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
            btn_ok = msg_box.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
            btn_ok.setObjectName("btn_ok")
            msg_box.exec()
            self.on_clear_files()
        else:
            self.open_file_btn.setEnabled(False)
            self.open_dir_btn.setEnabled(False)
            msg_box = QMessageBox(self)
            msg_box.setWindowTitle("处理失败")
            msg_box.setText(msg)
            msg_box.setIcon(QMessageBox.Icon.Warning)
            msg_box.setStyleSheet("""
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
            btn_ok = msg_box.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
            btn_ok.setObjectName("btn_ok")
            msg_box.exec()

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
            msg = QMessageBox(self)
            msg.setWindowTitle("部分文件打开失败")
            msg.setText(error_msg)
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

    def on_open_dir(self):
        if self.last_output_paths:
            try:
                dir_path = os.path.normpath(os.path.dirname(self.last_output_paths[0]))
                os.startfile(dir_path)
            except Exception as e:
                msg = QMessageBox(self)
                msg.setWindowTitle("")
                msg.setText(f"无法打开目录: {e}")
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

    def on_error(self, error: str):
        self.process_timer.stop()
        self.execute_btn.setText("开始比对")
        self.execute_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.progress_bar.setValue(0)
        msg = QMessageBox(self)
        msg.setWindowTitle("错误")
        msg.setText(error)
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

    def on_log(self, msg: str):
        """处理日志信息"""
        print(msg)

    def closeEvent(self, event):
        if hasattr(self, 'worker') and self.worker is not None and self.worker.isRunning():
            self.worker.stop()
            self.worker.wait(1000)
        event.accept()

    def on_stop(self):
        if hasattr(self, 'worker') and self.worker is not None and self.worker.isRunning():
            self.worker.stop()
            self.process_timer.stop()
            self.execute_btn.setText("开始比对")
            self.execute_btn.setEnabled(True)
            self.stop_btn.setEnabled(False)
            self.progress_bar.setValue(0)

if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
