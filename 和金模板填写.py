#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
模板填写工具
==================
支持上传 Excel 模板，利用 AI 识别源数据表头并映射到模板列，自动生成填好的 Excel。
"""

import sys
import os
import json
import time
import re
import uuid
import shutil
import threading
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import requests
from env_config import get_api_config, update_api_config

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QTextEdit, QProgressBar,
    QFileDialog, QMessageBox, QFrame, QDialog, QListWidget, QListWidgetItem,
    QDialogButtonBox, QSizePolicy, QScrollArea, QGroupBox
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QTimer
from PyQt6.QtGui import QDragEnterEvent, QDropEvent, QFont, QCursor, QIcon, QPixmap


DEFAULT_API_BASE, DEFAULT_API_KEY = get_api_config("template")
DEFAULT_MODEL = ""


class ConfigManager:
    @staticmethod
    def get_config_path():
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
        else:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base_dir, "config.json")

    CONFIG_FILE = get_config_path.__func__()

    @staticmethod
    def load() -> Dict[str, Any]:
        default_config = {
            "api_base": DEFAULT_API_BASE,
            "api_key": DEFAULT_API_KEY,
            "output_dir": os.path.dirname(ConfigManager.CONFIG_FILE)
        }
        config_path = ConfigManager.CONFIG_FILE
        if not os.path.exists(config_path):
            return default_config
        try:
            with open(config_path, 'r', encoding='utf-8') as f:
                saved = json.load(f)
                if isinstance(saved, dict):
                    for k, v in saved.items():
                        if k == "output_dir" and v:
                            default_config[k] = v
            return default_config
        except:
            return default_config

    @staticmethod
    def save(config: Dict[str, Any]):
        try:
            update_api_config("template", config.get("api_base", ""), config.get("api_key", ""))
            safe_config = {k: v for k, v in config.items() if k not in ("api_base", "api_key")}
            with open(ConfigManager.CONFIG_FILE, 'w', encoding='utf-8') as f:
                json.dump(safe_config, f, ensure_ascii=False, indent=2)
        except:
            pass


class TemplateManager:
    TEMPLATES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates")

    @staticmethod
    def ensure_dir():
        os.makedirs(TemplateManager.TEMPLATES_DIR, exist_ok=True)

    @staticmethod
    def get_templates() -> List[Dict]:
        TemplateManager.ensure_dir()
        templates = []
        for fname in os.listdir(TemplateManager.TEMPLATES_DIR):
            if fname.endswith(".json"):
                try:
                    with open(os.path.join(TemplateManager.TEMPLATES_DIR, fname), 'r', encoding='utf-8') as f:
                        info = json.load(f)
                    if isinstance(info, dict) and "name" in info and "columns" in info:
                        info["config_file"] = fname
                        templates.append(info)
                except:
                    pass
        return sorted(templates, key=lambda t: t.get("created_at", ""))

    @staticmethod
    def save_template(name: str, file_path: str, columns: List[str]):
        TemplateManager.ensure_dir()
        info = {
            "name": name,
            "file_path": file_path,
            "columns": columns,
            "created_at": datetime.now().isoformat()
        }
        safe_name = re.sub(r'[^\w\u4e00-\u9fff]', '_', name)
        fname = f"template_{safe_name}.json"
        with open(os.path.join(TemplateManager.TEMPLATES_DIR, fname), 'w', encoding='utf-8') as f:
            json.dump(info, f, ensure_ascii=False, indent=2)

    @staticmethod
    def delete_template(config_file: str):
        path = os.path.join(TemplateManager.TEMPLATES_DIR, config_file)
        if os.path.exists(path):
            os.remove(path)

    @staticmethod
    def extract_columns(file_path: str) -> List[str]:
        try:
            df = pd.read_excel(file_path, header=None, nrows=1)
            if df.empty:
                return []
            columns = []
            for val in df.iloc[0]:
                if pd.notna(val):
                    s = str(val).strip()
                    if s:
                        columns.append(s)
            return columns
        except:
            return []


def is_actual_xls_file(file_path):
    try:
        with open(file_path, 'rb') as f:
            return f.read(8) == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'
    except:
        return False


def get_visible_sheet_names(file_path):
    actual_is_xls = is_actual_xls_file(file_path)
    sheet_names = []
    try:
        if actual_is_xls:
            import xlrd
            xls_book = xlrd.open_workbook(file_path)
            sheet_names = [s.name for s in xls_book.sheets() if s.visibility == 0]
            xls_book.release_resources()
        else:
            wb = load_workbook(file_path, read_only=False, data_only=True)
            sheet_names = [s.title for s in wb.worksheets if s.sheet_state in (None, 'visible')]
            wb.close()
    except:
        try:
            xl = pd.ExcelFile(file_path)
            sheet_names = xl.sheet_names
        except:
            pass
    return sheet_names


def extract_header_to_json(data_source_path):
    MAX_COLUMN_LIMIT = 100

    def col_idx_to_letter(idx):
        letter = ''
        while idx > 0:
            idx, remainder = divmod(idx - 1, 26)
            letter = chr(65 + remainder) + letter
        return letter

    def process_single_sheet(sheet_name, path):
        try:
            full_df = pd.read_excel(path, sheet_name=sheet_name, header=None, nrows=10)
            actual_max_column = min(len(full_df.columns), MAX_COLUMN_LIMIT)
            sheet_json = {"rows_data": []}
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
        except:
            return None

    try:
        sheet_names = get_visible_sheet_names(data_source_path)
        all_sheets_json = {}
        for sheet_name in sheet_names:
            sheet_data = process_single_sheet(sheet_name, data_source_path)
            if sheet_data:
                all_sheets_json[sheet_name] = sheet_data
        return json.dumps(all_sheets_json, ensure_ascii=False, indent=2)
    except:
        return None


def clean_json_string(s):
    s = s.strip()
    s = re.sub(r'^```(?:json)?\s*', '', s)
    s = re.sub(r'\s*```$', '', s)
    return s.strip()


class LLMClient:
    def __init__(self, api_key: str, api_base: str = DEFAULT_API_BASE, model: str = DEFAULT_MODEL):
        self.api_key = api_key
        self.api_base = api_base
        self.model = model

    def get_mapping(self, filename: str, header_json: str, template_name: str, template_columns: List[str], max_retries: int = 3) -> Optional[Dict]:
        for retry_num in range(max_retries):
            try:
                cols_str = ", ".join(template_columns)
                user_message = (
                    f"文件名: {filename}\n"
                    f"目标模板: {template_name}\n"
                    f"目标模板列: {cols_str}\n"
                    f"源数据表头结构:\n{header_json}\n\n"
                    "请分析源数据中的每一列对应目标模板中的哪一列，返回JSON映射。"
                    "格式: {\"mapping\": {\"目标列名1\": 源列索引, \"目标列名2\": 源列索引, ...}, \"header_row_index\": 0}"
                    "源列索引从1开始（第一列为1），如果某列无法映射则值为null。"
                )

                headers = {
                    "Content-Type": "application/json",
                    "Authorization": self.api_key
                }
                payload = {
                    "messages": [{"role": "user", "content": user_message}],
                    "sessionId": str(uuid.uuid4()),
                    "source": "api",
                    "extra": {}
                }

                response = requests.post(
                    self.api_base, headers=headers, json=payload, timeout=120, stream=True
                )

                if response.status_code != 200:
                    if retry_num < max_retries - 1:
                        time.sleep(2 ** retry_num)
                        continue
                    return None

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
                        time.sleep(2 ** retry_num)
                        continue
                    return None

                content = content.strip()
                result = self._extract_json(content)
                if result and isinstance(result, dict):
                    return result
                if retry_num < max_retries - 1:
                    time.sleep(2 ** retry_num)
                    continue
                return None
            except:
                if retry_num < max_retries - 1:
                    time.sleep(2 ** retry_num)
                    continue
                return None

    @staticmethod
    def _extract_json(text: str) -> Optional[Dict]:
        def try_parse(s):
            try:
                return json.loads(s)
            except:
                return None
        res = try_parse(text)
        if res and isinstance(res, dict):
            return res
        json_match = re.search(r'```(?:json)?\s*([\s\S]*?)```', text)
        if json_match:
            res = try_parse(json_match.group(1))
            if res and isinstance(res, dict):
                return res
        brace_match = re.search(r'\{[\s\S]*\}', text)
        if brace_match:
            res = try_parse(brace_match.group(0))
            if res and isinstance(res, dict):
                return res
        return None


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
        self.del_btn = QPushButton("\u00d7")
        self.del_btn.setFixedSize(24, 24)
        self.del_btn.setCursor(QCursor(Qt.CursorShape.PointingHandCursor))
        self.del_btn.setStyleSheet("""
            QPushButton {
                background-color: transparent; color: #e74c3c; border: none;
                font-family: "Microsoft YaHei", "Arial", sans-serif;
                font-size: 14px; font-weight: bold; padding: 0px; margin: 0px;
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
    filesDropped = pyqtSignal(list)
    activated = pyqtSignal()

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
        self.icon_label = QLabel("\U0001f4c1", self)
        self.icon_label.setFont(QFont("Segoe UI Emoji", 36))
        self.icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.icon_label)
        self.hint_label = QLabel("拖拽文件到这里", self)
        self.hint_label.setFont(QFont("Microsoft YaHei", 11))
        self.hint_label.setStyleSheet("color: #bdc3c7;")
        self.hint_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.hint_label)
        self.format_label = QLabel("支持 .xlsx, .xls, .csv 格式\n源数据文件", self)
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
        if event.button() == Qt.MouseButton.LeftButton:
            self.activated.emit()
        event.ignore()

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            self.activated.emit()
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

    def dropEvent(self, event):
        self.dragLeaveEvent(None)
        urls = event.mimeData().urls()
        file_paths = []
        for url in urls:
            path = url.toLocalFile()
            if path.lower().endswith(('.xlsx', '.xls', '.csv')):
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


class TemplateDropArea(QFrame):
    """目标模板上传区：仅支持拖拽提交。"""

    templateSelected = pyqtSignal(str)
    activated = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setCursor(QCursor(Qt.CursorShape.ArrowCursor))
        self.setMinimumHeight(100)
        self.setStyleSheet("""
            TemplateDropArea {
                border: 2px dashed #2980b9; border-radius: 10px;
                background-color: transparent;
            }
            TemplateDropArea:hover { border-color: #3498db; }
        """)
        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setContentsMargins(8, 8, 8, 8)
        self.icon_label = QLabel("📄", self)
        self.icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.icon_label.setFont(QFont("Segoe UI Emoji", 24))
        layout.addWidget(self.icon_label)
        self.hint_label = QLabel("拖拽模板到这里", self)
        self.hint_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.hint_label)
        self.format_label = QLabel("支持 .xlsx、.xls", self)
        self.format_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.format_label.setStyleSheet("color: #95a5a6;")
        layout.addWidget(self.format_label)

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self.activated.emit()
        event.ignore()

    def dragEnterEvent(self, event):
        paths = [url.toLocalFile() for url in event.mimeData().urls()]
        if any(path.lower().endswith((".xlsx", ".xls")) for path in paths):
            self.activated.emit()
            event.acceptProposedAction()

    def dropEvent(self, event):
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path.lower().endswith((".xlsx", ".xls")):
                self.templateSelected.emit(path)
                event.acceptProposedAction()
                return

    def set_template_name(self, name):
        self.hint_label.setText(f"已提交模板：{name}")

    def clear(self):
        self.hint_label.setText("拖拽模板到这里")


class TemplateSelectorDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("选择模板")
        self.setMinimumWidth(500)
        self.setMinimumHeight(400)
        self.selected_template = None
        self.setup_ui()

    def setup_ui(self):
        self.setStyleSheet("""
            QDialog { background-color: #2c3e50; }
            QLabel { color: #ecf0f1; font-family: "Microsoft YaHei"; }
            QPushButton {
                padding: 8px 16px; background-color: #3498db; color: white;
                border: none; border-radius: 6px; font-size: 12px;
                font-family: "Microsoft YaHei";
            }
            QPushButton:hover { background-color: #2980b9; }
            QPushButton.btn_danger {
                background-color: #e74c3c;
            }
            QPushButton.btn_danger:hover { background-color: #c0392b; }
            QPushButton.btn_upload {
                background-color: #27ae60;
            }
            QPushButton.btn_upload:hover { background-color: #2ecc71; }
            QListWidget {
                border: 1px solid #3498db; border-radius: 8px;
                background-color: #34495e; font-size: 12px; color: #ecf0f1;
                font-family: "Microsoft YaHei";
            }
            QListWidget::item { padding: 10px; border-bottom: 1px solid #3d566e; }
            QListWidget::item:selected { background-color: #3498db; color: white; }
        """)

        layout = QVBoxLayout(self)
        layout.setSpacing(12)
        layout.setContentsMargins(15, 15, 15, 15)

        title = QLabel("请选择已保存的模板")
        title.setFont(QFont("Microsoft YaHei", 11, QFont.Weight.Bold))
        layout.addWidget(title)

        self.template_list = QListWidget()
        self.template_list.setMinimumHeight(200)
        layout.addWidget(self.template_list, 1)

        self.load_templates()

        btn_layout = QHBoxLayout()
        self.delete_btn = QPushButton("删除选中模板")
        self.delete_btn.setStyleSheet("background-color: #e74c3c;")
        self.delete_btn.clicked.connect(self.on_delete)
        btn_layout.addWidget(self.delete_btn)

        btn_layout.addStretch()
        layout.addLayout(btn_layout)

        bottom_layout = QHBoxLayout()
        self.cancel_btn = QPushButton("取消")
        self.cancel_btn.setStyleSheet("background-color: #7f8c8d;")
        self.cancel_btn.clicked.connect(self.reject)
        bottom_layout.addWidget(self.cancel_btn)

        self.confirm_btn = QPushButton("确认选择")
        self.confirm_btn.setEnabled(False)
        self.confirm_btn.clicked.connect(self.on_confirm)
        bottom_layout.addWidget(self.confirm_btn)

        layout.addLayout(bottom_layout)

        self.template_list.currentItemChanged.connect(self.on_selection_changed)

    def load_templates(self):
        self.template_list.clear()
        self.templates = TemplateManager.get_templates()
        if not self.templates:
            item = QListWidgetItem("(暂无模板，请从左侧文件树提交模板)")
            item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsSelectable)
            self.template_list.addItem(item)
        for t in self.templates:
            cols_str = ", ".join(t["columns"][:5])
            if len(t["columns"]) > 5:
                cols_str += "..."
            display = f"{t['name']}  ({len(t['columns'])}列)"
            item = QListWidgetItem(display)
            item.setData(Qt.ItemDataRole.UserRole, t)
            self.template_list.addItem(item)

    def on_selection_changed(self, current, previous):
        self.confirm_btn.setEnabled(current is not None and current.data(Qt.ItemDataRole.UserRole) is not None)

    def on_delete(self):
        item = self.template_list.currentItem()
        if not item:
            return
        t = item.data(Qt.ItemDataRole.UserRole)
        if not t:
            return
        if "config_file" not in t:
            return
        msg = QMessageBox(self)
        msg.setWindowTitle("确认删除")
        msg.setText(f"确定要删除模板\"{t['name']}\"吗？")
        msg.setIcon(QMessageBox.Icon.Question)
        msg.setStyleSheet("""
            QMessageBox { background-color: #2c3e50; }
            QLabel { color: #ecf0f1; }
            QPushButton {
                background-color: transparent; border: 1px solid #7f8c8d;
                border-radius: 4px; color: #ecf0f1; padding: 6px 16px;
            }
            QPushButton:hover { background-color: #34495e; }
        """)
        ok_btn = msg.addButton("确认删除", QMessageBox.ButtonRole.AcceptRole)
        cancel_btn = msg.addButton("取消", QMessageBox.ButtonRole.RejectRole)
        msg.exec()
        if msg.clickedButton() == ok_btn:
            TemplateManager.delete_template(t["config_file"])
            self.load_templates()

    def on_confirm(self):
        item = self.template_list.currentItem()
        if item:
            self.selected_template = item.data(Qt.ItemDataRole.UserRole)
            self.accept()


class MainWindow(QMainWindow):
    inputAreaChanged = pyqtSignal(str)

    def __init__(self):
        super().__init__()
        self.worker = None
        self.config = ConfigManager.load()
        self.api_base = self.config.get("api_base", DEFAULT_API_BASE)
        self.api_key = self.config.get("api_key", DEFAULT_API_KEY)
        self.output_dir = self.config.get("output_dir", os.path.dirname(ConfigManager.CONFIG_FILE))
        self.last_output_paths = []
        self.selected_template = None
        self.active_input_area = "template"
        self.process_timer = QTimer()
        self.process_timer.timeout.connect(self.update_processing_timer)
        self.processing_start_time = 0
        self.setup_ui()

    def setup_ui(self):
        self.setWindowTitle("模板填写工具")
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
            QMainWindow { background-color: #2c3e50; }
            QLabel { color: #ecf0f1; font-family: "Microsoft YaHei"; }
            QLineEdit {
                padding: 8px 12px; border: 2px solid #34495e;
                border-radius: 8px; font-size: 13px;
                background-color: #34495e; color: #ecf0f1;
            }
            QLineEdit:focus { border-color: #3498db; }
            QPushButton {
                padding: 12px 24px; background-color: #3498db;
                color: white; border: none; border-radius: 8px;
                font-size: 14px; font-weight: bold;
                font-family: "Microsoft YaHei";
            }
            QPushButton:hover { background-color: #2980b9; }
            QPushButton:pressed { background-color: #2472a4; }
            QPushButton:disabled { background-color: #34495e; color: #7f8c8d; }
            QTextEdit {
                border: 2px solid #34495e; border-radius: 8px; padding: 8px;
                font-family: Consolas, "Microsoft YaHei";
                font-size: 12px; background-color: #1a252f; color: #ecf0f1;
            }
            QProgressBar {
                border: 2px solid #34495e; border-radius: 8px;
                text-align: center; font-weight: bold;
                background-color: #34495e; color: #ecf0f1;
            }
            QProgressBar::chunk { background-color: #27ae60; border-radius: 6px; }
            QListWidget {
                border: 1px solid #34495e; border-radius: 8px;
                background-color: #34495e; font-size: 11px; color: #ecf0f1;
            }
            QListWidget::item { padding: 4px; color: #ecf0f1; }
            QListWidget::item:selected { background-color: #3498db; color: white; }
            QGroupBox {
                border: 2px solid #3498db; border-radius: 10px;
                margin-top: 10px; font-size: 13px; font-weight: bold;
                color: #ecf0f1; font-family: "Microsoft YaHei";
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top center;
                padding: 0 10px;
            }
        """)

        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setSpacing(5)
        layout.setContentsMargins(20, 8, 20, 20)

        top_layout = QHBoxLayout()
        self.config_btn = QPushButton("配置")
        self.config_btn.setStyleSheet("""
            QPushButton {
                padding: 8px 16px; background-color: #95a5a6;
                font-size: 12px; min-width: 80px;
            }
            QPushButton:hover { background-color: #7f8c8d; }
        """)
        self.config_btn.clicked.connect(self.on_config)
        top_layout.addWidget(self.config_btn)
        top_layout.addStretch()
        self.title = QLabel("模板填写工具")
        self.title.setFont(QFont("Microsoft YaHei", 18, QFont.Weight.Bold))
        top_layout.addWidget(self.title)
        top_layout.addStretch()

        self.view_log_btn = QPushButton("查看日志")
        self.view_log_btn.setStyleSheet("""
            QPushButton {
                padding: 8px 16px; background-color: #95a5a6;
                font-size: 12px; min-width: 80px;
            }
            QPushButton:hover { background-color: #7f8c8d; }
        """)
        self.view_log_btn.clicked.connect(self.on_view_log)
        top_layout.addWidget(self.view_log_btn)

        layout.addLayout(top_layout)

        middle_container = QWidget()
        middle_layout = QVBoxLayout(middle_container)
        middle_layout.setContentsMargins(0, 0, 0, 5)
        middle_layout.setSpacing(5)

        self.template_group = QGroupBox("步骤一: 选择模板")
        template_layout = QVBoxLayout(self.template_group)

        self.template_drop_area = TemplateDropArea()
        self.template_drop_area.templateSelected.connect(self.set_template_from_file)
        self.template_drop_area.activated.connect(lambda: self.set_active_input_area("template"))
        template_layout.addWidget(self.template_drop_area)

        self.template_info_label = QLabel("尚未选择模板")
        self.template_info_label.setWordWrap(True)
        self.template_info_label.setStyleSheet("color: #e67e22; font-size: 12px;")
        template_layout.addWidget(self.template_info_label)

        self.template_cols_label = QLabel("")
        self.template_cols_label.setWordWrap(True)
        self.template_cols_label.setStyleSheet("color: #bdc3c7; font-size: 10px;")
        template_layout.addWidget(self.template_cols_label)

        template_btn_layout = QHBoxLayout()
        self.select_template_btn = QPushButton("选择已有模板")
        self.select_template_btn.setStyleSheet("""
            QPushButton { padding: 8px 16px; font-size: 12px; }
        """)
        self.select_template_btn.clicked.connect(self.on_select_template)
        template_btn_layout.addWidget(self.select_template_btn)

        self.clear_template_btn = QPushButton("清除模板")
        self.clear_template_btn.setStyleSheet("""
            QPushButton { padding: 8px 16px; font-size: 12px; background-color: #e74c3c; }
            QPushButton:hover { background-color: #c0392b; }
        """)
        self.clear_template_btn.setEnabled(False)
        self.clear_template_btn.clicked.connect(self.on_clear_template)
        template_btn_layout.addWidget(self.clear_template_btn)

        template_btn_layout.addStretch()
        template_layout.addLayout(template_btn_layout)
        middle_layout.addWidget(self.template_group)

        self.data_group = QGroupBox("步骤二: 上传源数据")
        data_layout = QVBoxLayout(self.data_group)

        self.drop_area = DropArea()
        self.drop_area.filesDropped.connect(self.on_files_changed)
        self.drop_area.activated.connect(lambda: self.set_active_input_area("source"))
        data_layout.addWidget(self.drop_area)

        self.file_list_label = QLabel("已选文件:")
        self.file_list_label.setFont(QFont("Microsoft YaHei", 10))
        self.file_list_label.setVisible(False)
        data_layout.addWidget(self.file_list_label)

        self.file_list = QListWidget()
        self.file_list.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.file_list.setVisible(False)
        data_layout.addWidget(self.file_list)

        self.clear_btn = QPushButton("清除文件列表")
        self.clear_btn.setStyleSheet("""
            QPushButton { padding: 6px 12px; background-color: #e74c3c; font-size: 11px; }
            QPushButton:hover { background-color: #c0392b; }
        """)
        self.clear_btn.clicked.connect(self.on_clear_files)
        self.clear_btn.setVisible(False)
        data_layout.addWidget(self.clear_btn)

        middle_layout.addWidget(self.data_group, 1)

        self.set_active_input_area("template")

        layout.addWidget(middle_container, 1)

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
            QPushButton { padding: 6px 12px; background-color: #95a5a6; font-size: 11px; }
            QPushButton:hover { background-color: #7f8c8d; }
        """)
        self.select_dir_btn.clicked.connect(self.on_select_output_dir)
        output_layout.addWidget(self.select_dir_btn)
        footer_layout.addLayout(output_layout)

        button_layout = QHBoxLayout()
        self.execute_btn = QPushButton("开始处理")
        self.execute_btn.clicked.connect(self.on_execute)
        button_layout.addWidget(self.execute_btn)

        self.stop_btn = QPushButton("终止处理")
        self.stop_btn.setEnabled(False)
        self.stop_btn.setStyleSheet("""
            QPushButton { background-color: #e74c3c; }
            QPushButton:hover { background-color: #c0392b; }
            QPushButton:pressed { background-color: #a93226; }
            QPushButton:disabled { background-color: #bdc3c7; color: #7f8c8d; }
        """)
        self.stop_btn.clicked.connect(self.on_stop)
        button_layout.addWidget(self.stop_btn)
        footer_layout.addLayout(button_layout)

        action_layout = QHBoxLayout()
        self.open_file_btn = QPushButton("打开输出文件")
        self.open_file_btn.setEnabled(False)
        self.open_file_btn.setStyleSheet("""
            QPushButton { background-color: #16a085; font-size: 12px; padding: 10px; }
            QPushButton:hover { background-color: #1abc9c; }
            QPushButton:disabled { background-color: #bdc3c7; color: #7f8c8d; }
        """)
        self.open_file_btn.clicked.connect(self.on_open_file)

        self.open_dir_btn = QPushButton("打开所在目录")
        self.open_dir_btn.setEnabled(False)
        self.open_dir_btn.setStyleSheet("""
            QPushButton { background-color: #f39c12; font-size: 12px; padding: 10px; }
            QPushButton:hover { background-color: #f1c40f; }
            QPushButton:disabled { background-color: #bdc3c7; color: #7f8c8d; }
        """)
        self.open_dir_btn.clicked.connect(self.on_open_dir)

        action_layout.addWidget(self.open_file_btn)
        action_layout.addWidget(self.open_dir_btn)
        footer_layout.addLayout(action_layout)

        self.progress_bar = QProgressBar()
        self.progress_bar.setMinimum(0)
        self.progress_bar.setMaximum(100)
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(False)
        self.progress_bar.setFixedHeight(20)
        self.progress_bar.setFormat("准备就绪")
        self.progress_bar.setTextVisible(True)
        footer_layout.addWidget(self.progress_bar)

        self.log_output = QTextEdit()
        self.log_output.setReadOnly(True)
        self.log_output.setMaximumHeight(120)
        self.log_output.setVisible(False)
        footer_layout.addWidget(self.log_output)

        layout.addWidget(footer_container)

    def set_active_input_area(self, area):
        """设置左侧文件树当前要提交到的区域。"""
        self.active_input_area = area
        if hasattr(self, "template_group"):
            self.template_group.setTitle("步骤一: 选择模板" + ("（当前）" if area == "template" else ""))
        if hasattr(self, "data_group"):
            self.data_group.setTitle("步骤二: 上传源数据" + ("（当前）" if area == "source" else ""))
        self.inputAreaChanged.emit(area)

    def on_select_template(self):
        dialog = TemplateSelectorDialog(self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.selected_template = dialog.selected_template
            if self.selected_template:
                self.template_info_label.setText(f"已选模板: {self.selected_template['name']}")
                self.template_info_label.setStyleSheet("color: #27ae60; font-size: 12px;")
                cols = self.selected_template.get("columns", [])
                cols_str = ", ".join(cols)
                self.template_cols_label.setText(f"模板列 ({len(cols)}列): {cols_str}")
                self.clear_template_btn.setEnabled(True)
                self.template_drop_area.set_template_name(self.selected_template['name'])

    def set_template_from_file(self, file_path):
        """使用左侧文件树提交的 Excel 作为目标模板。"""
        if not file_path.lower().endswith((".xlsx", ".xls")):
            QMessageBox.warning(self, "提示", "模板必须是 .xlsx 或 .xls 文件。")
            return False

        columns = TemplateManager.extract_columns(file_path)
        if not columns:
            QMessageBox.warning(self, "提示", "无法读取模板文件的表头，请确保第一行是列名。")
            return False

        name = Path(file_path).stem
        TemplateManager.save_template(name, file_path, columns)
        self.selected_template = {
            "name": name,
            "file_path": file_path,
            "columns": columns,
            "created_at": datetime.now().isoformat()
        }
        self.template_info_label.setText(f"已选模板: {name}")
        self.template_info_label.setStyleSheet("color: #27ae60; font-size: 12px;")
        self.template_cols_label.setText(f"模板列 ({len(columns)}列): {', '.join(columns)}")
        self.clear_template_btn.setEnabled(True)
        self.template_drop_area.set_template_name(name)
        return True

    def on_clear_template(self):
        self.selected_template = None
        self.template_info_label.setText("尚未选择模板")
        self.template_info_label.setStyleSheet("color: #e67e22; font-size: 12px;")
        self.template_cols_label.setText("")
        self.clear_template_btn.setEnabled(False)
        self.template_drop_area.clear()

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

    def check_write_permission(self, directory: str) -> bool:
        if not directory or not os.path.exists(directory):
            return False
        test_file = os.path.join(directory, f".write_test_{int(time.time())}")
        try:
            with open(test_file, 'w') as f:
                f.write('test')
            os.remove(test_file)
            return True
        except:
            return False

    def on_config(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("API 配置")
        dialog.setMinimumWidth(500)
        dialog.setStyleSheet("""
            QDialog { background-color: #2c3e50; }
            QLabel { color: #ecf0f1; font-family: "Microsoft YaHei"; }
            QLineEdit {
                background-color: #34495e; color: #ecf0f1;
                border: 1px solid #3498db; border-radius: 6px; padding: 6px 8px;
            }
            QPushButton {
                background-color: transparent; border: 1px solid #7f8c8d;
                border-radius: 4px; color: #ecf0f1; padding: 6px 16px;
            }
            QPushButton:hover { background-color: #34495e; }
            QPushButton#btn_ok { border: 1px solid #3498db; }
        """)
        layout = QVBoxLayout(dialog)
        layout.addWidget(QLabel("API 地址:"))
        base_input = QLineEdit()
        base_input.setPlaceholderText("留空使用默认值")
        layout.addWidget(base_input)
        layout.addWidget(QLabel("API Key:"))
        key_input = QLineEdit()
        key_input.setPlaceholderText("留空使用默认值")
        layout.addWidget(key_input)

        button_box = QDialogButtonBox()
        btn_ok = button_box.addButton("确认", QDialogButtonBox.ButtonRole.AcceptRole)
        btn_ok.setObjectName("btn_ok")
        btn_cancel = button_box.addButton("取消", QDialogButtonBox.ButtonRole.RejectRole)
        button_box.accepted.connect(dialog.accept)
        button_box.rejected.connect(dialog.reject)
        layout.addWidget(button_box)

        if dialog.exec() == QDialog.DialogCode.Accepted:
            runtime_base = base_input.text().strip()
            runtime_key = key_input.text().strip()
            if runtime_base:
                self.api_base = runtime_base
                self.config["api_base"] = runtime_base
            if runtime_key:
                self.api_key = runtime_key
                self.config["api_key"] = runtime_key
            if runtime_base or runtime_key:
                ConfigManager.save(self.config)

    def on_select_output_dir(self):
        new_dir = QFileDialog.getExistingDirectory(
            self, "选择输出文件夹", self.output_dir,
            QFileDialog.Option.ShowDirsOnly | QFileDialog.Option.DontUseNativeDialog
        )
        if new_dir:
            if not self.check_write_permission(new_dir):
                self.custom_msg_box("warning", "提示", "所选目录无写入权限，请选择其他目录。")
                return
            self.output_dir = new_dir
            self.output_dir_label.setText(f"输出目录: {self.output_dir}")
            self.config["output_dir"] = self.output_dir
            ConfigManager.save(self.config)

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

    def append_log(self, msg: str):
        self.log_output.append(msg)

    def on_view_log(self):
        self.log_output.setVisible(not self.log_output.isVisible())

    def on_execute(self):
        if not self.selected_template:
            self.custom_msg_box("warning", "提示", "请先选择模板")
            return
        if not self.drop_area.files:
            self.custom_msg_box("warning", "提示", "请先拖入要处理的源数据文件")
            return

        current_config = ConfigManager.load()
        api_key = self.api_key or current_config.get("api_key")
        api_base = self.api_base or current_config.get("api_base")

        if not api_key:
            self.custom_msg_box("warning", "提示", "未找到 API Key，请先点击配置进行设置。")
            return

        output_dir = self.output_dir or current_config.get("output_dir")
        if not output_dir or not os.path.exists(output_dir):
            output_dir = os.path.dirname(ConfigManager.CONFIG_FILE)

        if not self.check_write_permission(output_dir):
            self.custom_msg_box("critical", "错误", "输出目录无写入权限，请选择其他目录。")
            return

        self.execute_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.progress_bar.setFormat("处理进度: 0%")
        self.log_output.setVisible(True)
        self.log_output.clear()

        self.worker = WorkerThread(
            file_paths=self.drop_area.files,
            api_key=api_key,
            api_base=api_base,
            output_dir=output_dir,
            template=self.selected_template
        )
        self.worker.log_signal.connect(self.append_log)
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
        self.progress_bar.setValue(self.progress_bar.maximum())
        self.progress_bar.setFormat("处理进度: 100%")

        self.last_output_paths = output_paths
        self.open_file_btn.setEnabled(True)
        self.open_dir_btn.setEnabled(True)

        summary_msg = f"处理完成（耗时 {elapsed:.1f} 秒）\n\n成功: {success} 个文件\n失败: {failure} 个文件"
        if output_paths:
            summary_msg += "\n\n生成文件：\n"
            for op in output_paths:
                summary_msg += f"- {Path(op).name}\n"
        if failed_files:
            summary_msg += "\n失败文件：\n"
            for ff in failed_files:
                summary_msg += f"- {Path(ff).name}\n"

        self.custom_msg_box("information", "处理完成", summary_msg)

    def on_open_file(self):
        if not self.last_output_paths:
            return
        for output_path in self.last_output_paths:
            try:
                os.startfile(os.path.normpath(output_path))
                time.sleep(0.1)
            except:
                pass

    def on_open_dir(self):
        if self.last_output_paths:
            try:
                dir_path = os.path.normpath(os.path.dirname(self.last_output_paths[0]))
                os.startfile(dir_path)
            except:
                pass

    def on_error(self, error: str):
        self.process_timer.stop()
        self.execute_btn.setText("开始处理")
        self.execute_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.progress_bar.setValue(0)
        self.custom_msg_box("critical", "错误", error)

    def on_stop(self):
        if self.worker and self.worker.isRunning():
            self.worker.stop()
            self.process_timer.stop()
            self.execute_btn.setText("开始处理")
            self.execute_btn.setEnabled(True)
            self.stop_btn.setEnabled(False)
            self.progress_bar.setValue(0)

    def closeEvent(self, event):
        if self.worker and self.worker.isRunning():
            self.worker.stop()
            self.worker.wait(1000)
        event.accept()


class WorkerThread(QThread):
    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int, int)
    finished_signal = pyqtSignal(list, int, int, list)
    error_signal = pyqtSignal(str)

    def __init__(self, file_paths: List[str], api_key: str, api_base: str, output_dir: str, template: dict):
        super().__init__()
        self.file_paths = file_paths
        self.api_key = api_key
        self.api_base = api_base
        self.output_dir = output_dir
        self.template = template
        self.stop_flag = False

    def stop(self):
        self.stop_flag = True

    def run(self):
        try:
            llm = LLMClient(api_key=self.api_key, api_base=self.api_base)
            success_outputs = []
            failed_files = []
            total = len(self.file_paths)
            template_cols = self.template.get("columns", [])

            for idx, file_path in enumerate(self.file_paths):
                if self.stop_flag:
                    self.error_signal.emit("处理已被用户终止")
                    return

                filename = Path(file_path).name
                self.log_signal.emit(f"处理文件: {filename}")

                # Step 1: Extract headers
                self.log_signal.emit("  [1/3] 提取表头结构...")
                header_json = extract_header_to_json(file_path)
                if not header_json:
                    self.log_signal.emit(f"  \u2717 提取失败: {filename}")
                    failed_files.append(file_path)
                    progress = int((idx + 1) / total * 100)
                    self.progress_signal.emit(progress, 100)
                    continue

                self.log_signal.emit("  \u2713 表头提取成功")

                # Step 2: AI mapping
                self.log_signal.emit("  [2/3] AI 映射中...")
                mapping_result = llm.get_mapping(
                    filename, header_json,
                    self.template["name"], template_cols
                )
                if not mapping_result:
                    self.log_signal.emit(f"  \u2717 AI 映射失败: {filename}")
                    failed_files.append(file_path)
                    progress = int((idx + 1) / total * 100)
                    self.progress_signal.emit(progress, 100)
                    continue

                self.log_signal.emit(f"  \u2713 AI 映射成功")

                # Step 3: Generate filled Excel
                self.log_signal.emit("  [3/3] 生成填好的 Excel...")
                try:
                    # Read source data
                    df_src = pd.read_excel(file_path, header=None)
                    mapping = mapping_result.get("mapping", {})
                    header_row = mapping_result.get("header_row_index", 0)

                    if isinstance(header_row, dict):
                        header_row = 0
                    try:
                        header_row = int(header_row)
                    except:
                        header_row = 0

                    # Create output DataFrame with template columns
                    df_out = pd.DataFrame(columns=template_cols)
                    data_start = header_row + 1
                    if data_start >= len(df_src):
                        self.log_signal.emit(f"  \u2717 无数据行: {filename}")
                        failed_files.append(file_path)
                        progress = int((idx + 1) / total * 100)
                        self.progress_signal.emit(progress, 100)
                        continue

                    df_data = df_src.iloc[data_start:].reset_index(drop=True)

                    for t_col in template_cols:
                        src_idx = mapping.get(t_col)
                        if src_idx is not None:
                            try:
                                src_idx = int(src_idx) - 1  # Convert to 0-based
                                if 0 <= src_idx < df_data.shape[1]:
                                    df_out[t_col] = df_data.iloc[:, src_idx].values
                                else:
                                    df_out[t_col] = ""
                            except:
                                df_out[t_col] = ""
                        else:
                            df_out[t_col] = ""

                    # Save
                    base_name = os.path.splitext(filename)[0]
                    output_filename = f"填好_{self.template['name']}_{base_name}.xlsx"
                    output_path = os.path.join(self.output_dir, output_filename)

                    try:
                        df_out.to_excel(output_path, index=False, engine='openpyxl')
                        self.log_signal.emit(f"  \u2713 生成成功: {output_filename}")
                        success_outputs.append(output_path)
                    except PermissionError:
                        fallback = output_path.replace(".xlsx", f"_{datetime.now().strftime('%H%M%S')}.xlsx")
                        df_out.to_excel(fallback, index=False, engine='openpyxl')
                        self.log_signal.emit(f"  \u2713 已另存为: {Path(fallback).name}")
                        success_outputs.append(fallback)
                    except Exception as e:
                        self.log_signal.emit(f"  \u2717 保存失败: {e}")
                        failed_files.append(file_path)

                except Exception as e:
                    self.log_signal.emit(f"  \u2717 处理失败: {filename} - {e}")
                    failed_files.append(file_path)

                progress = int((idx + 1) / total * 100)
                self.progress_signal.emit(progress, 100)

            self.finished_signal.emit(
                success_outputs, len(success_outputs),
                len(failed_files), failed_files
            )

        except Exception as e:
            self.error_signal.emit(f"处理异常: {str(e)}")


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
