import sys
import os
import json
import shutil
import subprocess
import threading
from datetime import datetime
import pandas as pd
from env_config import get_api_config, update_api_config

try:
    import winreg
except ImportError:  # winreg 仅在 Windows 上存在
    winreg = None

from PyQt6.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QPushButton,
    QLabel,
    QStackedWidget,
    QDialog,
    QLineEdit,
    QDialogButtonBox,
    QListWidget,
    QListWidgetItem,
    QInputDialog,
    QButtonGroup,
    QScrollArea,
    QSizePolicy,
    QFrame,
    QTreeView,
    QAbstractItemView,
    QMessageBox,
    QFileDialog,
    QCheckBox,
    QTableWidget,
    QTableWidgetItem,
    QComboBox,
    QHeaderView,
    QColorDialog,
    QSplitter,
    QProxyStyle,
    QStyle
)
from PyQt6.QtCore import Qt, QDir, QSize, QPointF, pyqtSignal, QTimer
from PyQt6.QtGui import (
    QFont, QPixmap, QImage, QColor, QIcon, QPainter, QPolygonF, QFileSystemModel
)


def detect_system_theme():
    """检测当前系统的主题模式"""
    if winreg is None:
        # macOS/Linux 上交给 Qt 使用一个稳定的默认值，用户仍可在界面内切换。
        return True
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")
        value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
        # 值为0表示深色模式，1表示浅色模式
        return not bool(value)  # 返回True表示深色模式
    except Exception:
        # 如果注册表键不存在，默认返回深色模式
        return True


def derive_accent_colors(base_color):
    """从基调色推导强调色，并保持接近默认蓝色按钮的明暗对比。"""
    base = QColor(base_color)
    hue, saturation, _lightness, alpha = base.getHsl()
    if hue < 0:
        saturation = 0
        hue = 0
    else:
        saturation = max(saturation, 150)
    accent = QColor()
    accent.setHsl(hue, saturation, 145 if base.lightness() < 135 else 125, alpha)
    return accent.name(), accent.darker(115).name(), accent.darker(130).name()


def derive_mode_variant(base_color, text_color, dark_mode):
    """只转换背景的明暗版本，用户明确选择的字体颜色保持不变。"""
    def adjusted(color_value, target_lightness):
        color = QColor(color_value)
        hue, saturation, _lightness, alpha = color.getHsl()
        result = QColor()
        if hue < 0:
            result.setHsl(0, 0, target_lightness, alpha)
        else:
            result.setHsl(hue, saturation, target_lightness, alpha)
        return result.name()

    if dark_mode:
        return adjusted(base_color, 58), QColor(text_color).name()
    return adjusted(base_color, 235), QColor(text_color).name()


def infer_legacy_font_color(theme_colors, fallback=""):
    """从旧版自动明暗字体中恢复用户最初选择的字体颜色。"""
    dark_text = theme_colors.get("dark", {}).get("text", "")
    light_text = theme_colors.get("light", {}).get("text", "")
    dark_valid = QColor(dark_text).isValid()
    light_valid = QColor(light_text).isValid()
    if dark_valid and light_valid:
        # 旧版由深色生成浅色时会把字体亮度固定为 38，反向则固定为 232。
        if QColor(light_text).lightness() == 38 and QColor(dark_text).lightness() != 232:
            return QColor(dark_text).name()
        if QColor(dark_text).lightness() == 232 and QColor(light_text).lightness() != 38:
            return QColor(light_text).name()
        return QColor(dark_text).name()
    if dark_valid:
        return QColor(dark_text).name()
    if light_valid:
        return QColor(light_text).name()
    return QColor(fallback).name() if QColor(fallback).isValid() else ""


BUILTIN_COLOR_PRESETS = [
    {"name": "经典蓝", "dark": ("#2c3e50", "#ecf0f1"), "light": ("#edf4fa", "#23313f")},
    {"name": "翡翠绿", "dark": ("#173d36", "#e9fff8"), "light": ("#e8f5f0", "#173c34")},
    {"name": "暖橙", "dark": ("#4a2f1f", "#fff2df"), "light": ("#fff3e6", "#4b2b17")},
    {"name": "雅致紫", "dark": ("#3d2b52", "#f5eaff"), "light": ("#f2eafa", "#372446")},
    {"name": "石墨灰", "dark": ("#30343b", "#f0f2f5"), "light": ("#f1f2f4", "#2d3137")},
]


BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def get_app_data_dir():
    """返回可持久写入的程序数据目录。"""
    if not getattr(sys, "frozen", False):
        return BASE_DIR
    if sys.platform == "darwin":
        return os.path.join(os.path.expanduser("~/Library/Application Support"), "和金工具")
    return os.path.dirname(sys.executable)


APP_DATA_DIR = get_app_data_dir()
os.makedirs(APP_DATA_DIR, exist_ok=True)


def open_path(path):
    """使用当前操作系统的默认程序打开文件或目录。"""
    if sys.platform == "darwin":
        subprocess.run(["open", path], check=False)
    elif os.name == "nt":
        os.startfile(path)
    else:
        subprocess.run(["xdg-open", path], check=False)


# 各历史子模块使用 os.startfile；在 macOS/Linux 上提供兼容实现。
if not hasattr(os, "startfile"):
    os.startfile = open_path

# 添加当前目录到Python路径，确保可以导入模块
sys.path.insert(0, BASE_DIR)

# 正常导入模块
import 和金代发模版 as payroll_module
import 和金对比 as compare_module
import 和金汇总 as summary_module
import 和金模板填写 as template_module


class UnifiedConfigManager:
    CONFIG_FILE = os.path.join(APP_DATA_DIR, "config.json")

    @staticmethod
    def load():
        default_config = {
            "payroll": dict(zip(("api_url", "api_key"), get_api_config("payroll"))),
            "compare": dict(zip(("api_url", "api_key"), get_api_config("compare"))),
            "summary": dict(zip(("api_url", "api_key"), get_api_config("summary"))),
            "template": dict(zip(("api_url", "api_key"), get_api_config("template"))),
            "summary_garbage_keywords": summary_module.DEFAULT_GARBAGE_KEYWORDS.copy(),
            "output_dir": os.path.expanduser("~/Downloads") if getattr(sys, "frozen", False) else BASE_DIR,
            "gui_base_color": "",
            "gui_text_color": "",
            "gui_font_color": "",
            "gui_theme_colors": {},
            "gui_theme_source": "default",
            "gui_builtin_preset": "",
            "gui_color_presets": [],
            "recent_files": [],
            "sidebar_width": 310,
            "file_panel_splitter_sizes": [420, 180]
        }
        if not os.path.exists(UnifiedConfigManager.CONFIG_FILE):
            bundled_config = os.path.join(BASE_DIR, "config.json")
            if bundled_config != UnifiedConfigManager.CONFIG_FILE and os.path.exists(bundled_config):
                try:
                    shutil.copy2(bundled_config, UnifiedConfigManager.CONFIG_FILE)
                except OSError:
                    pass
        if os.path.exists(UnifiedConfigManager.CONFIG_FILE):
            try:
                with open(UnifiedConfigManager.CONFIG_FILE, "r", encoding="utf-8") as f:
                    saved = json.load(f)
                if isinstance(saved, dict):
                    # API 信息只从环境变量/.env 读取，旧 JSON 不再覆盖。
                    if isinstance(saved.get("summary_garbage_keywords"), list):
                        default_config["summary_garbage_keywords"] = saved.get("summary_garbage_keywords")
                    if isinstance(saved.get("garbage_keywords"), list):
                        default_config["summary_garbage_keywords"] = saved.get("garbage_keywords")
                    if isinstance(saved.get("output_dir"), str) and os.path.isdir(saved.get("output_dir")):
                        default_config["output_dir"] = saved.get("output_dir")
                    for color_key in ("gui_base_color", "gui_text_color", "gui_font_color"):
                        color_value = saved.get(color_key, "")
                        if isinstance(color_value, str) and (not color_value or QColor(color_value).isValid()):
                            default_config[color_key] = color_value
                    theme_colors = saved.get("gui_theme_colors")
                    if isinstance(theme_colors, dict):
                        valid_modes = {}
                        for mode in ("dark", "light"):
                            values = theme_colors.get(mode)
                            if (
                                isinstance(values, dict)
                                and isinstance(values.get("base"), str)
                                and isinstance(values.get("text"), str)
                                and QColor(values["base"]).isValid()
                                and QColor(values["text"]).isValid()
                            ):
                                valid_modes[mode] = {"base": values["base"], "text": values["text"]}
                        default_config["gui_theme_colors"] = valid_modes
                    theme_source = saved.get("gui_theme_source")
                    if theme_source in ("default", "builtin", "custom"):
                        default_config["gui_theme_source"] = theme_source
                    elif (
                        default_config["gui_theme_colors"]
                        or default_config["gui_base_color"]
                        or default_config["gui_text_color"]
                        or default_config["gui_font_color"]
                    ):
                        # 旧配置没有来源标记时一律尊重为自定义，绝不猜测是否来自内置预设。
                        default_config["gui_theme_source"] = "custom"
                    builtin_preset = saved.get("gui_builtin_preset", "")
                    builtin_names = {item["name"] for item in BUILTIN_COLOR_PRESETS}
                    if isinstance(builtin_preset, str) and builtin_preset in builtin_names:
                        default_config["gui_builtin_preset"] = builtin_preset
                    presets = saved.get("gui_color_presets")
                    if isinstance(presets, list):
                        valid_presets = []
                        for item in presets:
                            if not (
                                isinstance(item, dict)
                                and isinstance(item.get("name"), str) and item.get("name").strip()
                                and isinstance(item.get("base"), str) and QColor(item["base"]).isValid()
                                and isinstance(item.get("text"), str) and QColor(item["text"]).isValid()
                            ):
                                continue
                            clean_item = {"name": item["name"], "base": item["base"], "text": item["text"]}
                            for mode in ("dark", "light"):
                                variant = item.get(mode)
                                if (
                                    isinstance(variant, dict)
                                    and isinstance(variant.get("base"), str) and QColor(variant["base"]).isValid()
                                    and isinstance(variant.get("text"), str) and QColor(variant["text"]).isValid()
                                ):
                                    clean_item[mode] = {"base": variant["base"], "text": item["text"]}
                            valid_presets.append(clean_item)
                        default_config["gui_color_presets"] = valid_presets
                    recent_files = saved.get("recent_files")
                    if isinstance(recent_files, list):
                        default_config["recent_files"] = [
                            {"path": item["path"], "opened_at": float(item["opened_at"])}
                            for item in recent_files
                            if isinstance(item, dict)
                            and isinstance(item.get("path"), str)
                            and isinstance(item.get("opened_at"), (int, float))
                        ][:50]
                    sidebar_width = saved.get("sidebar_width")
                    if isinstance(sidebar_width, int) and 230 <= sidebar_width <= 520:
                        default_config["sidebar_width"] = sidebar_width
                    splitter_sizes = saved.get("file_panel_splitter_sizes")
                    if (
                        isinstance(splitter_sizes, list)
                        and len(splitter_sizes) == 2
                        and all(isinstance(size, int) and 80 <= size <= 2000 for size in splitter_sizes)
                    ):
                        default_config["file_panel_splitter_sizes"] = splitter_sizes
            except Exception:
                pass
        return default_config

    @staticmethod
    def save(config):
        safe_config = dict(config)
        for module_name in ("payroll", "compare", "summary", "template"):
            block = config.get(module_name, {})
            if isinstance(block, dict):
                update_api_config(
                    module_name,
                    block.get("api_url", ""),
                    block.get("api_key", ""),
                )
            safe_config[module_name] = {"api_url": "", "api_key": ""}
        with open(UnifiedConfigManager.CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(safe_config, f, ensure_ascii=False, indent=2)


def attach_config_adapter(module, module_key, include_keywords=False):
    module.ConfigManager.CONFIG_FILE = UnifiedConfigManager.CONFIG_FILE

    def load():
        unified = UnifiedConfigManager.load()
        block = unified.get(module_key, {})
        api_url = block.get("api_url", "")
        api_key = block.get("api_key", "")
        cfg = {
            "api_base": api_url if api_url else module.DEFAULT_API_BASE,
            "api_key": api_key if api_key else module.DEFAULT_API_KEY,
            "output_dir": unified.get("output_dir", BASE_DIR)
        }
        if include_keywords:
            cfg["garbage_keywords"] = unified.get("summary_garbage_keywords", module.DEFAULT_GARBAGE_KEYWORDS.copy())
        return cfg

    def save(cfg):
        unified = UnifiedConfigManager.load()
        block = unified.get(module_key, {})
        if "api_base" in cfg:
            block["api_url"] = cfg.get("api_base", "")
        if "api_key" in cfg:
            block["api_key"] = cfg.get("api_key", "")
        unified[module_key] = block
        if "output_dir" in cfg and cfg.get("output_dir"):
            unified["output_dir"] = cfg.get("output_dir")
        if include_keywords and "garbage_keywords" in cfg:
            unified["summary_garbage_keywords"] = cfg.get("garbage_keywords", [])
        UnifiedConfigManager.save(unified)

    module.ConfigManager.load = staticmethod(load)
    module.ConfigManager.save = staticmethod(save)


attach_config_adapter(payroll_module, "payroll")
attach_config_adapter(compare_module, "compare")
attach_config_adapter(summary_module, "summary", include_keywords=True)
attach_config_adapter(template_module, "template")

# 模板是用户数据，打包后必须放在 .app 外部的可写目录。
template_module.TemplateManager.TEMPLATES_DIR = os.path.join(APP_DATA_DIR, "templates")


class CheckableFileSystemModel(QFileSystemModel):
    """只给当前功能支持的文件显示勾选框。"""

    checkStateChanged = pyqtSignal(str, bool)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.allowed_extensions = (".xlsx", ".xls", ".csv", ".zip")
        self.checked_paths = set()

    def _is_checkable(self, index):
        if not index.isValid() or index.column() != 0 or self.isDir(index):
            return False
        return self.filePath(index).lower().endswith(self.allowed_extensions)

    def flags(self, index):
        flags = super().flags(index)
        if self._is_checkable(index):
            flags |= Qt.ItemFlag.ItemIsUserCheckable
        return flags

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if role == Qt.ItemDataRole.CheckStateRole and self._is_checkable(index):
            path = os.path.abspath(self.filePath(index))
            return Qt.CheckState.Checked if path in self.checked_paths else Qt.CheckState.Unchecked
        return super().data(index, role)

    def setData(self, index, value, role=Qt.ItemDataRole.EditRole):
        if role == Qt.ItemDataRole.CheckStateRole and self._is_checkable(index):
            path = os.path.abspath(self.filePath(index))
            checked = value == Qt.CheckState.Checked or value == Qt.CheckState.Checked.value
            if checked == (path in self.checked_paths):
                return True
            if checked:
                self.checked_paths.add(path)
            else:
                self.checked_paths.discard(path)
            self.dataChanged.emit(index, index, [Qt.ItemDataRole.CheckStateRole])
            self.checkStateChanged.emit(path, checked)
            return True
        return super().setData(index, value, role)

    def set_allowed_extensions(self, extensions):
        self.allowed_extensions = tuple(ext.lower() for ext in extensions)
        self.clear_checks()

    def set_checked(self, index, checked=True):
        if not self._is_checkable(index):
            return False
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        return self.setData(index, state, Qt.ItemDataRole.CheckStateRole)

    def clear_checks(self):
        old_paths = list(self.checked_paths)
        self.checked_paths.clear()
        for path in old_paths:
            index = self.index(path)
            if index.isValid():
                self.dataChanged.emit(index, index, [Qt.ItemDataRole.CheckStateRole])


class BranchIndicatorStyle(QProxyStyle):
    """使用当前主题文字色绘制文件树的展开/收起箭头。"""

    def __init__(self, color):
        super().__init__()
        self._color = QColor(color)

    def set_color(self, color):
        updated = QColor(color)
        if updated.isValid():
            self._color = updated

    def drawPrimitive(self, element, option, painter, widget=None):
        if (
            element == QStyle.PrimitiveElement.PE_IndicatorBranch
            and option.state & QStyle.StateFlag.State_Children
        ):
            rect = option.rect
            center = rect.center()
            radius = max(3.0, min(rect.width(), rect.height()) * 0.24)
            if option.state & QStyle.StateFlag.State_Open:
                points = QPolygonF([
                    QPointF(center.x() - radius, center.y() - radius * 0.65),
                    QPointF(center.x() + radius, center.y() - radius * 0.65),
                    QPointF(center.x(), center.y() + radius),
                ])
            else:
                points = QPolygonF([
                    QPointF(center.x() - radius * 0.65, center.y() - radius),
                    QPointF(center.x() + radius, center.y()),
                    QPointF(center.x() - radius * 0.65, center.y() + radius),
                ])
            painter.save()
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(self._color)
            painter.drawPolygon(points)
            painter.restore()
            return
        super().drawPrimitive(element, option, painter, widget)


class FileTreePanel(QWidget):
    """常驻在主界面左侧的文件资源管理器。"""

    filesSelected = pyqtSignal(list)
    filesUnselected = pyqtSignal(list)
    folderSearchFinished = pyqtSignal(str, str, list)
    rootDirectoryChanged = pyqtSignal(str)
    filePreviewRequested = pyqtSignal(str)

    def __init__(self, start_dir=None, parent=None, splitter_sizes=None):
        super().__init__(parent)
        self.allowed_extensions = (".xlsx", ".xls", ".csv", ".zip")
        self.search_paths = []
        self.recent_files = []
        self.splitter_sizes = list(splitter_sizes or [420, 180])
        self._checkbox_click_path = ""
        self._pending_preview_path = ""
        self.folderSearchFinished.connect(self._show_folder_search_results)
        self._setup_ui(start_dir)

    def _setup_ui(self, start_dir):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)

        toolbar = QHBoxLayout()
        self.choose_btn = QPushButton("打开文件夹…")
        self.choose_btn.setToolTip("选择文件树的根目录")
        self.choose_btn.clicked.connect(self.choose_root_directory)
        toolbar.addWidget(self.choose_btn, 1)
        layout.addLayout(toolbar)

        search_layout = QHBoxLayout()
        self.folder_search_input = QLineEdit()
        self.folder_search_input.setPlaceholderText("搜索当前目录下的文件夹…")
        search_layout.addWidget(self.folder_search_input, 1)
        self.folder_search_btn = QPushButton("搜索")
        self.folder_search_btn.setFixedWidth(54)
        search_layout.addWidget(self.folder_search_btn)
        layout.addLayout(search_layout)

        self.search_timer = QTimer(self)
        self.search_timer.setSingleShot(True)
        self.search_timer.setInterval(400)
        self.search_timer.timeout.connect(self._start_folder_search)
        self.folder_search_input.textChanged.connect(self._schedule_folder_search)
        self.folder_search_input.returnPressed.connect(self._start_folder_search)
        self.folder_search_btn.clicked.connect(self._start_folder_search)

        self.path_label = QLabel()
        self.path_label.setWordWrap(True)
        self.path_label.setToolTip("当前根目录")
        layout.addWidget(self.path_label)

        self.output_to_root_checkbox = QCheckBox("输出到当前根目录")
        self.output_to_root_checkbox.setChecked(True)
        self.output_to_root_checkbox.setFont(QFont("Microsoft YaHei", 11, QFont.Weight.DemiBold))
        self.output_to_root_checkbox.setToolTip("关闭后可在各功能页单独选择输出目录")
        layout.addWidget(self.output_to_root_checkbox)

        self.folder_search_results = QListWidget()
        self.folder_search_results.setMaximumHeight(145)
        self.folder_search_results.setVisible(False)
        self.folder_search_results.itemClicked.connect(self._locate_search_result)
        layout.addWidget(self.folder_search_results)

        self.model = CheckableFileSystemModel(self)
        self.model.set_allowed_extensions(self.allowed_extensions)
        self.model.setFilter(
            QDir.Filter.AllDirs | QDir.Filter.Files | QDir.Filter.NoDotAndDotDot
        )
        self._apply_name_filters()
        self.model.checkStateChanged.connect(self._on_check_state_changed)

        self.tree = QTreeView()
        self.branch_indicator_style = BranchIndicatorStyle("#ecf0f1")
        self.tree.setStyle(self.branch_indicator_style)
        self.tree.setModel(self.model)
        self.tree.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tree.setAlternatingRowColors(True)
        self.tree.setSortingEnabled(True)
        self.tree.sortByColumn(0, Qt.SortOrder.AscendingOrder)
        self.tree.setHeaderHidden(True)
        for column in (1, 2, 3):
            self.tree.hideColumn(column)
        self.tree.doubleClicked.connect(self._on_double_clicked)
        self.tree.clicked.connect(self._on_tree_clicked)
        self.tree.selectionModel().selectionChanged.connect(self._update_status)
        self.preview_click_timer = QTimer(self)
        self.preview_click_timer.setSingleShot(True)
        app = QApplication.instance()
        self.preview_click_timer.setInterval((app.doubleClickInterval() if app else 400) + 40)
        self.preview_click_timer.timeout.connect(self._emit_pending_preview)

        self.recent_title = QLabel("最近打开")
        self.recent_title.setFont(QFont("Microsoft YaHei", 11, QFont.Weight.Bold))

        self.recent_list = QListWidget()
        self.recent_list.setMinimumHeight(80)
        self.recent_list.setAlternatingRowColors(True)
        self.recent_list.setIconSize(QSize(18, 18))
        self.recent_list.itemClicked.connect(self._open_recent_item)

        self.recent_section = QWidget()
        recent_layout = QVBoxLayout(self.recent_section)
        recent_layout.setContentsMargins(0, 0, 0, 0)
        recent_layout.setSpacing(6)
        recent_layout.addWidget(self.recent_title)
        recent_layout.addWidget(self.recent_list, 1)

        self.tree.setMinimumHeight(100)
        self.recent_section.setMinimumHeight(105)
        self.content_splitter = QSplitter(Qt.Orientation.Vertical)
        self.content_splitter.setObjectName("filePanelSplitter")
        self.content_splitter.setHandleWidth(6)
        self.content_splitter.setChildrenCollapsible(False)
        self.content_splitter.addWidget(self.tree)
        self.content_splitter.addWidget(self.recent_section)
        self.content_splitter.setStretchFactor(0, 3)
        self.content_splitter.setStretchFactor(1, 2)
        self.content_splitter.setSizes(self.splitter_sizes)
        layout.addWidget(self.content_splitter, 1)
        self._render_recent_files()

        self.status_label = QLabel()
        self.status_label.setWordWrap(True)
        self.status_label.setFixedHeight(42)
        self.status_label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        layout.addWidget(self.status_label)

        self.add_btn = QPushButton("添加选中文件到当前功能")
        self.add_btn.clicked.connect(self.add_selected_files)
        layout.addWidget(self.add_btn)

        initial = start_dir if start_dir and os.path.isdir(start_dir) else os.path.expanduser("~")
        self.set_root_directory(initial)
        self._update_status()

    def _apply_name_filters(self):
        self.model.setNameFilters([f"*{ext}" for ext in self.allowed_extensions])
        self.model.setNameFilterDisables(False)

    def set_allowed_extensions(self, extensions):
        self.allowed_extensions = tuple(ext.lower() for ext in extensions)
        self.model.set_allowed_extensions(self.allowed_extensions)
        self._apply_name_filters()
        self.tree.clearSelection()
        self._update_status()

    def set_action_text(self, text):
        self.add_btn.setText(text)

    def set_root_directory(self, path):
        path = os.path.abspath(os.path.expanduser(path))
        if hasattr(self, "preview_click_timer"):
            self.preview_click_timer.stop()
        self.model.clear_checks()
        root_index = self.model.setRootPath(path)
        self.tree.setRootIndex(root_index)
        self.path_label.setText(path)
        self.tree.scrollTo(root_index)
        self.rootDirectoryChanged.emit(path)
        self.folder_search_input.clear()
        self.folder_search_results.clear()
        self.folder_search_results.setVisible(False)

    def choose_root_directory(self):
        dialog = QFileDialog(self, "选择要查看的文件夹", self.path_label.text())
        dialog.setFileMode(QFileDialog.FileMode.Directory)
        dialog.setOption(QFileDialog.Option.ShowDirsOnly, True)
        dialog.setOption(QFileDialog.Option.DontUseNativeDialog, True)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            selected = dialog.selectedFiles()
            if selected:
                self.set_root_directory(selected[0])

    def _schedule_folder_search(self, text):
        if text.strip():
            self.search_timer.start()
        else:
            self.search_timer.stop()
            self.folder_search_results.clear()
            self.folder_search_results.setVisible(False)

    def _start_folder_search(self):
        query = self.folder_search_input.text().strip()
        root = self.path_label.text()
        if not query or not os.path.isdir(root):
            return
        self.folder_search_results.clear()
        self.folder_search_results.addItem("正在搜索文件夹…")
        self.folder_search_results.setVisible(True)
        threading.Thread(
            target=self._search_folders,
            args=(root, query),
            daemon=True,
        ).start()

    def _search_folders(self, root, query):
        matches = []
        needle = query.casefold()
        try:
            for current, dirs, _files in os.walk(root, followlinks=False):
                dirs[:] = [
                    name for name in dirs
                    if not os.path.islink(os.path.join(current, name))
                ]
                for name in dirs:
                    if needle in name.casefold():
                        matches.append(os.path.join(current, name))
                        if len(matches) >= 200:
                            self.folderSearchFinished.emit(root, query, matches)
                            return
        except OSError:
            pass
        self.folderSearchFinished.emit(root, query, matches)

    def _show_folder_search_results(self, root, query, paths):
        if root != self.path_label.text() or query != self.folder_search_input.text().strip():
            return
        self.search_paths = paths
        self.folder_search_results.clear()
        if not paths:
            self.folder_search_results.addItem("未找到匹配的文件夹")
        else:
            for path in paths:
                self.folder_search_results.addItem(os.path.relpath(path, root))
        self.folder_search_results.setVisible(True)

    def _locate_search_result(self, item):
        row = self.folder_search_results.row(item)
        if row < 0 or row >= len(self.search_paths):
            return
        index = self.model.index(self.search_paths[row])
        if not index.isValid():
            return
        parents = []
        parent = index.parent()
        root_index = self.tree.rootIndex()
        while parent.isValid() and parent != root_index:
            parents.append(parent)
            parent = parent.parent()
        for parent in reversed(parents):
            self.tree.expand(parent)
        self.tree.setCurrentIndex(index)
        self.tree.scrollTo(index, QAbstractItemView.ScrollHint.PositionAtCenter)

    def _selected_files(self):
        return sorted(
            path for path in self.model.checked_paths
            if os.path.isfile(path) and path.lower().endswith(self.allowed_extensions)
        )

    def _update_status(self, *_args):
        count = len(self._selected_files())
        if count:
            self.status_label.setText(f"已勾选 {count} 个文件，已同步到当前功能")
        else:
            formats = "  ".join(self.allowed_extensions)
            self.status_label.setText(f"单击预览，双击选定；可选格式：{formats}")

    def _on_check_state_changed(self, path, checked):
        self._checkbox_click_path = os.path.abspath(path)
        QTimer.singleShot(0, lambda: setattr(self, "_checkbox_click_path", ""))
        if checked:
            self.filesSelected.emit([path])
        else:
            self.filesUnselected.emit([path])
        self._update_status()

    def _on_double_clicked(self, index):
        self.preview_click_timer.stop()
        self._pending_preview_path = ""
        path = self.model.filePath(index)
        if os.path.isfile(path) and path.lower().endswith(self.allowed_extensions):
            self.model.set_checked(index, True)
            self.status_label.setText(f"已选定并添加：{os.path.basename(path)}")

    def _on_tree_clicked(self, index):
        path = self.model.filePath(index)
        if os.path.isfile(path) and path.lower().endswith((".xlsx", ".xls", ".csv")):
            if os.path.abspath(path) == self._checkbox_click_path:
                return
            self._pending_preview_path = path
            self.preview_click_timer.start()

    def _emit_pending_preview(self):
        path = self._pending_preview_path
        self._pending_preview_path = ""
        if path and os.path.isfile(path):
            self.filePreviewRequested.emit(path)

    def set_recent_files(self, recent_files):
        self.recent_files = list(recent_files or [])
        self._render_recent_files()

    def _render_recent_files(self):
        if not hasattr(self, "recent_list"):
            return
        self.recent_list.clear()
        now = datetime.now()
        groups = [("今天", []), ("昨天", []), ("七天内", []), ("三十天内", [])]
        valid_recent = []
        for item in sorted(self.recent_files, key=lambda entry: entry.get("opened_at", 0), reverse=True):
            path = item.get("path", "")
            if not os.path.isfile(path):
                continue
            try:
                opened = datetime.fromtimestamp(float(item.get("opened_at", 0)))
            except (TypeError, ValueError, OSError):
                continue
            days = (now.date() - opened.date()).days
            if days < 0:
                days = 0
            if days == 0:
                groups[0][1].append(item)
            elif days == 1:
                groups[1][1].append(item)
            elif days <= 7:
                groups[2][1].append(item)
            elif days <= 30:
                groups[3][1].append(item)
            else:
                continue
            valid_recent.append(item)
        self.recent_files = valid_recent[:50]

        if not valid_recent:
            empty = QListWidgetItem("暂无最近打开的文件")
            empty.setFlags(Qt.ItemFlag.NoItemFlags)
            self.recent_list.addItem(empty)
            return
        for title, entries in groups:
            if not entries:
                continue
            header = QListWidgetItem(title)
            header.setFlags(Qt.ItemFlag.NoItemFlags)
            header.setFont(QFont("Microsoft YaHei", 10, QFont.Weight.Bold))
            self.recent_list.addItem(header)
            for entry in entries:
                path = entry["path"]
                file_item = QListWidgetItem(os.path.basename(path))
                file_item.setIcon(self._recent_file_icon(path))
                file_item.setData(Qt.ItemDataRole.UserRole, path)
                file_item.setToolTip(path)
                self.recent_list.addItem(file_item)

    @staticmethod
    def _recent_file_icon(path):
        extension = os.path.splitext(path)[1].lower()
        color, label = {
            ".xlsx": ("#217346", "X"),
            ".xls": ("#217346", "X"),
            ".csv": ("#008C95", "C"),
            ".zip": ("#6F42C1", "Z"),
        }.get(extension, ("#607D8B", "F"))
        pixmap = QPixmap(22, 22)
        pixmap.fill(Qt.GlobalColor.transparent)
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(color))
        painter.drawRoundedRect(1, 1, 20, 20, 4, 4)
        painter.setPen(QColor("#FFFFFF"))
        painter.setFont(QFont("Arial", 10, QFont.Weight.Bold))
        painter.drawText(pixmap.rect(), Qt.AlignmentFlag.AlignCenter, label)
        painter.end()
        return QIcon(pixmap)

    def _open_recent_item(self, item):
        path = item.data(Qt.ItemDataRole.UserRole)
        if not path:
            return
        if os.path.isfile(path):
            self.filePreviewRequested.emit(path)
        else:
            self.recent_files = [entry for entry in self.recent_files if entry.get("path") != path]
            self._render_recent_files()
            self.status_label.setText("该最近文件已不存在，已从列表中移除。")

    def add_selected_files(self):
        paths = self._selected_files()
        if not paths:
            self.status_label.setText("请先勾选需要输入的文件。")
            return
        self.filesSelected.emit(paths)
        self.status_label.setText(f"已向当前功能添加 {len(paths)} 个文件")

    def apply_theme(self, dark_mode, palette=None):
        if palette:
            bg = palette["sidebar_bg"]
            alt = palette["hover_bg"]
            text = palette["text_color"]
            border = palette["button_border"]
            button = palette["button_bg"]
            scroll_handle = palette["accent"]
            scroll_handle_hover = palette["accent_hover"]
            scroll_handle_pressed = palette["accent_pressed"]
        elif dark_mode:
            bg, alt, text, border, button = "#1A324C", "#223f5b", "#ecf0f1", "#3498db", "#2D4F6E"
            scroll_handle, scroll_handle_hover, scroll_handle_pressed = "#3498db", "#2980b9", "#2472a4"
        else:
            bg, alt, text, border, button = "#f4f4f4", "#e9eef2", "#333333", "#3498db", "#ffffff"
            scroll_handle, scroll_handle_hover, scroll_handle_pressed = "#3498db", "#2980b9", "#2472a4"
        self.branch_indicator_style.set_color(text)
        self.tree.viewport().update()
        self.setStyleSheet(f"""
            QWidget {{ background-color: {bg}; color: {text}; }}
            QTreeView {{
                background-color: {bg}; alternate-background-color: {alt};
                color: {text}; border: 1px solid {border}; border-radius: 4px;
            }}
            QTreeView::item:selected {{ background-color: {border}; color: {text}; }}
            QLineEdit, QListWidget {{
                background-color: {bg}; alternate-background-color: {alt};
                color: {text}; border: 1px solid {border};
                border-radius: 4px; padding: 4px;
            }}
            QListWidget::item:selected {{ background-color: {border}; color: {text}; }}
            QScrollBar::handle:vertical {{ background-color: {scroll_handle}; }}
            QScrollBar::handle:vertical:hover {{ background-color: {scroll_handle_hover}; }}
            QScrollBar::handle:vertical:pressed {{ background-color: {scroll_handle_pressed}; }}
            QPushButton {{
                background-color: {button}; color: {text}; border: 1px solid {border};
                border-radius: 4px; padding: 6px;
            }}
            QPushButton:hover {{ background-color: {alt}; }}
        """)


class FilePreviewWidget(QWidget):
    """在主处理区内预览 Excel/CSV，读取工作在后台线程中完成。"""

    backRequested = pyqtSignal()
    previewReady = pyqtSignal(str, object, str)

    MAX_ROWS = 500
    MAX_COLUMNS = 100

    def __init__(self, parent=None):
        super().__init__(parent)
        self.current_path = ""
        self.sheet_data = {}
        self.previewReady.connect(self._on_preview_ready)
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        top = QHBoxLayout()
        self.back_btn = QPushButton("← 返回")
        self.back_btn.setFixedWidth(86)
        self.back_btn.clicked.connect(self.backRequested)
        top.addWidget(self.back_btn)

        self.title_label = QLabel("文件预览")
        self.title_label.setFont(QFont("Microsoft YaHei", 13, QFont.Weight.Bold))
        self.title_label.setWordWrap(True)
        top.addWidget(self.title_label, 1)

        self.sheet_label = QLabel("工作表：")
        top.addWidget(self.sheet_label)
        self.sheet_combo = QComboBox()
        self.sheet_combo.setMinimumWidth(150)
        self.sheet_combo.currentTextChanged.connect(self._show_sheet)
        top.addWidget(self.sheet_combo)
        layout.addLayout(top)

        self.path_label = QLabel()
        self.path_label.setWordWrap(True)
        self.path_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        layout.addWidget(self.path_label)

        self.status_label = QLabel("请从左侧单击 Excel 或 CSV 文件。")
        layout.addWidget(self.status_label)

        self.table = QTableWidget()
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.table.setAlternatingRowColors(True)
        self.table.setWordWrap(False)
        self.table.horizontalHeader().setDefaultSectionSize(130)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.table.verticalHeader().setDefaultSectionSize(26)
        layout.addWidget(self.table, 1)

    def load_file(self, path):
        path = os.path.abspath(path)
        if not path.lower().endswith((".xlsx", ".xls", ".csv")):
            return
        self.current_path = path
        self.sheet_data = {}
        self.title_label.setText(f"文件预览 · {os.path.basename(path)}")
        self.path_label.setText(path)
        self.status_label.setText("正在读取文件…")
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.blockSignals(False)
        self.sheet_combo.setEnabled(False)
        self.table.clear()
        self.table.setRowCount(0)
        self.table.setColumnCount(0)
        threading.Thread(target=self._read_file, args=(path,), daemon=True).start()

    @staticmethod
    def _display_value(value):
        if pd.isna(value):
            return ""
        return str(value)

    def _frame_payload(self, frame):
        frame = frame.iloc[:self.MAX_ROWS, :self.MAX_COLUMNS]
        columns = [self._display_value(value) for value in frame.columns]
        rows = [
            [self._display_value(value) for value in row]
            for row in frame.itertuples(index=False, name=None)
        ]
        return columns, rows

    def _read_file(self, path):
        try:
            payload = {}
            if path.lower().endswith(".csv"):
                last_error = None
                for encoding in ("utf-8-sig", "utf-8", "gb18030"):
                    try:
                        frame = pd.read_csv(path, encoding=encoding, nrows=self.MAX_ROWS)
                        break
                    except UnicodeDecodeError as error:
                        last_error = error
                else:
                    raise last_error or ValueError("无法识别 CSV 编码")
                payload["CSV"] = self._frame_payload(frame)
            else:
                book = pd.ExcelFile(path)
                for sheet_name in book.sheet_names:
                    frame = book.parse(sheet_name, nrows=self.MAX_ROWS)
                    payload[str(sheet_name)] = self._frame_payload(frame)
            if not payload:
                raise ValueError("文件中没有可预览的数据")
            self.previewReady.emit(path, payload, "")
        except Exception as error:
            self.previewReady.emit(path, {}, str(error))

    def _on_preview_ready(self, path, payload, error):
        if path != self.current_path:
            return
        if error:
            self.status_label.setText(f"预览失败：{error}")
            return
        self.sheet_data = payload
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.addItems(list(payload.keys()))
        self.sheet_combo.blockSignals(False)
        self.sheet_combo.setEnabled(len(payload) > 1)
        self.sheet_label.setVisible(len(payload) > 1)
        self.sheet_combo.setVisible(len(payload) > 1)
        self._show_sheet(self.sheet_combo.currentText())

    def _show_sheet(self, sheet_name):
        if sheet_name not in self.sheet_data:
            return
        columns, rows = self.sheet_data[sheet_name]
        self.table.setUpdatesEnabled(False)
        self.table.clear()
        self.table.setColumnCount(len(columns))
        self.table.setRowCount(len(rows))
        self.table.setHorizontalHeaderLabels(columns)
        for row_index, row in enumerate(rows):
            for column_index, value in enumerate(row):
                self.table.setItem(row_index, column_index, QTableWidgetItem(value))
        self.table.setUpdatesEnabled(True)
        self.status_label.setText(
            f"当前显示 {len(rows)} 行、{len(columns)} 列（单个工作表最多预览 {self.MAX_ROWS} 行、{self.MAX_COLUMNS} 列）"
        )

    def apply_theme(self, dark_mode, palette=None):
        if palette:
            bg = palette["main_bg"]
            alt = palette["hover_bg"]
            text = palette["text_color"]
            border = palette["button_border"]
            button = palette["button_bg"]
        elif dark_mode:
            bg, alt, text, border, button = "#2c3e50", "#34495e", "#ecf0f1", "#3498db", "#2D4F6E"
        else:
            bg, alt, text, border, button = "#f5f5f5", "#edf2f5", "#333333", "#3498db", "#ffffff"
        self.setStyleSheet(f"""
            QWidget {{ background-color: {bg}; color: {text}; }}
            QTableWidget {{
                background-color: {bg}; alternate-background-color: {alt}; color: {text};
                gridline-color: {border}; border: 1px solid {border};
            }}
            QTableWidget::item:selected {{ background-color: {border}; color: {text}; }}
            QHeaderView::section {{ background-color: {alt}; color: {text}; padding: 5px; border: 1px solid {border}; }}
            QComboBox, QPushButton {{
                background-color: {button}; color: {text}; border: 1px solid {border};
                border-radius: 5px; padding: 6px;
            }}
            QPushButton:hover {{ background-color: {alt}; }}
        """)


class UnifiedConfigDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("配置")
        self.setMinimumWidth(600)
        self.setMinimumHeight(700)
        self.config = UnifiedConfigManager.load()
        self.parent = parent
        self.setup_ui()

    def setup_ui(self):
        # 根据父窗口的主题模式设置样式
        is_dark_mode = hasattr(self.parent, 'is_dark_mode') and self.parent.is_dark_mode
        
        if is_dark_mode:
            # 深色模式样式
            self.setStyleSheet("""
                QDialog {
                    background-color: #2c3e50;
                }
                QLabel {
                    color: #ecf0f1;
                }
                QLineEdit {
                    background-color: #34495e;
                    color: #ecf0f1;
                    border: 1px solid #3498db;
                    border-radius: 6px;
                    padding: 6px 8px;
                }
                QLineEdit:focus {
                    border-color: #3498db;
                }
                QListWidget {
                    border: 1px solid #3498db;
                    border-radius: 8px;
                    background-color: #34495e;
                    font-size: 11px;
                    color: #ecf0f1;
                    padding: 4px;
                    outline: 0;
                }
                QListWidget::item {
                    padding: 6px 8px;
                    border-radius: 4px;
                    margin: 2px;
                }
                QListWidget::item:focus {
                    outline: none;
                    border: none;
                }
                QListWidget::item:selected {
                    background-color: #3498db;
                    color: white;
                    border: none;
                    outline: none;
                }
                QListWidget::item:selected:active {
                    background-color: #3498db;
                    border: none;
                }
                QListWidget::item:selected:!active {
                    background-color: #3498db;
                    border: none;
                }
                QListWidget::item:hover:!selected {
                    background-color: #34495e;
                }
                /* QDialogButtonBox styling */
                QPushButton#btn_ok {
                    background-color: transparent;
                    border: 1px solid #3498db;
                    border-radius: 4px;
                    color: #ecf0f1;
                    padding: 6px 16px;
                    min-width: 60px;
                }
                QPushButton#btn_ok:hover {
                    background-color: #34495e;
                }
                QPushButton#btn_cancel {
                    background-color: transparent;
                    border: 1px solid #7f8c8d;
                    border-radius: 4px;
                    color: #ecf0f1;
                    padding: 6px 16px;
                    min-width: 60px;
                }
                QPushButton#btn_cancel:hover {
                    background-color: #34495e;
                }
                QDialog QPushButton {
                    padding: 8px 16px;
                    min-width: 60px;
                }
            """)
        else:
            # 浅色模式样式
            self.setStyleSheet("""
                QDialog {
                    background-color: #f5f5f5;
                }
                QLabel {
                    color: #333333;
                }
                QLineEdit {
                    background-color: #ffffff;
                    color: #333333;
                    border: 1px solid #3498db;
                    border-radius: 6px;
                    padding: 6px 8px;
                }
                QLineEdit:focus {
                    border-color: #3498db;
                }
                QListWidget {
                    border: 1px solid #3498db;
                    border-radius: 8px;
                    background-color: #ffffff;
                    font-size: 11px;
                    color: #333333;
                    padding: 4px;
                    outline: 0;
                }
                QListWidget::item {
                    padding: 6px 8px;
                    border-radius: 4px;
                    margin: 2px;
                }
                QListWidget::item:focus {
                    outline: none;
                    border: none;
                }
                QListWidget::item:selected {
                    background-color: #3498db;
                    color: white;
                    border: none;
                    outline: none;
                }
                QListWidget::item:selected:active {
                    background-color: #3498db;
                    border: none;
                }
                QListWidget::item:selected:!active {
                    background-color: #3498db;
                    border: none;
                }
                QListWidget::item:hover:!selected {
                    background-color: #e8e8e8;
                }
                /* QDialogButtonBox styling */
                QPushButton#btn_ok {
                    background-color: #3498db;
                    color: white;
                    border: 1px solid #3498db;
                    border-radius: 4px;
                    padding: 6px 16px;
                    min-width: 60px;
                }
                QPushButton#btn_ok:hover {
                    background-color: #2980b9;
                }
                QPushButton#btn_cancel {
                    background-color: #ffffff;
                    color: #333333;
                    border: 1px solid #7f8c8d;
                    border-radius: 4px;
                    padding: 6px 16px;
                    min-width: 60px;
                }
                QPushButton#btn_cancel:hover {
                    background-color: #e8e8e8;
                }
                QDialog QPushButton {
                    padding: 8px 16px;
                    min-width: 60px;
                }
            """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        if not is_dark_mode:
            scroll.setStyleSheet("""
                QScrollArea {
                    background-color: #f5f5f5;
                }
                QScrollArea > QWidget > QWidget {
                    background-color: #f5f5f5;
                }
            """)
        else:
            scroll.setStyleSheet("""
                QScrollArea {
                    background-color: #2c3e50;
                }
                QScrollArea > QWidget > QWidget {
                    background-color: #2c3e50;
                }
            """)
        layout.addWidget(scroll, 1)

        content = QWidget()
        if not is_dark_mode:
            content.setStyleSheet("background-color: #f5f5f5;")
        else:
            content.setStyleSheet("background-color: #2c3e50;")
        content_layout = QVBoxLayout(content)
        content_layout.setSpacing(15)
        content_layout.setContentsMargins(8, 8, 8, 8)

        self.payroll_base_input, self.payroll_key_input = self._add_module_section(content_layout, "代发填写", self.config.get("payroll", {}))
        self.compare_base_input, self.compare_key_input = self._add_module_section(content_layout, "对比", self.config.get("compare", {}))
        self.template_base_input, self.template_key_input = self._add_module_section(content_layout, "模板填写", self.config.get("template", {}))

        title = QLabel("汇总")
        title.setFont(QFont("Microsoft YaHei", 11, QFont.Weight.Bold))
        content_layout.addWidget(title)

        base_label = QLabel("API 地址:")
        base_label.setFont(QFont("Microsoft YaHei", 10))
        content_layout.addWidget(base_label)
        self.summary_base_input = QLineEdit()
        self.summary_base_input.setPlaceholderText("留空使用默认值")
        summary_api = self.config.get("summary", {}).get("api_url", "")
        if summary_api:
            self.summary_base_input.setText(summary_api)
        content_layout.addWidget(self.summary_base_input)

        key_label = QLabel("API Key:")
        key_label.setFont(QFont("Microsoft YaHei", 10))
        content_layout.addWidget(key_label)
        self.summary_key_input = QLineEdit()
        self.summary_key_input.setPlaceholderText("留空使用默认值")
        content_layout.addWidget(self.summary_key_input)

        rules_label = QLabel("筛选规则关键词（包含以下关键词的行将被筛除）:")
        rules_label.setFont(QFont("Microsoft YaHei", 10))
        content_layout.addWidget(rules_label)

        self.rules_list = QListWidget()
        self.rules_list.setMinimumHeight(200)
        self.rules_list.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        keywords = self.config.get("summary_garbage_keywords", summary_module.DEFAULT_GARBAGE_KEYWORDS.copy())
        for kw in keywords:
            self.rules_list.addItem(kw)
        content_layout.addWidget(self.rules_list)

        rules_button_layout = QHBoxLayout()
        self.add_rule_btn = QPushButton("添加关键词")
        if not is_dark_mode:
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
        else:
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
        if not is_dark_mode:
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
        else:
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
        if not is_dark_mode:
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
        else:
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
        content_layout.addLayout(rules_button_layout)

        content_layout.addStretch()
        scroll.setWidget(content)

        button_box = QDialogButtonBox()
        btn_ok = button_box.addButton("确认", QDialogButtonBox.ButtonRole.AcceptRole)
        btn_cancel = button_box.addButton("取消", QDialogButtonBox.ButtonRole.RejectRole)
        btn_ok.setObjectName("btn_ok")
        btn_cancel.setObjectName("btn_cancel")
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

    def _add_module_section(self, layout, title_text, config_block):
        title = QLabel(title_text)
        title.setFont(QFont("Microsoft YaHei", 11, QFont.Weight.Bold))
        layout.addWidget(title)

        base_label = QLabel("API 地址:")
        base_label.setFont(QFont("Microsoft YaHei", 10))
        layout.addWidget(base_label)
        base_input = QLineEdit()
        base_input.setPlaceholderText("留空使用默认值")
        api_url = config_block.get("api_url", "")
        if api_url:
            base_input.setText(api_url)
        layout.addWidget(base_input)

        key_label = QLabel("API Key:")
        key_label.setFont(QFont("Microsoft YaHei", 10))
        layout.addWidget(key_label)
        key_input = QLineEdit()
        key_input.setPlaceholderText("留空使用默认值")
        layout.addWidget(key_input)

        return base_input, key_input

    def on_add_rule(self):
        # 使用自定义对话框替代 QInputDialog
        dialog = QDialog(self)
        dialog.setWindowTitle("添加关键词")
        dialog.setMinimumWidth(300)
        # 应用样式表
        dialog.setStyleSheet(self.styleSheet())
        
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
        current_item = self.rules_list.currentItem()
        if current_item:
            row = self.rules_list.row(current_item)
            self.rules_list.takeItem(row)

    def on_reset_rules(self):
        self.rules_list.clear()
        for kw in summary_module.DEFAULT_GARBAGE_KEYWORDS:
            self.rules_list.addItem(kw)

    def get_values(self):
        garbage_keywords = []
        for i in range(self.rules_list.count()):
            garbage_keywords.append(self.rules_list.item(i).text())
        return {
            "payroll": {
                "api_url": self.payroll_base_input.text().strip(),
                "api_key": self.payroll_key_input.text().strip()
            },
            "compare": {
                "api_url": self.compare_base_input.text().strip(),
                "api_key": self.compare_key_input.text().strip()
            },
            "summary": {
                "api_url": self.summary_base_input.text().strip(),
                "api_key": self.summary_key_input.text().strip()
            },
            "template": {
                "api_url": self.template_base_input.text().strip(),
                "api_key": self.template_key_input.text().strip()
            },
            "summary_garbage_keywords": garbage_keywords
        }


class GuiColorDialog(QDialog):
    """选择主题颜色，并管理内置与用户命名的配色组合。"""

    presetsChanged = pyqtSignal(list)

    def __init__(self, base_color, text_color, default_base, default_text,
                 dark_mode, custom_presets=None, theme_source="default",
                 builtin_preset_name="", parent=None):
        super().__init__(parent)
        self.setWindowTitle("调整 GUI 配色")
        self.setMinimumWidth(540)
        self.base_color = QColor(base_color if QColor(base_color).isValid() else default_base)
        self.text_color = QColor(text_color if QColor(text_color).isValid() else default_text)
        self.default_base = QColor(default_base)
        self.default_text = QColor(default_text)
        self.dark_mode = dark_mode
        self.custom_presets = [dict(item) for item in (custom_presets or [])]
        self.theme_source = theme_source if theme_source in ("default", "builtin", "custom") else "custom"
        self.builtin_preset_name = builtin_preset_name if self.theme_source == "builtin" else ""
        if parent is not None and hasattr(parent, "get_dialog_style"):
            self.setStyleSheet(parent.get_dialog_style())
        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(12)

        note = QLabel(
            "默认与内置预设会自动匹配深浅文字；手动配色和个人组合会保留所选字体颜色。"
        )
        note.setWordWrap(True)
        layout.addWidget(note)

        preset_row = QHBoxLayout()
        preset_row.addWidget(QLabel("配色组合"))
        self.preset_combo = QComboBox()
        self.preset_combo.setMinimumWidth(250)
        self.preset_combo.currentIndexChanged.connect(self._apply_selected_preset)
        preset_row.addWidget(self.preset_combo, 1)
        self.delete_preset_btn = QPushButton("删除当前组合")
        self.delete_preset_btn.clicked.connect(self._delete_selected_preset)
        preset_row.addWidget(self.delete_preset_btn)
        layout.addLayout(preset_row)
        self._reload_presets(self.builtin_preset_name, self.theme_source)

        base_row = QHBoxLayout()
        base_row.addWidget(QLabel("整体颜色风格基调"), 1)
        self.base_btn = QPushButton()
        self.base_btn.setMinimumWidth(170)
        self.base_btn.clicked.connect(self._choose_base_color)
        base_row.addWidget(self.base_btn)
        layout.addLayout(base_row)

        text_row = QHBoxLayout()
        text_row.addWidget(QLabel("字体颜色"), 1)
        self.text_btn = QPushButton()
        self.text_btn.setMinimumWidth(170)
        self.text_btn.clicked.connect(self._choose_text_color)
        text_row.addWidget(self.text_btn)
        layout.addLayout(text_row)

        self.sample_label = QLabel("配色预览：和金工具 GUI 示例文字 123")
        self.sample_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.sample_label.setMinimumHeight(72)
        self.sample_label.setFont(QFont("Microsoft YaHei", 12, QFont.Weight.DemiBold))
        layout.addWidget(self.sample_label)

        save_row = QHBoxLayout()
        self.preset_name_input = QLineEdit()
        self.preset_name_input.setPlaceholderText("输入个人组合名称，例如：我的办公配色")
        save_row.addWidget(self.preset_name_input, 1)
        self.save_preset_btn = QPushButton("保存当前组合")
        self.save_preset_btn.clicked.connect(self._save_current_preset)
        save_row.addWidget(self.save_preset_btn)
        layout.addLayout(save_row)

        self.preset_status = QLabel()
        self.preset_status.setWordWrap(True)
        layout.addWidget(self.preset_status)

        buttons = QDialogButtonBox()
        reset_btn = buttons.addButton("恢复当前深/浅色默认", QDialogButtonBox.ButtonRole.ResetRole)
        apply_btn = buttons.addButton("应用", QDialogButtonBox.ButtonRole.AcceptRole)
        cancel_btn = buttons.addButton("取消", QDialogButtonBox.ButtonRole.RejectRole)
        apply_btn.setObjectName("btn_ok")
        cancel_btn.setObjectName("btn_cancel")
        reset_btn.clicked.connect(self._restore_defaults)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self._update_preview()

    def _reload_presets(self, select_name="", select_kind="custom"):
        self.preset_combo.blockSignals(True)
        self.preset_combo.clear()
        self.preset_combo.addItem("选择预设组合…", None)
        mode_key = "dark" if self.dark_mode else "light"
        for preset in BUILTIN_COLOR_PRESETS:
            base, text = preset[mode_key]
            self.preset_combo.addItem(f"内置 · {preset['name']}", {
                "kind": "builtin", "name": preset["name"], "base": base, "text": text
            })
        for preset in self.custom_presets:
            variant = preset.get(mode_key, {})
            base = variant.get("base", preset["base"])
            text = variant.get("text", preset["text"])
            self.preset_combo.addItem(f"个人 · {preset['name']}", {
                "kind": "custom", "name": preset["name"], "base": base, "text": text
            })
        if select_name:
            for index in range(self.preset_combo.count()):
                data = self.preset_combo.itemData(index)
                if data and data.get("kind") == select_kind and data.get("name") == select_name:
                    self.preset_combo.setCurrentIndex(index)
                    break
        self.preset_combo.blockSignals(False)
        self._update_delete_button()

    def _apply_selected_preset(self, _index):
        data = self.preset_combo.currentData()
        self._update_delete_button()
        if not data:
            return
        self.theme_source = "builtin" if data.get("kind") == "builtin" else "custom"
        self.builtin_preset_name = data["name"] if self.theme_source == "builtin" else ""
        self.base_color = QColor(data["base"])
        self.text_color = QColor(data["text"])
        self.preset_name_input.setText(data["name"] if data.get("kind") == "custom" else "")
        self.preset_status.setText(f"已载入：{data['name']}，点击“应用”即可切换。")
        self._update_preview()

    def _update_delete_button(self):
        data = self.preset_combo.currentData()
        can_delete = bool(data and data.get("kind") == "custom")
        self.delete_preset_btn.setEnabled(can_delete)
        self.delete_preset_btn.setToolTip(
            "删除当前选中的个人组合" if can_delete else "请先选择一个“个人”配色组合；内置组合不可删除"
        )

    def _save_current_preset(self):
        name = self.preset_name_input.text().strip()
        if not name:
            self.preset_status.setText("请先输入个人组合名称。")
            return
        if any(item["name"] == name for item in BUILTIN_COLOR_PRESETS):
            self.preset_status.setText("该名称属于内置组合，请换一个名称。")
            return
        base = self.base_color.name()
        text = self.text_color.name()
        self.theme_source = "custom"
        self.builtin_preset_name = ""
        current_mode = "dark" if self.dark_mode else "light"
        other_mode = "light" if self.dark_mode else "dark"
        other_base, other_text = derive_mode_variant(base, text, not self.dark_mode)
        new_item = {
            "name": name, "base": base, "text": text,
            current_mode: {"base": base, "text": text},
            other_mode: {"base": other_base, "text": other_text},
        }
        for index, item in enumerate(self.custom_presets):
            if item["name"] == name:
                self.custom_presets[index] = new_item
                break
        else:
            self.custom_presets.append(new_item)
        self._reload_presets(name, "custom")
        self.preset_status.setText(f"已保存个人组合：{name}")
        self.presetsChanged.emit(self.selected_presets())

    def _delete_selected_preset(self, _checked=False, confirm=True):
        data = self.preset_combo.currentData()
        if not data or data.get("kind") != "custom":
            self.preset_status.setText("请先从上方选择一个个人配色组合。内置组合不会被删除。")
            return
        name = data["name"]
        if confirm:
            result = QMessageBox.warning(
                self,
                "删除个人配色",
                f"确定删除个人组合“{name}”吗？\n删除后无法恢复。",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Cancel,
            )
            if result != QMessageBox.StandardButton.Yes:
                return
        self.custom_presets = [item for item in self.custom_presets if item["name"] != name]
        self._reload_presets()
        self.preset_name_input.clear()
        self.base_color = QColor(self.default_base)
        self.text_color = QColor(self.default_text)
        self.theme_source = "default"
        self.builtin_preset_name = ""
        self._update_preview()
        self.preset_status.setText(f"已删除个人组合：{name}")
        self.presetsChanged.emit(self.selected_presets())

    def _choose_base_color(self):
        color = QColorDialog.getColor(self.base_color, self, "选择整体颜色风格基调")
        if color.isValid():
            self.base_color = color
            self.theme_source = "custom"
            self.builtin_preset_name = ""
            self.preset_combo.setCurrentIndex(0)
            self._update_preview()

    def _choose_text_color(self):
        color = QColorDialog.getColor(self.text_color, self, "选择字体颜色")
        if color.isValid():
            self.text_color = color
            self.theme_source = "custom"
            self.builtin_preset_name = ""
            self.preset_combo.setCurrentIndex(0)
            self._update_preview()

    def _restore_defaults(self):
        self.base_color = QColor(self.default_base)
        self.text_color = QColor(self.default_text)
        self.theme_source = "default"
        self.builtin_preset_name = ""
        self.preset_combo.setCurrentIndex(0)
        self._update_preview()

    def _update_preview(self):
        base = self.base_color.name().upper()
        text = self.text_color.name().upper()
        accent, _accent_hover, _accent_pressed = derive_accent_colors(self.base_color)
        self.base_btn.setText(base)
        self.text_btn.setText(text)
        self.base_btn.setStyleSheet(f"background-color: {base}; color: {text}; padding: 7px;")
        self.text_btn.setStyleSheet(f"background-color: {base}; color: {text}; padding: 7px;")
        self.sample_label.setStyleSheet(
            f"background-color: {base}; color: {text}; border: 2px solid {accent}; border-radius: 7px;"
        )

    def selected_colors(self):
        return self.base_color.name(), self.text_color.name()

    def selected_theme_source(self):
        return self.theme_source, self.builtin_preset_name

    def selected_presets(self):
        return [dict(item) for item in self.custom_presets]


class CombinedMainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("和金工具")
        self.setMinimumSize(1050, 750)
        self.is_dark_mode = detect_system_theme()  # 初始为系统主题模式
        saved_config = UnifiedConfigManager.load()
        self.independent_output_dir = saved_config.get("output_dir", BASE_DIR)
        self.custom_theme_colors = {
            mode: dict(values)
            for mode, values in saved_config.get("gui_theme_colors", {}).items()
            if mode in ("dark", "light") and isinstance(values, dict)
        }
        legacy_base = saved_config.get("gui_base_color", "")
        legacy_text = saved_config.get("gui_text_color", "")
        self.theme_source = saved_config.get("gui_theme_source", "default")
        self.builtin_preset_name = saved_config.get("gui_builtin_preset", "")
        current_mode = "dark" if self.is_dark_mode else "light"
        if (
            current_mode not in self.custom_theme_colors
            and QColor(legacy_base).isValid() and QColor(legacy_text).isValid()
        ):
            other_mode = "light" if self.is_dark_mode else "dark"
            other_base, other_text = derive_mode_variant(legacy_base, legacy_text, not self.is_dark_mode)
            self.custom_theme_colors[current_mode] = {"base": legacy_base, "text": legacy_text}
            self.custom_theme_colors[other_mode] = {"base": other_base, "text": other_text}
        if self.theme_source == "builtin":
            preset = next(
                (item for item in BUILTIN_COLOR_PRESETS if item["name"] == self.builtin_preset_name),
                None,
            )
            if preset:
                self.custom_theme_colors = {
                    mode: {"base": preset[mode][0], "text": preset[mode][1]}
                    for mode in ("dark", "light")
                }
            else:
                self.theme_source = "custom"
                self.builtin_preset_name = ""
        saved_font_color = saved_config.get("gui_font_color", "")
        if self.theme_source == "custom":
            self.custom_font_color = (
                QColor(saved_font_color).name()
                if QColor(saved_font_color).isValid()
                else infer_legacy_font_color(self.custom_theme_colors, legacy_text)
            )
        else:
            self.custom_font_color = ""
        if self.theme_source == "custom" and QColor(self.custom_font_color).isValid():
            for values in self.custom_theme_colors.values():
                values["text"] = self.custom_font_color
        current_colors = self.custom_theme_colors.get(current_mode, {})
        self.custom_base_color = current_colors.get("base", "")
        self.custom_text_color = current_colors.get("text", "")
        self.color_presets = saved_config.get("gui_color_presets", [])
        self.recent_files = saved_config.get("recent_files", [])
        self.sidebar_width = saved_config.get("sidebar_width", 310)
        self.file_panel_splitter_sizes = saved_config.get(
            "file_panel_splitter_sizes", [420, 180]
        )
        self.active_palette = {}
        self.setup_ui()

    def setup_ui(self):
        self.setStyleSheet("""
            QMainWindow {
                background-color: #2c3e50;
            }
        """)
        central = QWidget()
        central.setStyleSheet("background-color: #2c3e50;")
        self.setCentralWidget(central)
        main_layout = QHBoxLayout(central)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        sidebar = QWidget()
        self.sidebar = sidebar
        sidebar.setMinimumWidth(230)
        sidebar.setMaximumWidth(520)
        sidebar.setStyleSheet("background-color: #1A324C; border: none; margin: 0px; padding: 0px;")
        sidebar_layout = QVBoxLayout(sidebar)
        sidebar_layout.setContentsMargins(8, 8, 8, 10)
        sidebar_layout.setSpacing(8)

        self.file_tree_panel = FileTreePanel(
            os.path.expanduser("~/Desktop"),
            self,
            splitter_sizes=self.file_panel_splitter_sizes,
        )
        self.file_tree_panel.filesSelected.connect(self.add_explorer_files)
        self.file_tree_panel.filesUnselected.connect(self.remove_explorer_files)
        self.file_tree_panel.filePreviewRequested.connect(self.show_file_preview)
        self.file_tree_panel.rootDirectoryChanged.connect(self.on_root_directory_changed)
        self.file_tree_panel.output_to_root_checkbox.toggled.connect(self.toggle_output_to_root)
        self.file_tree_panel.set_recent_files(self.recent_files)
        sidebar_layout.addWidget(self.file_tree_panel, 1)

        self.button_group = QButtonGroup(self)
        self.button_group.setExclusive(True)

        self.payroll_btn = self._create_nav_button("代发")
        self.compare_btn = self._create_nav_button("对比")
        self.summary_btn = self._create_nav_button("汇总")
        self.template_btn = self._create_nav_button("填表")

        self.button_group.addButton(self.payroll_btn, 0)
        self.button_group.addButton(self.compare_btn, 1)
        self.button_group.addButton(self.summary_btn, 2)
        self.button_group.addButton(self.template_btn, 3)

        self.theme_btn = QPushButton("明暗")
        self.theme_btn.setFixedSize(58, 44)
        self.theme_btn.setFont(QFont("Microsoft YaHei", 11, QFont.Weight.Bold))
        self.theme_btn.setToolTip("切换深色/浅色版本")
        self.theme_btn.setStyleSheet("""
            QPushButton {
                background-color: #2D4F6E;
                border: 1px solid #3498db;
                border-radius: 6px;
                color: #ecf0f1;
                padding: 0px;
                text-align: center;
            }
            QPushButton:hover {
                background-color: #142840;
            }
            QPushButton:pressed {
                background-color: #0F1F33;
            }
        """)
        self.theme_btn.clicked.connect(self.toggle_theme)

        self.color_btn = QPushButton("配色")
        self.color_btn.setFixedSize(58, 44)
        self.color_btn.setFont(QFont("Microsoft YaHei", 11, QFont.Weight.Bold))
        self.color_btn.setToolTip("调整整体颜色风格基调和字体颜色")
        self.color_btn.clicked.connect(self.open_color_dialog)

        self.config_btn = QPushButton("设置")
        self.config_btn.setFixedSize(58, 44)
        self.config_btn.setFont(QFont("Microsoft YaHei", 11, QFont.Weight.Bold))
        self.config_btn.setStyleSheet("""
            QPushButton {
                background-color: #2D4F6E;
                border: 1px solid #3498db;
                border-radius: 6px;
                color: #ecf0f1;
                padding: 0px;
                text-align: center;
            }
            QPushButton:hover {
                background-color: #142840;
            }
            QPushButton:pressed {
                background-color: #0F1F33;
            }
        """)
        self.config_btn.clicked.connect(self.open_config)

        self.activity_bar = QWidget()
        self.activity_bar.setFixedWidth(70)
        activity_layout = QVBoxLayout(self.activity_bar)
        activity_layout.setContentsMargins(6, 8, 6, 8)
        activity_layout.setSpacing(7)
        activity_layout.addWidget(self.payroll_btn)
        activity_layout.addWidget(self.compare_btn)
        activity_layout.addWidget(self.summary_btn)
        activity_layout.addWidget(self.template_btn)
        activity_layout.addStretch()

        # 底部工具使用固定容器和绝对坐标，彻底绕开主题切换时的布局重排。
        self.activity_bottom_tools = QWidget()
        self.activity_bottom_tools.setFixedSize(58, 156)
        for button, y_position in (
            (self.color_btn, 0),
            (self.theme_btn, 56),
            (self.config_btn, 112),
        ):
            button.setParent(self.activity_bottom_tools)
            button.setGeometry(0, y_position, 58, 44)
        activity_layout.addWidget(self.activity_bottom_tools)

        self.stack = QStackedWidget()

        self.payroll_window = payroll_module.MainWindow()
        self.compare_window = compare_module.MainWindow()
        self.summary_window = summary_module.MainWindow()
        self.template_window = template_module.MainWindow()
        for window in (
            self.payroll_window, self.compare_window, self.summary_window, self.template_window
        ):
            # 子工具原本作为独立窗口使用，750px 最小高度嵌入主界面后会挤出末排按钮。
            window.setMinimumSize(0, 0)
            if window.centralWidget() is not None:
                window.centralWidget().setMinimumSize(0, 0)
                embedded_layout = window.centralWidget().layout()
                if embedded_layout is not None:
                    embedded_layout.setContentsMargins(16, 6, 16, 10)
        self.template_window.inputAreaChanged.connect(self.update_template_input_mode)
        self._install_completion_preview_hooks()

        self.stack.addWidget(self.payroll_window)
        self.stack.addWidget(self.compare_window)
        self.stack.addWidget(self.summary_window)
        self.stack.addWidget(self.template_window)

        self.payroll_btn.clicked.connect(lambda: self.switch_module(0))
        self.compare_btn.clicked.connect(lambda: self.switch_module(1))
        self.summary_btn.clicked.connect(lambda: self.switch_module(2))
        self.template_btn.clicked.connect(lambda: self.switch_module(3))

        self.payroll_btn.setChecked(True)
        self.stack.setCurrentIndex(0)

        self.content_stack = QStackedWidget()
        self.preview_widget = FilePreviewWidget(self)
        self.preview_widget.backRequested.connect(self.close_file_preview)
        self.content_stack.addWidget(self.stack)
        self.content_stack.addWidget(self.preview_widget)
        self.content_stack.setCurrentWidget(self.stack)

        # 创建主内容区域布局
        content_widget = QWidget()
        content_widget.setMinimumWidth(520)
        content_layout = QVBoxLayout(content_widget)
        content_layout.setContentsMargins(0, 0, 0, 0)
        content_layout.setSpacing(0)
        
        # 添加堆叠部件
        content_layout.addWidget(self.content_stack, 1)
        
        # 添加底部文字
        self.footer_label = QLabel("小火堆科技专注于AI定制开发")
        self.footer_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        # 调整布局，让文字紧贴底部
        content_layout.addWidget(self.footer_label)
        content_layout.setContentsMargins(0, 0, 0, 0)
        # 确保文字与底部边框完全贴合
        self.footer_label.setContentsMargins(0, 0, 0, 0)
        
        self.main_splitter = QSplitter(Qt.Orientation.Horizontal)
        self.main_splitter.setHandleWidth(6)
        self.main_splitter.setChildrenCollapsible(False)
        self.main_splitter.addWidget(sidebar)
        self.main_splitter.addWidget(content_widget)
        self.main_splitter.setStretchFactor(0, 0)
        self.main_splitter.setStretchFactor(1, 1)
        self.main_splitter.setSizes([self.sidebar_width, 740])

        self.sidebar_resize_timer = QTimer(self)
        self.sidebar_resize_timer.setSingleShot(True)
        self.sidebar_resize_timer.setInterval(350)
        self.sidebar_resize_timer.timeout.connect(self._save_sidebar_width)
        self.main_splitter.splitterMoved.connect(lambda _pos, _index: self.sidebar_resize_timer.start())

        self.file_panel_resize_timer = QTimer(self)
        self.file_panel_resize_timer.setSingleShot(True)
        self.file_panel_resize_timer.setInterval(350)
        self.file_panel_resize_timer.timeout.connect(self._save_file_panel_splitter_sizes)
        self.file_tree_panel.content_splitter.splitterMoved.connect(
            lambda _pos, _index: self.file_panel_resize_timer.start()
        )

        main_layout.addWidget(self.activity_bar)
        main_layout.addWidget(self.main_splitter, 1)
        
        self._rebind_module_config_buttons()
        self._apply_output_directory(
            self.file_tree_panel.path_label.text(),
            lock_to_root=True,
        )
        
        # 初始化时应用主题样式
        self.update_theme_styles()

    def _create_nav_button(self, text):
        btn = QPushButton(text)
        btn.setCheckable(True)
        btn.setFixedSize(58, 44)
        btn.setFont(QFont("Microsoft YaHei", 11, QFont.Weight.Bold))
        btn.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        btn.setStyleSheet("""
            QPushButton {
                background-color: #2D4F6E;
                border: 1px solid #3498db;
                border-radius: 6px;
                font-size: 12px;
                color: #ecf0f1;
            }
            QPushButton:hover {
                background-color: #142840;
            }
            QPushButton:checked {
                background-color: #3498db;
                color: white;
                border: 1px solid #3498db;
            }
        """)
        return btn

    def _rebind_module_config_buttons(self):
        for window in (self.payroll_window, self.compare_window, self.summary_window, self.template_window):
            if hasattr(window, "config_btn"):
                window.config_btn.setEnabled(False)
                window.config_btn.setText("")
                window.config_btn.setStyleSheet("background-color: transparent; border: none;")
                try:
                    window.config_btn.clicked.disconnect()
                except Exception:
                    pass
                window.config_btn.clicked.connect(self.open_config)

    def add_explorer_files(self, paths):
        """把左侧文件树选中项加入当前功能。"""
        if self.stack.currentIndex() == 3 and self.template_window.active_input_area == "template":
            if len(paths) != 1:
                QMessageBox.information(self, "选择模板", "设置模板时请只选择一个 Excel 文件。")
                return
            self.template_window.set_template_from_file(paths[0])
            return
        current_window = self.stack.currentWidget()
        drop_area = getattr(current_window, "drop_area", None)
        if drop_area is None:
            QMessageBox.warning(self, "无法添加", "当前页面没有可用的文件输入区。")
            return
        drop_area.add_files(paths)

    def remove_explorer_files(self, paths):
        """取消勾选时，同步移除当前功能中由文件树选定的文件。"""
        normalized = {os.path.abspath(path) for path in paths}
        if self.stack.currentIndex() == 3 and self.template_window.active_input_area == "template":
            selected = self.template_window.selected_template or {}
            selected_path = selected.get("file_path", "") if isinstance(selected, dict) else ""
            if selected_path and os.path.abspath(selected_path) in normalized:
                self.template_window.on_clear_template()
            return

        current_window = self.stack.currentWidget()
        drop_area = getattr(current_window, "drop_area", None)
        if drop_area is None:
            return
        remaining = [
            path for path in drop_area.files
            if os.path.abspath(path) not in normalized
        ]
        if len(remaining) != len(drop_area.files):
            drop_area.files = remaining
            drop_area.filesDropped.emit(list(remaining))

    def show_file_preview(self, path):
        """用右侧内容区覆盖当前功能页并预览文件。"""
        if not path or not os.path.isfile(path):
            return
        if not path.lower().endswith((".xlsx", ".xls", ".csv")):
            return
        self._record_recent_file(path)
        self.content_stack.setCurrentWidget(self.preview_widget)
        self.preview_widget.load_file(path)

    def _record_recent_file(self, path):
        path = os.path.abspath(path)
        self.recent_files = [
            item for item in self.recent_files
            if os.path.abspath(item.get("path", "")) != path
        ]
        self.recent_files.insert(0, {"path": path, "opened_at": datetime.now().timestamp()})
        self.recent_files = self.recent_files[:50]
        self.file_tree_panel.set_recent_files(self.recent_files)
        config = UnifiedConfigManager.load()
        config["recent_files"] = self.recent_files
        UnifiedConfigManager.save(config)

    def _save_sidebar_width(self):
        width = self.main_splitter.sizes()[0]
        if 230 <= width <= 520:
            self.sidebar_width = width
            config = UnifiedConfigManager.load()
            config["sidebar_width"] = width
            UnifiedConfigManager.save(config)

    def _save_file_panel_splitter_sizes(self):
        sizes = self.file_tree_panel.content_splitter.sizes()
        if len(sizes) == 2 and all(size >= 80 for size in sizes):
            self.file_panel_splitter_sizes = sizes
            config = UnifiedConfigManager.load()
            config["file_panel_splitter_sizes"] = sizes
            UnifiedConfigManager.save(config)

    def close_file_preview(self):
        self.content_stack.setCurrentWidget(self.stack)

    def _queue_output_preview(self, paths):
        if isinstance(paths, (str, os.PathLike)):
            paths = [os.fspath(paths)]
        for path in paths or []:
            if path and os.path.isfile(path) and str(path).lower().endswith((".xlsx", ".xls", ".csv")):
                QTimer.singleShot(0, lambda selected=str(path): self.show_file_preview(selected))
                return

    def _install_completion_preview_hooks(self):
        """处理成功弹窗关闭后，自动预览第一个生成的表格文件。"""
        hooks = (
            (self.payroll_window, lambda args: args[0] if args else []),
            (self.compare_window, lambda args: [args[1]] if len(args) > 1 and args[0] else []),
            (self.summary_window, lambda args: [args[0]] if args else []),
            (self.template_window, lambda args: args[0] if args else []),
        )
        for window, output_extractor in hooks:
            original = window.on_finished

            def wrapped(*args, _original=original, _extractor=output_extractor):
                _original(*args)
                self._queue_output_preview(_extractor(args))

            window.on_finished = wrapped

    def switch_module(self, index):
        self.close_file_preview()
        self.stack.setCurrentIndex(index)
        if index == 3:
            self.update_template_input_mode(self.template_window.active_input_area)
            return
        self.file_tree_panel.set_action_text("添加选中文件到当前功能")
        self.file_tree_panel.set_allowed_extensions((".xlsx", ".xls", ".csv", ".zip"))

    def update_template_input_mode(self, area):
        if self.stack.currentIndex() != 3:
            return
        if area == "template":
            self.file_tree_panel.set_action_text("将选中文件设为模板")
            self.file_tree_panel.set_allowed_extensions((".xlsx", ".xls"))
        else:
            self.file_tree_panel.set_action_text("添加选中文件到源数据")
            self.file_tree_panel.set_allowed_extensions((".xlsx", ".xls", ".csv"))

    def on_root_directory_changed(self, path):
        if self.file_tree_panel.output_to_root_checkbox.isChecked():
            self._apply_output_directory(path, lock_to_root=True)

    def toggle_output_to_root(self, checked):
        if checked:
            self.independent_output_dir = UnifiedConfigManager.load().get(
                "output_dir", self.independent_output_dir
            )
            path = self.file_tree_panel.path_label.text()
        else:
            path = UnifiedConfigManager.load().get("output_dir", self.independent_output_dir)
            self.independent_output_dir = path
        self._apply_output_directory(path, lock_to_root=checked)

    def _apply_output_directory(self, path, lock_to_root):
        if not path or not os.path.isdir(path):
            path = BASE_DIR
        output_font = QFont("Microsoft YaHei", 11, QFont.Weight.DemiBold)
        for window in (
            self.payroll_window,
            self.compare_window,
            self.summary_window,
            self.template_window,
        ):
            window.output_dir = path
            if hasattr(window, "config") and isinstance(window.config, dict):
                window.config["output_dir"] = path
            if hasattr(window, "output_dir_label"):
                window.output_dir_label.setText(f"输出目录: {path}")
                window.output_dir_label.setFont(output_font)
                window.output_dir_label.setWordWrap(True)
            if hasattr(window, "select_dir_btn"):
                window.select_dir_btn.setVisible(not lock_to_root)

    def open_config(self):
        dialog = UnifiedConfigDialog(self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            values = dialog.get_values()
            unified = UnifiedConfigManager.load()
            for key in ("payroll", "compare", "summary", "template"):
                current = unified.get(key, {})
                incoming = values.get(key, {})
                api_url = incoming.get("api_url", "").strip()
                api_key = incoming.get("api_key", "").strip()
                if api_url:
                    current["api_url"] = api_url
                if api_key:
                    current["api_key"] = api_key
                unified[key] = current
            unified["summary_garbage_keywords"] = values["summary_garbage_keywords"]
            UnifiedConfigManager.save(unified)
            self._refresh_modules_config()

    def _refresh_modules_config(self):
        for module, window, include_keywords in (
            (payroll_module, self.payroll_window, False),
            (compare_module, self.compare_window, False),
            (summary_module, self.summary_window, True),
            (template_module, self.template_window, False)
        ):
            new_config = module.ConfigManager.load()
            window.config = new_config
            window.api_base = new_config.get("api_base", module.DEFAULT_API_BASE)
            window.api_key = new_config.get("api_key", module.DEFAULT_API_KEY)
            window.output_dir = new_config.get("output_dir", BASE_DIR)
            if include_keywords:
                module.GARBAGE_KEYWORDS = new_config.get("garbage_keywords", module.DEFAULT_GARBAGE_KEYWORDS.copy())

    def _theme_defaults(self):
        if self.is_dark_mode:
            return "#2c3e50", "#ecf0f1"
        return "#f5f5f5", "#333333"

    def _build_gui_palette(self):
        default_base, default_text = self._theme_defaults()
        custom_valid = (
            QColor(self.custom_base_color).isValid()
            and QColor(self.custom_text_color).isValid()
        )
        if not custom_valid:
            if self.is_dark_mode:
                return {
                    "main_bg": "#2c3e50", "sidebar_bg": "#1A324C", "button_bg": "#2D4F6E",
                    "button_border": "#3498db", "text_color": "#ecf0f1",
                    "accent": "#3498db", "accent_hover": "#2980b9", "accent_pressed": "#2472a4",
                    "hover_bg": "#142840", "pressed_bg": "#0F1F33",
                }
            return {
                "main_bg": "#f5f5f5", "sidebar_bg": "#e0e0e0", "button_bg": "#ffffff",
                "button_border": "#3498db", "text_color": "#333333",
                "accent": "#3498db", "accent_hover": "#2980b9", "accent_pressed": "#2472a4",
                "hover_bg": "#e8e8e8", "pressed_bg": "#d0d0d0",
            }

        base = QColor(self.custom_base_color)
        text = QColor(self.custom_text_color)
        is_dark_base = base.lightness() < 135
        sidebar = base.darker(120 if is_dark_base else 106)
        button = base.lighter(135 if is_dark_base else 104)
        hover = base.lighter(155 if is_dark_base else 97)
        pressed = base.darker(125 if is_dark_base else 112)
        accent, accent_hover, accent_pressed = derive_accent_colors(base)
        return {
            "main_bg": base.name(),
            "sidebar_bg": sidebar.name(),
            "button_bg": button.name(),
            "button_border": accent,
            "accent": accent,
            "accent_hover": accent_hover,
            "accent_pressed": accent_pressed,
            "text_color": text.name(),
            "hover_bg": hover.name(),
            "pressed_bg": pressed.name(),
        }

    def open_color_dialog(self):
        default_base, default_text = self._theme_defaults()
        dialog = GuiColorDialog(
            self.custom_base_color,
            self.custom_text_color,
            default_base,
            default_text,
            self.is_dark_mode,
            custom_presets=self.color_presets,
            theme_source=self.theme_source,
            builtin_preset_name=self.builtin_preset_name,
            parent=self,
        )
        dialog.presetsChanged.connect(self._save_color_presets)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        self.color_presets = dialog.selected_presets()
        self.theme_source, self.builtin_preset_name = dialog.selected_theme_source()
        current_mode = "dark" if self.is_dark_mode else "light"
        if self.theme_source == "default":
            self.custom_base_color = ""
            self.custom_text_color = ""
            self.custom_font_color = ""
            self.custom_theme_colors = {}
            self.builtin_preset_name = ""
        elif self.theme_source == "builtin":
            preset = next(
                item for item in BUILTIN_COLOR_PRESETS
                if item["name"] == self.builtin_preset_name
            )
            self.custom_theme_colors = {
                mode: {"base": preset[mode][0], "text": preset[mode][1]}
                for mode in ("dark", "light")
            }
            self.custom_base_color = self.custom_theme_colors[current_mode]["base"]
            self.custom_text_color = self.custom_theme_colors[current_mode]["text"]
            self.custom_font_color = ""
        else:
            self.custom_base_color, self.custom_text_color = dialog.selected_colors()
            self.custom_font_color = self.custom_text_color
            self.builtin_preset_name = ""
            other_mode = "light" if self.is_dark_mode else "dark"
            other_base, other_text = derive_mode_variant(
                self.custom_base_color, self.custom_text_color, not self.is_dark_mode
            )
            self.custom_theme_colors[current_mode] = {
                "base": self.custom_base_color, "text": self.custom_text_color
            }
            self.custom_theme_colors[other_mode] = {"base": other_base, "text": other_text}
        self._persist_color_settings()
        self.update_theme_styles()

    def _save_color_presets(self, presets):
        """保存/删除个人组合时立即持久化，即使随后关闭调色窗口也不会丢失。"""
        self.color_presets = [dict(item) for item in presets]
        config = UnifiedConfigManager.load()
        config["gui_color_presets"] = self.color_presets
        UnifiedConfigManager.save(config)

    def _persist_color_settings(self):
        config = UnifiedConfigManager.load()
        config["gui_base_color"] = self.custom_base_color
        config["gui_text_color"] = self.custom_text_color
        config["gui_font_color"] = self.custom_font_color
        config["gui_theme_colors"] = self.custom_theme_colors
        config["gui_theme_source"] = self.theme_source
        config["gui_builtin_preset"] = self.builtin_preset_name
        config["gui_color_presets"] = self.color_presets
        UnifiedConfigManager.save(config)

    def toggle_theme(self):
        self.is_dark_mode = not self.is_dark_mode
        current_mode = "dark" if self.is_dark_mode else "light"
        current_colors = self.custom_theme_colors.get(current_mode, {})
        self.custom_base_color = current_colors.get("base", "")
        self.custom_text_color = current_colors.get("text", "")
        self._persist_color_settings()
        self.theme_btn.setText("明暗")
        self.theme_btn.setToolTip("当前为深色，点击切换浅色" if self.is_dark_mode else "当前为浅色，点击切换深色")
        self.update_theme_styles()

    def update_theme_styles(self):
        palette = self._build_gui_palette()
        self.active_palette = palette
        main_bg = palette["main_bg"]
        sidebar_bg = palette["sidebar_bg"]
        button_bg = palette["button_bg"]
        button_border = palette["button_border"]
        text_color = palette["text_color"]
        hover_bg = palette["hover_bg"]
        pressed_bg = palette["pressed_bg"]
        accent = palette["accent"]
        accent_hover = palette["accent_hover"]
        accent_pressed = palette["accent_pressed"]
        
        # 更新主窗口样式
        self.setStyleSheet(f"""
            QMainWindow {{
                background-color: {main_bg};
            }}
        """)
        
        # 更新中央部件样式
        central = self.centralWidget()
        central.setStyleSheet(f"background-color: {main_bg};")
        
        # 更新侧边栏样式
        self.sidebar.setStyleSheet(f"background-color: {sidebar_bg}; border: none; margin: 0px; padding: 0px;")
        self.activity_bar.setStyleSheet(
            f"background-color: {QColor(sidebar_bg).darker(112).name()}; border: none;"
        )
        splitter_handle = QColor(sidebar_bg).lighter(128).name()
        self.main_splitter.setStyleSheet(f"""
            QSplitter::handle {{ background-color: {splitter_handle}; }}
            QSplitter::handle:hover {{ background-color: {accent}; }}
            QSplitter::handle:pressed {{ background-color: {accent_hover}; }}
        """)
        
        # 更新导航按钮样式
        for btn in [self.payroll_btn, self.compare_btn, self.summary_btn, self.template_btn]:
            btn.setStyleSheet(f"""
                QPushButton {{
                    background-color: {button_bg};
                    border: 1px solid {button_border};
                    border-radius: 6px;
                    font-size: 12px;
                    color: {text_color};
                }}
                QPushButton:hover {{
                    background-color: {hover_bg};
                }}
                QPushButton:checked {{
                    background-color: {accent};
                    color: {text_color};
                    border: 1px solid {accent};
                }}
            """)
        self.file_tree_panel.apply_theme(self.is_dark_mode, palette)
        self.preview_widget.apply_theme(self.is_dark_mode, palette)
        
        # 更新主题按钮样式
        self.theme_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {button_bg};
                border: 1px solid {button_border};
                border-radius: 6px;
                color: {text_color};
                padding: 0px;
                text-align: center;
            }}
            QPushButton:hover {{
                background-color: {hover_bg};
            }}
            QPushButton:pressed {{
                background-color: {pressed_bg};
            }}
        """)
        
        # 更新配置按钮样式
        self.config_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {button_bg};
                border: 1px solid {button_border};
                border-radius: 6px;
                color: {text_color};
                padding: 0px;
                text-align: center;
            }}
            QPushButton:hover {{
                background-color: {hover_bg};
            }}
            QPushButton:pressed {{
                background-color: {pressed_bg};
            }}
        """)

        self.color_btn.setStyleSheet(f"""
            QPushButton {{
                background-color: {button_bg}; border: 1px solid {button_border};
                border-radius: 6px; color: {text_color}; padding: 0px;
            }}
            QPushButton:hover {{ background-color: {hover_bg}; }}
            QPushButton:pressed {{ background-color: {pressed_bg}; }}
        """)

        module_style = f"""
            QMainWindow, QMainWindow > QWidget {{ background-color: {main_bg}; color: {text_color}; }}
            QLabel {{ color: {text_color}; }}
            QLineEdit, QTextEdit, QPlainTextEdit, QComboBox {{
                background-color: {button_bg}; color: {text_color};
                border-color: {button_border};
            }}
            QLineEdit:focus, QTextEdit:focus, QPlainTextEdit:focus {{ border-color: {accent}; }}
            QListWidget::item:selected {{ background-color: {accent}; color: {text_color}; }}
            QPushButton {{
                background-color: {accent}; color: {text_color}; border: none;
                border-radius: 8px; padding: 10px 18px; font-weight: bold;
            }}
            QPushButton:hover {{ background-color: {accent_hover}; }}
            QPushButton:pressed {{ background-color: {accent_pressed}; }}
            QPushButton:disabled {{ background-color: {button_bg}; color: {text_color}; }}
            QProgressBar {{ color: {text_color}; }}
        """
        for window in (self.payroll_window, self.compare_window, self.summary_window, self.template_window):
            window.setStyleSheet(module_style)

        primary_button_style = f"""
            QPushButton {{
                background-color: {accent}; color: {text_color}; border: none;
                border-radius: 8px; padding: 10px 18px; font-weight: bold;
            }}
            QPushButton:hover {{ background-color: {accent_hover}; }}
            QPushButton:pressed {{ background-color: {accent_pressed}; }}
            QPushButton:disabled {{ background-color: {button_bg}; color: {text_color}; }}
        """
        for window in (self.payroll_window, self.compare_window, self.summary_window, self.template_window):
            if hasattr(window, "execute_btn"):
                window.execute_btn.setStyleSheet(primary_button_style)
        if hasattr(self.template_window, "select_template_btn"):
            self.template_window.select_template_btn.setStyleSheet(primary_button_style)
        
        # 更新所有模块中的DropArea样式
        self.update_drop_area_styles()
        
        # 更新所有模块中的对话框样式
        self.update_module_dialog_styles()
        
        # 更新所有模块中的标题颜色
        title_color = text_color  # 使用与文本相同的颜色
        for window in [self.payroll_window, self.compare_window, self.summary_window, self.template_window]:
            if window is not None and hasattr(window, 'title'):
                window.title.setStyleSheet(f"color: {title_color};")
        
        self.footer_label.setStyleSheet(f"""
            QLabel {{
                font-family: 'Microsoft YaHei'; font-size: 12px; color: {text_color};
                padding: 5px; background-color: transparent;
            }}
        """)

    def update_drop_area_styles(self):
        """更新所有模块中的DropArea样式"""
        custom_colors = bool(self.custom_base_color and self.custom_text_color)
        if custom_colors:
            border_color = self.active_palette["accent_hover"]
            hover_border_color = self.active_palette["accent"]
            hover_bg_color = self.active_palette["hover_bg"]
            text_color = self.active_palette["text_color"]
            format_text_color = self.active_palette["text_color"]
        elif self.is_dark_mode:
            # 深色模式下的DropArea样式
            border_color = "#2980b9"
            hover_border_color = "#3498db"
            hover_bg_color = "rgba(44, 62, 80, 0.5)"
            text_color = "#bdc3c7"
            format_text_color = "#95a5a6"
        else:
            # 浅色模式下的DropArea样式
            border_color = "#3498db"
            hover_border_color = "#2980b9"
            hover_bg_color = "#D5DBDB"  # 修改为要求的色号
            text_color = "#7f8c8d"
            format_text_color = "#95a5a6"
        
        # 定义DropArea的基础样式
        base_style = f"""
            DropArea {{
                border: 3px dashed {border_color};
                border-radius: 15px;
                background-color: transparent;
            }}
            DropArea:hover {{
                border-color: {hover_border_color};
                background-color: {hover_bg_color};
            }}
        """
        
        # 定义拖拽时的样式
        drag_enter_style = f"""
            DropArea {{
                border: 3px dashed {hover_border_color};
                border-radius: 15px;
                background-color: {hover_bg_color};
            }}
        """
        
        # 遍历所有模块窗口，更新其中的部件样式
        for window in [self.payroll_window, self.compare_window, self.summary_window, self.template_window]:
            if window is None:
                continue
            
            # 查找窗口中的所有子部件
            all_widgets = window.findChildren(QWidget)
            for widget in all_widgets:
                # 检查是否是DropArea类的实例
                if hasattr(widget, '__class__') and widget.__class__.__name__ in ('DropArea', 'TemplateDropArea'):
                    try:
                        widget_class = widget.__class__.__name__
                        widget_base_style = base_style.replace("DropArea", widget_class)
                        widget_drag_style = drag_enter_style.replace("DropArea", widget_class)
                        # 更新基础样式
                        widget.setStyleSheet(widget_base_style)
                        
                        # 更新提示文字颜色和背景
                        if hasattr(widget, "icon_label"):
                            widget.icon_label.setStyleSheet("background-color: transparent;")
                        if hasattr(widget, "hint_label"):
                            widget.hint_label.setStyleSheet(f"color: {text_color}; background-color: transparent;")
                        if hasattr(widget, "format_label"):
                            widget.format_label.setStyleSheet(f"color: {format_text_color}; background-color: transparent;")
                        
                        # 定义事件处理函数，使用闭包来捕获当前widget
                        def create_drag_enter_handler(w, style):
                            def handler(event):
                                if event.mimeData().hasUrls():
                                    if hasattr(w, "activated"):
                                        w.activated.emit()
                                    event.acceptProposedAction()
                                    w.setStyleSheet(style)
                            return handler
                        
                        def create_drag_leave_handler(w, style):
                            def handler(event):
                                w.setStyleSheet(style)
                            return handler
                        
                        # 重写dragEnterEvent和dragLeaveEvent方法以使用新的样式
                        widget.dragEnterEvent = create_drag_enter_handler(widget, widget_drag_style)
                        widget.dragLeaveEvent = create_drag_leave_handler(widget, widget_base_style)
                    except Exception as e:
                        # 捕获异常，避免因为单个组件的问题导致整个程序闪退
                        pass
                
                # 检查是否是QListWidget类的实例，用于更新文件列表的背景色
                elif hasattr(widget, '__class__') and widget.__class__.__name__ == 'QListWidget':
                    try:
                        list_bg = self.active_palette["button_bg"]
                        list_text = self.active_palette["text_color"]
                        list_hover = self.active_palette["hover_bg"]
                        widget.setStyleSheet(f"""
                            QListWidget {{
                                border: 1px solid {self.active_palette['accent']}; border-radius: 8px;
                                background-color: {list_bg}; font-size: 11px; color: {list_text};
                                padding: 2px; outline: 0;
                            }}
                            QListWidget QWidget {{ background: transparent; padding: 0px; }}
                            QListWidget QLabel {{ color: {list_text}; background: transparent; }}
                            QListWidget::item {{
                                padding: 0px; margin: 2px 4px; border-radius: 4px;
                                color: {list_text}; border: none; min-height: 38px; max-height: 38px;
                            }}
                            QListWidget::item:focus {{ outline: none; border: none; }}
                            QListWidget::item:selected {{
                                background-color: {self.active_palette['accent']}; color: {list_text}; border: none; outline: none;
                            }}
                            QListWidget::item:selected QLabel {{ color: {list_text}; }}
                            QListWidget::item:hover:!selected {{ background-color: {list_hover}; }}
                        """)
                    except Exception as e:
                        pass

    def get_dialog_style(self):
        """根据当前主题模式生成对话框样式"""
        palette = self.active_palette or self._build_gui_palette()
        return f"""
            QMessageBox, QDialog {{ background-color: {palette['main_bg']}; }}
            QMessageBox QLabel, QDialog QLabel {{ color: {palette['text_color']}; }}
            QDialog QLineEdit, QDialog QComboBox {{
                background-color: {palette['button_bg']}; color: {palette['text_color']};
                border: 1px solid {palette['button_border']}; border-radius: 6px; padding: 6px 8px;
            }}
            QMessageBox QPushButton, QDialog QPushButton {{
                background-color: {palette['button_bg']};
                border: 1px solid {palette['button_border']}; border-radius: 4px;
                color: {palette['text_color']}; padding: 6px 16px; min-width: 60px;
            }}
            QMessageBox QPushButton:hover, QDialog QPushButton:hover {{
                background-color: {palette['hover_bg']};
            }}
            QPushButton#btn_ok {{ border: 1px solid {palette['button_border']}; }}
            QPushButton#btn_cancel {{ border: 1px solid {palette['button_border']}; }}
        """

    def update_module_dialog_styles(self):
        """更新所有模块中的对话框样式"""
        dialog_style = self.get_dialog_style()
        
        # 遍历所有模块窗口，更新其中的对话框样式
        for window in [self.payroll_window, self.compare_window, self.summary_window, self.template_window]:
            if window is None:
                continue
            
            # 为窗口添加dialog_style属性，供模块内部使用
            window.dialog_style = dialog_style
            
            # 如果窗口有custom_msg_box方法，重写它以使用新的样式
            if hasattr(window, 'custom_msg_box'):
                original_custom_msg_box = window.custom_msg_box
                
                def new_custom_msg_box(type_str, title, text):
                    from PyQt6.QtWidgets import QMessageBox
                    msg = QMessageBox(window)
                    msg.setWindowTitle(title)
                    msg.setText(text)
                    msg.setStyleSheet(dialog_style)
                    
                    if type_str == "warning":
                        msg.setIcon(QMessageBox.Icon.Warning)
                    elif type_str == "critical":
                        msg.setIcon(QMessageBox.Icon.Critical)
                    else:
                        msg.setIcon(QMessageBox.Icon.Information)
                    
                    btn_ok = msg.addButton("确认", QMessageBox.ButtonRole.AcceptRole)
                    btn_ok.setObjectName("btn_ok")
                    msg.exec()
                
                window.custom_msg_box = new_custom_msg_box


def main():
    app = QApplication(sys.argv)
    window = CombinedMainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
