"""为 Qt 界面选择当前操作系统实际可用的字体。"""

from __future__ import annotations

import sys
from functools import lru_cache

from PyQt6.QtGui import QFont, QFontDatabase, QGuiApplication


def _platform_candidates(kind: str) -> tuple[str, ...]:
    if sys.platform == "darwin":
        choices = {
            "ui": ("PingFang SC", "Hiragino Sans GB", "Helvetica Neue"),
            "emoji": ("Apple Color Emoji",),
            "mono": ("Menlo", "SF Mono", "Monaco"),
        }
    elif sys.platform == "win32":
        choices = {
            "ui": ("Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI"),
            "emoji": ("Segoe UI Emoji", "Segoe UI Symbol"),
            "mono": ("Consolas", "Cascadia Mono", "Courier New"),
        }
    else:
        choices = {
            "ui": ("Noto Sans CJK SC", "WenQuanYi Micro Hei", "DejaVu Sans"),
            "emoji": ("Noto Color Emoji", "Symbola"),
            "mono": ("Noto Sans Mono CJK SC", "DejaVu Sans Mono", "Liberation Mono"),
        }
    return choices[kind]


@lru_cache(maxsize=None)
def _available_families() -> frozenset[str]:
    if QGuiApplication.instance() is None:
        return frozenset()
    return frozenset(QFontDatabase.families())


def _select_family(kind: str) -> str:
    installed = _available_families()
    for family in _platform_candidates(kind):
        if not installed or family in installed:
            return family
    return QFont().defaultFamily()


@lru_cache(maxsize=None)
def ui_font_family() -> str:
    return _select_family("ui")


@lru_cache(maxsize=None)
def emoji_font_family() -> str:
    return _select_family("emoji")


@lru_cache(maxsize=None)
def monospace_font_family() -> str:
    return _select_family("mono")
