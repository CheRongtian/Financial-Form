"""跨平台加载和保存本地 .env 中的 API 配置。"""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Dict, Tuple


ENV_NAMES: Dict[str, Tuple[str, str]] = {
    "payroll": ("HEJIN_PAYROLL_API_URL", "HEJIN_PAYROLL_API_KEY"),
    "compare": ("HEJIN_COMPARE_API_URL", "HEJIN_COMPARE_API_KEY"),
    "summary": ("HEJIN_SUMMARY_API_URL", "HEJIN_SUMMARY_API_KEY"),
    "template": ("HEJIN_TEMPLATE_API_URL", "HEJIN_TEMPLATE_API_KEY"),
}


def _external_app_dir() -> Path:
    """返回源码目录或打包程序外部、用户可编辑的目录。"""
    if not getattr(sys, "frozen", False):
        return Path(__file__).resolve().parent
    executable = Path(sys.executable).resolve()
    if sys.platform == "darwin":
        for parent in executable.parents:
            if parent.suffix == ".app":
                return parent.parent
    return executable.parent


def env_file_path() -> Path:
    override = os.environ.get("HEJIN_ENV_FILE", "").strip()
    if override:
        return Path(override).expanduser().resolve()
    return _external_app_dir() / ".env"


def _unquote(value: str) -> str:
    if len(value) >= 2 and value[0] == value[-1] and value[0] in {"'", '"'}:
        value = value[1:-1]
    return value.replace(r"\n", "\n") if "\n" not in value else value


def load_env() -> None:
    """加载 .env；系统环境变量优先，不被文件内容覆盖。"""
    path = env_file_path()
    if not path.is_file():
        return
    try:
        for raw_line in path.read_text(encoding="utf-8").splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#"):
                continue
            if line.startswith("export "):
                line = line[7:].lstrip()
            if "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            if key:
                os.environ.setdefault(key, _unquote(value.strip()))
    except OSError:
        pass


def get_api_config(module_name: str) -> Tuple[str, str]:
    load_env()
    url_name, key_name = ENV_NAMES[module_name]
    api_url = os.environ.get(url_name) or os.environ.get("HEJIN_API_URL", "")
    api_key = os.environ.get(key_name) or os.environ.get("HEJIN_API_KEY", "")
    return api_url.strip(), api_key.strip()


def update_api_config(module_name: str, api_url: str, api_key: str) -> None:
    """更新指定模块的 .env 配置，不把密钥写入 JSON。"""
    load_env()
    url_name, key_name = ENV_NAMES[module_name]
    os.environ[url_name] = api_url or ""
    os.environ[key_name] = api_key or ""

    path = env_file_path()
    values: Dict[str, str] = {}
    comments = [
        "# 和金工具本地配置（包含敏感信息，请勿提交 Git）",
        "# 可复制 .env.example 重新创建本文件。",
    ]
    if path.is_file():
        try:
            for raw_line in path.read_text(encoding="utf-8").splitlines():
                line = raw_line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                name, value = line.split("=", 1)
                values[name.strip()] = _unquote(value.strip())
        except OSError:
            pass

    for names in ENV_NAMES.values():
        for name in names:
            values[name] = os.environ.get(name, values.get(name, ""))

    def quote(value: str) -> str:
        escaped = value.replace("\\", "\\\\").replace('"', '\\"').replace("\n", r"\n")
        return f'"{escaped}"'

    lines = comments + [""] + [
        f"{name}={quote(values[name])}"
        for names in ENV_NAMES.values()
        for name in names
    ]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    try:
        path.chmod(0o600)
    except OSError:
        pass
