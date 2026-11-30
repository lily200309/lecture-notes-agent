# -*- coding: utf-8 -*-
"""配置管理：API Key、保存目录、序号。配置文件始终放在程序所在目录。"""
import json
import sys
from pathlib import Path


def app_dir() -> Path:
    """程序所在目录（打包后为 exe 所在目录，开发时为项目根目录）。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


CONFIG_PATH = app_dir() / "config.json"
TEMPLATE_PATH = app_dir() / "模板.docx"

DEFAULT_CONFIG = {
    "api_key": "",
    "api_base": "https://api.deepseek.com",
    "model": "deepseek-flash",
    "output_dir": "",
    "port": 8765,
}


def load_config() -> dict:
    cfg = dict(DEFAULT_CONFIG)
    if CONFIG_PATH.exists():
        try:
            cfg.update(json.loads(CONFIG_PATH.read_text(encoding="utf-8")))
        except Exception:
            pass
    return cfg


def save_config(cfg: dict) -> None:
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def is_configured(cfg: dict | None = None) -> bool:
    cfg = cfg or load_config()
    return bool(cfg.get("api_key", "").strip()) and bool(cfg.get("output_dir", "").strip())


def counter_path(output_dir: str | Path) -> Path:
    return Path(output_dir) / ".听课记录序号.txt"


def next_index(output_dir: str | Path) -> int:
    p = counter_path(output_dir)
    if not p.exists():
        return 1
    try:
        n = int(p.read_text(encoding="utf-8").strip())
        return n if n >= 1 else 1
    except (ValueError, OSError):
        return 1


def set_index(output_dir: str | Path, value: int) -> None:
    counter_path(output_dir).write_text(str(value), encoding="utf-8")
