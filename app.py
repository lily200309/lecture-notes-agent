# -*- coding: utf-8 -*-
"""听课记录智能体 - 入口。首次运行进入设置向导，之后进入主界面。"""
import sys

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")

from core.server import run

if __name__ == "__main__":
    run()
