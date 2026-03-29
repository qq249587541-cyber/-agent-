#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
报表取数与核对 - 启动脚本
"""
import sys
from pathlib import Path

# 添加当前目录到路径
skill_dir = Path(__file__).parent
sys.path.insert(0, str(skill_dir))

from scripts.report_gui import run_report_gui

if __name__ == "__main__":
    run_report_gui()
