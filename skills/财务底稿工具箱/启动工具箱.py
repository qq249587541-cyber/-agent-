#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
财务底稿工具箱 - 启动脚本
"""

import sys
from pathlib import Path

# 添加技能目录到路径
skills_dir = Path(__file__).parent.parent
sys.path.insert(0, str(skills_dir))

from 财务底稿工具箱.scripts.financial_toolkit import run_toolkit_gui

if __name__ == "__main__":
    run_toolkit_gui()
