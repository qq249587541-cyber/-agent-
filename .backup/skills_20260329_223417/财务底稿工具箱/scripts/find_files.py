# -*- coding: utf-8 -*-
"""查找文件"""
from pathlib import Path

base = Path("C:/Users/skyline/Desktop/讯汇数据库")

print("查找清洗后余额表...")
for f in base.rglob("*.xlsx"):
    if "清洗后" in f.name:
        print(f"  {f.relative_to(base)}")

print("\n查找底稿...")
for f in base.rglob("*应付*.xlsx"):
    if "~$" not in f.name and "bak" not in f.name:
        print(f"  {f.relative_to(base)}")
