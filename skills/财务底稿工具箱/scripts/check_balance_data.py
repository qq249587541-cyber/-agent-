# -*- coding: utf-8 -*-
"""检查余额表数据结构"""
from pathlib import Path
import pandas as pd

# 路径
base_path = Path("C:/Users/skyline/Desktop/讯汇数据库")

# 查找余额表
balance_file = None
for folder in base_path.rglob("*"):
    if folder.is_dir():
        files = list(folder.glob("清洗后_*.xlsx"))
        for f in files:
            if "埃克威" in f.name:
                balance_file = f
                break
    if balance_file:
        break

if balance_file is None:
    print("未找到埃克威余额表文件")
    exit(1)

print(f"余额表文件: {balance_file}")
df = pd.read_excel(balance_file)

print(f"\n列名: {list(df.columns)}")

# 显示前5行
print(f"\n前5行数据:")
print(df.head())

# 查找包含"应付"的数据
for col in df.columns:
    if '科目' in str(col) or '名称' in str(col):
        try:
            应付数据 = df[df[col].astype(str).str.contains('应付', na=False)]
            if not 应付数据.empty:
                print(f"\n使用列 '{col}' 筛选的应付数据 (前10行):")
                print(应付数据.head(10))
                break
        except:
            pass
