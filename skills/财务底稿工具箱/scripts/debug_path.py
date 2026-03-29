# -*- coding: utf-8 -*-
from pathlib import Path
import os

# 尝试多种路径编码
paths_to_try = [
    "C:/Users/skyline/Desktop/讯汇数据库/科目余额表/一级科目汇总",
    "C:\\Users\\skyline\\Desktop\\讯汇数据库\\科目余额表\\一级科目汇总",
    Path("C:/Users/skyline/Desktop/讯汇数据库/科目余额表/一级科目汇总"),
]

for p in paths_to_try:
    path = Path(p) if not isinstance(p, Path) else p
    print(f"路径: {path}")
    print(f"  exists: {path.exists()}")
    print(f"  is_dir: {path.is_dir() if path.exists() else 'N/A'}")
    print()

# 直接列出讯汇数据库下的文件夹
base = Path("C:/Users/skyline/Desktop/讯汇数据库")
print(f"\n讯汇数据库文件夹内容:")
if base.exists():
    for item in base.iterdir():
        if item.is_dir():
            print(f"  [D] {item.name}")
            # 列出子文件夹
            for sub in item.iterdir():
                if sub.is_dir():
                    print(f"      [D] {sub.name}")
