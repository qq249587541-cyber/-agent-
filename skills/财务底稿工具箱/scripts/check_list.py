# -*- coding: utf-8 -*-
from pathlib import Path
import pandas as pd

folder = Path('C:/Users/skyline/Desktop/讯汇数据库/底稿')
files = list(folder.glob('搬运清单_*.xlsx'))
if files:
    latest = max(files, key=lambda p: p.stat().st_mtime)
    df = pd.read_excel(latest)
    
    print(f"列名: {df.columns.tolist()}")
    print(f"记录数: {len(df)}")
    print()
    
    for idx, row in df.iterrows():
        print(f"[{idx}] {row.iloc[0]} | {row.iloc[2]} | {row.iloc[4]} | 记录:{row.iloc[3]}")
