# -*- coding: utf-8 -*-
"""检查埃克威的数据筛选结果"""
from pathlib import Path
import pandas as pd
import sys
sys.path.insert(0, str(Path(__file__).parent))
from financial_toolkit import FinancialToolkit

# 创建应用实例（不启动GUI）
app = FinancialToolkit()
app.config = {
    'balance_sheet_path': 'C:/Users/skyline/Desktop/讯汇数据库/清洗后余额表',
    'archive_folder': 'C:/Users/skyline/Desktop/讯汇数据库/底稿'
}

# 加载余额表
balance_sheet_path = Path('C:/Users/skyline/Desktop/讯汇数据库/清洗后余额表')
files = list(balance_sheet_path.glob('清洗后_*.xlsx'))
print(f"找到 {len(files)} 个清洗后文件")

# 读取埃克威的数据
aikawei_file = None
for f in files:
    if '埃克威' in f.name:
        aikawei_file = f
        break

if aikawei_file:
    print(f"埃克威文件: {aikawei_file.name}")
    df = pd.read_excel(aikawei_file)
    print(f"总行数: {len(df)}")
    print(f"列名: {df.columns.tolist()}")
    
    # 筛选应付账款
    subject_keywords = ['应付', '应付款', '应付账款']
    mask = df['科目名称'].astype(str).apply(
        lambda x: any(kw in x for kw in subject_keywords)
    )
    filtered = df[mask]
    print(f"\\n应付账款筛选结果: {len(filtered)} 行")
    
    if len(filtered) > 0:
        print(f"筛选后列名: {filtered.columns.tolist()}")
        print(f"前3行数据:")
        print(filtered.head(3))
        
        # 检查数据类型
        print(f"\\n数据类型:")
        for col in ['账户名称', '账户代码2', '期初余额', '借方金额', '贷方金额', '期末余额']:
            if col in filtered.columns:
                print(f"  {col}: {filtered[col].dtype}")
