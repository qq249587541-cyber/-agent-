# -*- coding: utf-8 -*-
"""测试埃克威底稿写入"""
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
import shutil

# 路径
folder = Path('C:/Users/skyline/Desktop/讯汇数据库/底稿/江苏埃克威电气有限公司')
archive_path = folder / '2025-3-江苏埃克威-F5-应付账款.xlsx'

# 创建测试数据
test_data = pd.DataFrame([
    {'账户名称': '测试供应商1', '账户代码2': '001', '期初余额': 1000, '借方金额': 500, '贷方金额': 200, '期末余额': 1300},
    {'账户名称': '测试供应商2', '账户代码2': '002', '期初余额': 2000, '借方金额': 0, '贷方金额': 500, '期末余额': 1500},
])

print(f"Test file: {archive_path.name}")
print(f"Test data: {len(test_data)} rows")
print()

try:
    # 步骤1: 备份
    backup_path = archive_path.with_suffix('.xlsx.bak')
    if not backup_path.exists():
        shutil.copy2(archive_path, backup_path)
        print("Backup done")
    
    # 步骤2: 读取工作表
    wb_read = load_workbook(archive_path, read_only=True, data_only=True)
    sheet_names = wb_read.sheetnames
    wb_read.close()
    
    # 步骤3: 查找目标工作表
    target = None
    for name in sheet_names:
        if '本年' in name and '明细' in name:
            target = name
            break
    print(f"Target sheet: {target}")
    
    # 步骤4: 检测表头
    df_preview = pd.read_excel(archive_path, sheet_name=target, header=None, nrows=20)
    
    HEADER_KEYWORDS = {
        'seq_col': ['序号', 'No', '编号', '行号'],
        'account_col': ['账户名称', '往来单位', '客户名称', '供应商', '单位名称'],
        'account_code2_col': ['账户代码2', '科目代码2', '辅助核算代码'],
        'opening_balance_col': ['期初余额', '期初数', '年初余额'],
        'debit_amount_col': ['借方金额', '借方发生额', '借方', '本期增加', '借方余额'],
        'credit_amount_col': ['贷方金额', '贷方发生额', '贷方', '本期减少', '贷方余额'],
        'closing_balance_col': ['期末余额', '期末数', '年末余额']
    }
    
    core_columns = ['account_col', 'closing_balance_col']
    header_row = None
    col_mapping = None
    
    for row_idx in range(min(15, len(df_preview))):
        row_values = df_preview.iloc[row_idx].astype(str).str.strip().str.replace(' ', '').str.replace('\n', '')
        found_cols = {}
        
        for col_key, keywords in HEADER_KEYWORDS.items():
            for col_idx, val in enumerate(row_values, 1):
                if any(kw in val for kw in keywords):
                    found_cols[col_key] = col_idx
                    break
        
        if all(col in found_cols for col in core_columns):
            header_row = row_idx
            col_mapping = found_cols
            break
    
    print(f"Header row: {header_row}, mapping: {col_mapping}")
    
    # 步骤5: 加载并写入
    start_row = header_row + 2
    print(f"Writing from row {start_row}...")
    
    wb = load_workbook(archive_path, data_only=False)
    ws = wb[target]
    
    for idx, row in test_data.iterrows():
        target_row = start_row + idx
        
        if 'seq_col' in col_mapping:
            ws.cell(row=target_row, column=col_mapping['seq_col']).value = idx + 1
        if 'account_col' in col_mapping:
            ws.cell(row=target_row, column=col_mapping['account_col']).value = row['账户名称']
        if 'account_code2_col' in col_mapping:
            ws.cell(row=target_row, column=col_mapping['account_code2_col']).value = row['账户代码2']
        if 'opening_balance_col' in col_mapping:
            ws.cell(row=target_row, column=col_mapping['opening_balance_col']).value = row['期初余额']
        if 'debit_amount_col' in col_mapping:
            ws.cell(row=target_row, column=col_mapping['debit_amount_col']).value = row['借方金额']
        if 'credit_amount_col' in col_mapping:
            ws.cell(row=target_row, column=col_mapping['credit_amount_col']).value = row['贷方金额']
        if 'closing_balance_col' in col_mapping:
            ws.cell(row=target_row, column=col_mapping['closing_balance_col']).value = row['期末余额']
    
    print(f"Write done: {len(test_data)} rows")
    
    # 步骤6: 保存
    wb.save(archive_path)
    wb.close()
    print("Save success!")
    
except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    print(traceback.format_exc())
