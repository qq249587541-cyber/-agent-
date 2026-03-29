# -*- coding: utf-8 -*-
"""调试埃克威底稿写入问题"""
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook

# 路径
folder = Path('C:/Users/skyline/Desktop/讯汇数据库/底稿/江苏埃克威电气有限公司')
archive_path = folder / '2025-3-江苏埃克威-F5-应付账款.xlsx'

print(f"底稿路径: {archive_path}")
print(f"文件存在: {archive_path.exists()}")
print()

# 模拟 _write_to_archive 流程
print("=== 步骤1: 读取工作表列表 ===")
wb_read = load_workbook(archive_path, read_only=True, data_only=True)
sheet_names = wb_read.sheetnames
print(f"工作表数量: {len(sheet_names)}")
print(f"工作表列表: {sheet_names[:5]}...")
wb_read.close()

print()
print("=== 步骤2: 查找目标工作表 ===")
# 模拟 _find_detail_sheet
target = None
for name in sheet_names:
    if '本年' in name and '明细' in name:
        target = name
        break
print(f"目标工作表: {target}")

print()
print("=== 步骤3: 读取并检测表头 ===")
df_preview = pd.read_excel(archive_path, sheet_name=target, header=None, nrows=20)
print(f"预览数据形状: {df_preview.shape}")

# 模拟 _detect_header_row_in_df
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

print(f"检测到表头行: {header_row} (0-based) = 第{header_row + 1}行(1-based)")
print(f"列映射: {col_mapping}")

print()
print("=== 步骤4: 测试加载工作簿 ===")
try:
    wb = load_workbook(archive_path, data_only=False)
    ws = wb[target]
    print(f"成功加载工作簿，工作表: {ws.title}")
    print(f"工作表尺寸: {ws.max_row} 行 x {ws.max_column} 列")
    wb.close()
    print("工作簿关闭成功")
except Exception as e:
    print(f"加载失败: {e}")

print()
print("=== 检查是否有临时文件冲突 ===")
temp_files = list(folder.glob('~$*.xlsx'))
print(f"临时文件数量: {len(temp_files)}")
for f in temp_files:
    print(f"  - {f.name}")
