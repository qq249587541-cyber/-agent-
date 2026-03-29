# -*- coding: utf-8 -*-
"""验证写入结果"""
from pathlib import Path
from openpyxl import load_workbook

archive_file = Path("C:/Users/skyline/Desktop/讯汇数据库/底稿/江苏埃克威电气有限公司/2025-3-江苏埃克威-F5-应付账款.xlsx")

wb = load_workbook(archive_file, read_only=True)
ws = wb.active

# 查找表头行
header_row = 9
for row in range(1, 15):
    for col in range(1, 15):
        if ws.cell(row, col).value == '账户名称':
            header_row = row
            break

print(f"表头行: 第{header_row}行\n")

# 查找款项性质列
nature_col = None
for col in range(1, ws.max_column + 1):
    val = ws.cell(header_row, col).value
    if val and '款项性质' in str(val):
        nature_col = col
        break

# 显示表头
print("表头内容:")
for col in range(1, min(12, ws.max_column + 1)):
    val = ws.cell(header_row, col).value
    if val:
        print(f"  列{col}: {val}")

print(f"\n前10行数据（含款项性质）:")
print("-" * 100)
print(f"{'序号':<6}{'账户名称':<30}{'账户代码2':<15}{'款项性质':<30}")
print("-" * 100)

for row in range(header_row + 1, min(header_row + 11, ws.max_row + 1)):
    seq = ws.cell(row, 1).value or ""
    account = ws.cell(row, 2).value or ""
    code2 = ws.cell(row, 3).value or ""
    nature = ws.cell(row, nature_col).value if nature_col else ""
    
    print(f"{str(seq):<6}{str(account):<30}{str(code2):<15}{str(nature):<30}")

wb.close()
print("\n验证完成!")
