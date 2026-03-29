# -*- coding: utf-8 -*-
"""
运行增强版数据搬运 - 使用正确的路径
"""
from pathlib import Path
import pandas as pd
from enhanced_transfer import EnhancedDataTransfer

# 基础路径
base_path = Path("C:/Users/skyline/Desktop/讯汇数据库")

# 自动查找余额表文件夹（遍历底稿父目录）
balance_folder = None
for folder in base_path.rglob("*"):
    if folder.is_dir() and "科目" in folder.name:
        for sub in folder.iterdir():
            if sub.is_dir():
                # 检查是否包含清洗后文件
                files = list(sub.glob("清洗后_*.xlsx"))
                if files:
                    balance_folder = sub
                    print(f"找到余额表文件夹: {sub}")
                    break
    if balance_folder:
        break

if balance_folder is None:
    print("错误: 未找到余额表文件夹")
    exit(1)

# 埃克威底稿路径
for folder in (base_path / "底稿").iterdir():
    if "埃克威" in folder.name:
        archive_folder = folder
        break

archive_file = archive_folder / "2025-3-江苏埃克威-F5-应付账款.xlsx"

print(f"余额表文件夹: {balance_folder}")
print(f"底稿文件: {archive_file}")
print(f"底稿存在: {archive_file.exists()}")

# 关联方清单路径（可选）
related_party_file = None

# 创建增强器并运行
print("\n" + "="*60)
print("开始处理...")
print("="*60)

transfer = EnhancedDataTransfer(balance_folder, related_party_file)

result = transfer.enhance_archive(
    archive_path=archive_file,
    company_name="江苏埃克威电气有限公司",
    data=pd.DataFrame()
)

print(f"\n{'='*60}")
print(f"处理结果: {'成功' if result else '失败'}")
print(f"{'='*60}")

# 验证结果
if result:
    print("\n验证写入结果...")
    from openpyxl import load_workbook
    wb = load_workbook(archive_file, read_only=True)
    ws = wb.active
    
    # 查找表头
    header_row = 9
    for row in range(1, 15):
        for col in range(1, 15):
            if ws.cell(row, col).value == '账户名称':
                header_row = row
                break
    
    print(f"表头行: 第{header_row}行")
    
    # 查找款项性质列
    nature_col = None
    for col in range(1, ws.max_column + 1):
        val = ws.cell(header_row, col).value
        if val and '款项性质' in str(val):
            nature_col = col
            break
    
    if nature_col:
        print(f"\n找到'款项性质'列: 第{nature_col}列")
        print("\n前5行数据示例:")
        for row in range(header_row + 1, min(header_row + 6, ws.max_row + 1)):
            account = ws.cell(row, 2).value
            code2 = ws.cell(row, 3).value
            nature = ws.cell(row, nature_col).value
            print(f"  {account} | {code2} | {nature}")
    
    wb.close()
