# -*- coding: utf-8 -*-
"""
运行增强版数据搬运 - 实际处理埃克威底稿
"""
from pathlib import Path
import pandas as pd
from enhanced_transfer import EnhancedDataTransfer

# 路径配置
base_path = Path("C:/Users/skyline/Desktop/讯汇数据库")
balance_folder = base_path / "科目余额表" / "一级科目汇总"
archive_file = base_path / "底稿" / "江苏埃克威电气有限公司" / "2025-3-江苏埃克威-F5-应付账款.xlsx"

print(f"余额表文件夹: {balance_folder}")
print(f"余额表存在: {balance_folder.exists()}")
print(f"底稿文件: {archive_file}")
print(f"底稿存在: {archive_file.exists()}")

if not balance_folder.exists():
    print("错误: 余额表文件夹不存在")
    exit(1)

if not archive_file.exists():
    print("错误: 底稿文件不存在")
    exit(1)

# 列出余额表文件
balance_files = list(balance_folder.glob("清洗后_*.xlsx"))
print(f"\n余额表文件数量: {len(balance_files)}")
for f in balance_files[:3]:
    print(f"  - {f.name}")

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
    
    # 显示表头
    print("\n表头内容:")
    for col in range(1, min(15, ws.max_column + 1)):
        val = ws.cell(header_row, col).value
        if val:
            print(f"  列{col}: {val}")
    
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
            print(f"  行{row}: {account} | 代码2:{code2} | 款项性质:{nature}")
    else:
        print("未找到'款项性质'列")
    
    wb.close()
