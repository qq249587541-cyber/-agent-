# -*- coding: utf-8 -*-
"""
测试步骤3修复：工作表匹配和关联方匹配
"""
import pandas as pd
from pathlib import Path
from openpyxl import load_workbook

def test_sheet_matching():
    """测试工作表名称匹配"""
    print("=== 测试工作表名称匹配 ===")
    
    def has_bennian(sheet_name):
        return '\u672c\u5e74' in sheet_name  # 本年
    
    def has_shangnian(sheet_name):
        return '\u4e0a\u5e74' in sheet_name  # 上年
    
    def has_mingxi(sheet_name):
        return '\u660e\u7ec6' in sheet_name  # 明细
    
    # 测试数据
    archive_file = Path(r'C:\Users\skyline\Desktop\讯汇数据库\底稿\江苏埃克威电气有限公司\2025-3-江苏埃克威-Z6-预付账款.xlsx')
    
    if not archive_file.exists():
        print(f"文件不存在: {archive_file}")
        return
    
    wb = load_workbook(archive_file, data_only=False, read_only=True)
    print(f"工作表列表:")
    
    for sheet_name in wb.sheetnames:
        is_bennian = has_bennian(sheet_name)
        is_shangnian = has_shangnian(sheet_name)
        is_mingxi = has_mingxi(sheet_name)
        is_current = is_bennian and not is_shangnian
        
        marker = " <-- 本年表" if is_current else ""
        print(f"  - {repr(sheet_name)}: 本年={is_bennian}, 上年={is_shangnian}, 明细={is_mingxi}{marker}")
    
    wb.close()
    print()

def test_balance_sheet_loading():
    """测试余额表加载"""
    print("=== 测试余额表加载 ===")
    
    balance_folder = Path(r'C:\Users\skyline\Desktop\讯汇数据库\科目余额表\一级科目余额表 - 测试')
    
    if not balance_folder.exists():
        print(f"文件夹不存在: {balance_folder}")
        return
    
    for f in balance_folder.glob('清洗后_*.xlsx'):
        print(f"\n文件: {f.name}")
        try:
            df = pd.read_excel(f, header=0)
            print(f"  行数: {len(df)}")
            print(f"  列名:")
            for i, col in enumerate(df.columns):
                print(f"    {i}: {repr(col)}")
        except Exception as e:
            print(f"  错误: {e}")
    
    print()

def test_related_party_keywords():
    """测试关联方关键字匹配"""
    print("=== 测试Unicode关键字 ===")
    
    keywords = {
        '账户名称': '\u8d26\u6237\u540d\u79f0',
        '客户名称': '\u5ba2\u6237\u540d\u79f0',
        '单位名称': '\u5355\u4f4d\u540d\u79f0',
        '关联方': '\u5173\u8054\u65b9',
        '性质': '\u6027\u8d28',
        '本年': '\u672c\u5e74',
        '上年': '\u4e0a\u5e74',
        '明细': '\u660e\u7ec6',
    }
    
    for name, code in keywords.items():
        print(f"  {name} = {repr(code)}")
    
    print()

if __name__ == '__main__':
    test_related_party_keywords()
    test_sheet_matching()
    test_balance_sheet_loading()
    print("测试完成!")
