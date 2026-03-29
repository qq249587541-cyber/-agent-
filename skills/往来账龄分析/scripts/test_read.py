# -*- coding: utf-8 -*-
"""测试账龄分析读取埃克威底稿"""
from pathlib import Path
import sys
sys.path.insert(0, str(Path(__file__).parent))
from aging_analyzer import AgingAnalyzerEngine

folder = Path('C:/Users/skyline/Desktop/讯汇数据库/底稿')
print(f'扫描文件夹: {folder}')
print(f'存在: {folder.exists()}')
print()

# 初始化引擎
engine = AgingAnalyzerEngine()

# 扫描文件
sources = engine.scan_and_pair_files(folder)

print()
print(f'找到 {len(sources)} 个科目数据源:')
for subject, source in sources.items():
    print(f'  科目: {subject}')
    print(f'    文件: {source.file_path.name}')
    print(f'    本年工作表: {source.current_year_sheet}')
    print(f'    上年工作表: {source.last_year_sheet}')
    print(f'    类型: {source.category}')
    print()

# 检查埃克威具体文件
aikawei_file = Path('C:/Users/skyline/Desktop/讯汇数据库/底稿/江苏埃克威电气有限公司/2025-3-江苏埃克威-F5-应付账款.xlsx')
if aikawei_file.exists():
    print(f'埃克威文件存在: {aikawei_file.name}')
    
    # 尝试识别科目
    subject_info = engine.recognize_subject(aikawei_file.name)
    print(f'  科目识别结果: {subject_info}')
    
    # 读取工作表
    import pandas as pd
    xl = pd.ExcelFile(aikawei_file)
    print(f'  工作表列表: {xl.sheet_names}')
    
    # 检查本年/上年匹配
    for sheet in xl.sheet_names:
        is_curr = engine.is_current_year_sheet(sheet)
        is_last = engine.is_last_year_sheet(sheet)
        if is_curr or is_last:
            print(f'    {sheet}: 本年={is_curr}, 上年={is_last}')
