# -*- coding: utf-8 -*-
"""测试多公司账龄分析"""
from pathlib import Path
import sys
sys.path.insert(0, str(Path(__file__).parent))
from aging_analyzer import AgingAnalyzerEngine

folder = Path('C:/Users/skyline/Desktop/讯汇数据库/底稿')
print(f'扫描文件夹: {folder}')

# 初始化引擎
engine = AgingAnalyzerEngine()

# 扫描文件
sources = engine.scan_and_pair_files(folder)

print(f'\n找到 {len(sources)} 个科目数据源:')
for unique_key, source in sources.items():
    print(f'  {unique_key}:')
    print(f'    公司: {source.company_name}')
    print(f'    科目: {source.subject_name}')
    print(f'    文件: {source.file_path.name}')
    print(f'    本年: {source.current_year_sheet}')
    print(f'    上年: {source.last_year_sheet}')
    print()

# 测试处理一个
if sources:
    first_key = list(sources.keys())[0]
    print(f'测试处理第一个: {first_key}')
    source = sources[first_key]
    # success = engine.process_single_subject(source)
    # print(f'结果: {success}')
