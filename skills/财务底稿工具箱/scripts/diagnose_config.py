# -*- coding: utf-8 -*-
"""
诊断配置表读取问题
"""
import sys
sys.path.insert(0, r'C:\Users\skyline\Desktop\练习\.agents\skills\报表取数与核对\scripts')

import pandas as pd
from pathlib import Path
from report_extractor import parse_cell_reference, ReportExtractor

# 配置表路径
config_file = r'C:\Users\skyline\Desktop\讯汇数据库\基础取数原则表.xlsx'

print("=" * 70)
print("配置表诊断")
print("=" * 70)

# 1. 检查文件是否存在
config_path = Path(config_file)
print(f"\n1. 配置文件存在性检查")
print(f"   路径: {config_path}")
print(f"   存在: {config_path.exists()}")

if not config_path.exists():
    print("   错误: 配置文件不存在!")
    exit(1)

# 2. 查看所有工作表
print(f"\n2. 工作表列表")
xl = pd.ExcelFile(config_path)
print(f"   工作表: {xl.sheet_names}")

# 3. 读取基础取数原则表
print(f"\n3. 读取 '基础取数原则表' 工作表")
try:
    df = pd.read_excel(config_path, sheet_name='基础取数原则表', header=0)
    print(f"   形状: {df.shape}")
    print(f"   列名: {list(df.columns)}")
    print(f"\n   前3行数据:")
    print(df.head(3).to_string())
except Exception as e:
    print(f"   错误: {e}")
    exit(1)

# 4. 逐行解析配置
print(f"\n4. 逐行配置解析")
print("-" * 70)

for idx, row in df.iterrows():
    print(f"\n   第 {idx+2} 行:")
    try:
        # 打印原始值
        print(f"      路径信息: {row.get('路径信息', 'N/A')}")
        print(f"      报表名称: {row.get('报表名称', 'N/A')}")
        print(f"      工作表名: {row.get('报表工作表名称', 'N/A')}")
        print(f"      公司全称: {row.get('公司全称', 'N/A')}")
        print(f"      科目开始: {row.get('报表科目开始位置', 'N/A')}")
        print(f"      科目结束: {row.get('报表科目结束位置', 'N/A')}")
        print(f"      金额开始: {row.get('报表科目金额开始位置', 'N/A')}")
        print(f"      金额结束: {row.get('报表科目金额结束位置', 'N/A')}")
        
        # 解析单元格引用
        start_row, subject_col = parse_cell_reference(row['报表科目开始位置'])
        end_row, _ = parse_cell_reference(row['报表科目结束位置'])
        _, start_col = parse_cell_reference(row['报表科目金额开始位置'])
        _, end_col = parse_cell_reference(row['报表科目金额结束位置'])
        
        print(f"      解析结果: 行{start_row}-{end_row}, 科目列{subject_col}, 金额列{start_col}-{end_col}")
        
        # 检查文件是否存在
        report_folder = Path(str(row['路径信息']).strip())
        report_name = str(row['报表名称']).strip()
        file_path = report_folder / report_name
        
        print(f"      完整路径: {file_path}")
        print(f"      文件存在: {file_path.exists()}")
        
        if not file_path.exists():
            # 尝试查找文件
            print(f"      尝试在 {report_folder} 中查找 {report_name}...")
            if report_folder.exists():
                files = list(report_folder.glob('*.xlsx')) + list(report_folder.glob('*.xls'))
                print(f"      找到 {len(files)} 个Excel文件:")
                for f in files[:5]:  # 只显示前5个
                    print(f"         - {f.name}")
            else:
                print(f"      错误: 报表文件夹不存在!")
        
    except Exception as e:
        print(f"      解析错误: {e}")

# 5. 测试完整提取
print(f"\n5. 测试完整提取流程")
print("-" * 70)
extractor = ReportExtractor()
try:
    configs = extractor.read_base_config(config_path)
    print(f"   成功读取 {len(configs)} 条配置")
    
    for config in configs:
        print(f"\n   公司: {config.company_name}")
        print(f"      文件: {config.report_folder / config.report_name}")
        print(f"      工作表: {config.sheet_name}")
        print(f"      行范围: {config.start_row}-{config.end_row}")
        print(f"      科目列: {config.subject_col}")
        print(f"      金额列: {config.start_col}-{config.end_col}")
        
        # 尝试提取
        df = extractor.extract_report_data(config)
        if df is not None and not df.empty:
            print(f"      提取成功: {len(df)} 条记录")
        else:
            print(f"      提取失败或为空")
            
except Exception as e:
    print(f"   错误: {e}")
    import traceback
    traceback.print_exc()

print("\n" + "=" * 70)
print("诊断完成")
print("=" * 70)
