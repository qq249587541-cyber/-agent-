# -*- coding: utf-8 -*-
"""分析数据结构和模拟测试"""
from pathlib import Path
import pandas as pd

# 路径配置
base_path = Path('C:/Users/skyline/Desktop/讯汇数据库')

# 1. 查找清洗后的余额表
balance_files = list(base_path.rglob('清洗后_*.xlsx'))
print(f"找到 {len(balance_files)} 个清洗后余额表文件")

if balance_files:
    # 读取埃克威的余额表
    aikawei_file = [f for f in balance_files if '埃克威' in f.name][0]
    print(f"\n=== 读取: {aikawei_file.name} ===")
    
    df_balance = pd.read_excel(aikawei_file)
    cols = df_balance.columns.tolist()
    print(f"列名: {cols}")
    
    # 查找包含"应付"的数据（第2列是科目名称）
    科目名称列 = cols[2]  # 报表科目名称
    账户代码2列 = cols[4]  # 账户代码2
    账户名称列 = cols[5]  # 账户名称
    
    print(f"\n科目名称列: {科目名称列}")
    print(f"账户代码2列: {账户代码2列}")
    print(f"账户名称列: {账户名称列}")
    
    # 查看前几行数据
    print(f"\n=== 前10行数据 ===")
    print(df_balance[[cols[2], cols[4], cols[5]]].head(10))
    
    # 筛选包含"应付"的行
    应付数据 = df_balance[df_balance[科目名称列].astype(str).str.contains('应付', na=False)]
    print(f"\n=== 应付账款相关数据（前5行）===")
    print(应付数据[[cols[2], cols[4], cols[5]]].head())
    
    # 展示款项性质提取逻辑
    print(f"\n=== 款项性质提取示例 ===")
    for idx, row in 应付数据.head(3).iterrows():
        科目名称 = row[科目名称列]
        # 提取"应付账款-XXX"中的XXX作为款项性质
        if '-' in str(科目名称):
            款项性质 = str(科目名称).split('-', 1)[1]  # 取"-"后面的部分
        else:
            款项性质 = str(科目名称).replace('应付账款', '').strip()
        print(f"科目: {科目名称} -> 款项性质: {款项性质}")

print("\n" + "="*60)
print("模拟测试：款项性质匹配逻辑")
print("="*60)

# 模拟底稿数据
print("\n【假设】底稿中写入的应付账款数据：")
模拟底稿数据 = [
    {'序号': 1, '账户名称': '上海XX电气设备有限公司', '账户代码2': 'FY031006'},
    {'序号': 2, '账户名称': '南京XX科技有限公司', '账户代码2': 'WJ021015'},
]

for row in 模拟底稿数据:
    print(f"  {row['序号']}. {row['账户名称']} ({row['账户代码2']})")

print("\n【匹配逻辑】根据账户代码2查找对应的科目名称，提取款项性质：")
print("  FY031006 -> 应付账款-工程调试费 -> 款项性质: 工程调试费")
print("  WJ021015 -> 应付账款-物资采购 -> 款项性质: 物资采购")

print("\n" + "="*60)
print("关联方匹配逻辑")
print("="*60)
print("\n【假设】关联方清单：")
关联方清单 = [
    {'单位名称': '上海XX电气设备有限公司', '关联方性质': '子公司'},
    {'单位名称': '北京YY科技有限公司', '关联方性质': '母公司'},
]
for row in 关联方清单:
    print(f"  {row['单位名称']}: {row['关联方性质']}")

print("\n【匹配结果】底稿账户名称与关联方清单匹配：")
print("  上海XX电气设备有限公司 -> 匹配成功 -> 关联方: 子公司")
print("  南京XX科技有限公司 -> 未匹配 -> 关联方: （空）")
