# -*- coding: utf-8 -*-
"""
测试关联方匹配功能
"""
from pathlib import Path
import pandas as pd
from related_party_matcher import RelatedPartyMatcher

# 创建测试用的关联方清单
test_dir = Path("C:/Users/skyline/Desktop/讯汇数据库/测试")
test_dir.mkdir(exist_ok=True)

# 创建测试关联方清单
related_party_data = {
    '单位名称': ['上海XX电气设备有限公司', '北京YY科技有限公司', '集团ZZ控股公司'],
    '关联方性质': ['子公司', '母公司', '实际控制人']
}
df_related = pd.DataFrame(related_party_data)
related_file = test_dir / "关联方清单测试.xlsx"
df_related.to_excel(related_file, index=False)
print(f"创建测试关联方清单: {related_file}")

# 测试底稿文件（使用埃克威的底稿）
archive_file = Path("C:/Users/skyline/Desktop/讯汇数据库/底稿/江苏埃克威电气有限公司/2025-3-江苏埃克威-F5-应付账款.xlsx")

if archive_file.exists():
    print(f"\n测试底稿: {archive_file.name}")
    
    # 创建匹配器
    matcher = RelatedPartyMatcher(related_file)
    
    # 测试匹配
    result = matcher.match_archive(archive_file)
    
    print(f"\n匹配结果: {'成功' if result else '失败'}")
    
    # 验证写入结果
    if result:
        from openpyxl import load_workbook
        wb = load_workbook(archive_file, read_only=True)
        ws = wb.active
        
        # 查找表头和关联方列
        header_row = 9
        related_col = None
        for col in range(1, ws.max_column + 1):
            val = ws.cell(header_row, col).value
            if val and '关联方' in str(val):
                related_col = col
                break
        
        if related_col:
            print(f"\n关联方列: 第{related_col}列")
            print("\n前10行关联方数据:")
            for row in range(header_row + 1, min(header_row + 11, ws.max_row + 1)):
                account = ws.cell(row, 2).value
                related = ws.cell(row, related_col).value
                print(f"  {account}: {related}")
        
        wb.close()
else:
    print(f"底稿文件不存在: {archive_file}")
