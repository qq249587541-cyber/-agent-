# -*- coding: utf-8 -*-
"""测试账龄分档"""
from pathlib import Path
import sys
sys.path.insert(0, str(Path(__file__).parent))
from aging_analyzer import AgingAnalyzerEngine, INTERCOURSE_SUBJECTS

print("=== 科目账龄分档配置 ===")
for subject_name, config in INTERCOURSE_SUBJECTS.items():
    category = config['category'].value
    aging_4grade = config.get('aging_4grade', True)
    
    if aging_4grade:
        grade_str = "4档（1年以内、1-2年、2-3年、3年以上）"
    else:
        grade_str = "6档（1年以内、1-2年、2-3年、3-4年、4-5年、5年以上）"
    
    print(f"{subject_name}: {category} -> {grade_str}")

print()
print("=== 测试识别 ===")
engine = AgingAnalyzerEngine()

test_files = [
    "2025-3-江苏埃克威-F5-应付账款.xlsx",
    "2025-3-江苏埃克威-Z6-预付账款.xlsx",
    "2025-1-讯汇科技-F5-应付账款.xlsx",
    "2025-1-讯汇科技-Z6-预付账款.xlsx",
]

for filename in test_files:
    result = engine.recognize_subject(filename)
    if result:
        subject, category, aging_4grade = result
        grade = "4档" if aging_4grade else "6档"
        print(f"{filename}: {subject} ({category}) -> {grade}")
