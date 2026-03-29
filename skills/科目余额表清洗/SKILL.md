---
name: 科目余额表清洗
description: 财务科目余额表标准化清洗工具。用于将原始科目余额表转换为标准格式，包括列名规范化、提取报表科目编码（前4位）、对照表匹配、手动修复未匹配项、一级科目汇总、财务报表对比等功能。适用于财务审计、报表整合、数据分析场景。当Kimi需要处理科目余额表Excel文件时使用此技能。
---

# 科目余额表清洗 Skill

## 功能概述

本Skill提供科目余额表的标准化清洗流程，将各来源格式不一的科目余额表转换为统一标准格式，便于后续匹配、汇总和分析。

**核心特性：**
- ✅ **暴力列名标准化**：基于索引位置修改，不依赖原列名
- ✅ **报表科目编码提取**：自动提取前4位编码
- ✅ **对照表匹配**：自动匹配报表科目名称和取数来源
- ✅ **手动修复未匹配**：弹窗让用户输入未匹配科目信息
- ✅ **一级科目汇总**：按取数来源智能汇总
- ✅ **财务报表对比**：与报表数据对比，标记差异
- ✅ **完整GUI界面**：可视化操作流程

## 核心流程

```
读取原始科目余额表
    ↓
暴力修改列名（索引定位）
    ↓
插入财务报表科目编码（前4位）
    ↓
插入报表科目名称列
    ↓
匹配对照表填充名称和取数来源
    ↓
检查未匹配项 → 弹窗手动修复
    ↓
添加公司名称列
    ↓
保存清洗后文件
    ↓
一级科目汇总
    ↓
（可选）对比财务报表
```

## 使用方式

### 方式1：GUI图形界面（推荐）

```python
from scripts.balance_cleaner import run_cleaning_gui

# 启动图形界面
run_cleaning_gui()
```

GUI操作步骤：
1. 点击"1. 选择余额表文件夹"
2. 点击"2. 选择对照表"
3. （可选）点击"3. 选择财务报表"
4. 点击"开始清洗"
5. 如有未匹配科目，逐个输入报表科目名称和取数来源
6. 查看处理结果和对比报告

### 方式2：使用封装函数（完整流程）

```python
from pathlib import Path
from scripts.balance_cleaner import clean_balance_sheet

# 读取对照表
import pandas as pd
mapping_df = pd.read_excel("对照表.xlsx")

# 清洗单个文件（auto_fix=True启用弹窗修复）
df, updated_mapping = clean_balance_sheet(
    file_path="科目余额表.xlsx",
    mapping_df=mapping_df,
    company_name="公司名称",
    output_dir="./output",
    auto_fix=True  # 启用弹窗修复未匹配项
)

# updated_mapping 是用户修复后的新对照表
if updated_mapping is not None:
    print(f"新增 {len(updated_mapping) - len(mapping_df)} 个科目映射")
```

### 方式3：批量处理文件夹

```python
from pathlib import Path
import pandas as pd
from scripts.balance_cleaner import process_balance_folder, group_by_subject

# 读取对照表
mapping_df = pd.read_excel("对照表.xlsx")

# 批量处理（启用弹窗修复）
result_df, output_dir = process_balance_folder(
    folder_path="./原始余额表/",
    mapping_df=mapping_df,
    auto_fix=True  # 启用弹窗修复
)

# 一级科目汇总
summary_df = group_by_subject(result_df)
summary_df.to_excel(output_dir / "汇总结果.xlsx", index=False)
```

### 方式4：财务报表对比

```python
import pandas as pd
from scripts.balance_cleaner import (
    group_by_subject,
    compare_with_report,
    save_comparison_report
)

# 汇总科目余额表
balance_df = group_by_subject(cleaned_df)

# 读取财务报表
report_df = pd.read_excel("财务报表.xlsx")

# 对比
compare_df = compare_with_report(balance_df, report_df)

# 保存对比报告（带差异高亮）
save_comparison_report(compare_df, "对比结果.xlsx")
```

### 方式5：分步调用函数

```python
from scripts.balance_cleaner import (
    read_balance_sheet,
    standardize_columns,
    extract_financial_report_code,
    match_mapping_table,
    manual_fix_mapping,
    add_company_name_column
)
import pandas as pd

# 1. 读取
df = read_balance_sheet("科目余额表.xlsx")

# 2. 标准化列名
df = standardize_columns(df)

# 3. 提取报表科目编码
df = extract_financial_report_code(df)

# 4. 添加报表科目名称列
df = add_report_subject_name_column(df)

# 5. 匹配对照表
mapping_df = pd.read_excel("对照表.xlsx")
df = match_mapping_table(df, mapping_df)

# 6. 手动修复未匹配项
unmatched_codes = df[df['报表科目名称'].isna()]['财务报表科目编码'].unique().tolist()
if unmatched_codes:
    updated_mapping = manual_fix_mapping(unmatched_codes, mapping_df)
    # 使用新对照表重新匹配...

# 7. 添加公司名称
df = add_company_name_column(df, "公司名称")
```

## 列名标准化规则

| 原始位置 | 标准化后列名 | 说明 |
|---------|------------|------|
| 索引0 | 科目编码 | 账户代码/科目代码 |
| 索引4 | 期初余额 | 金额 |
| 索引5 | 借方金额 | 借方发生额 |
| 索引6 | 贷方金额 | 贷方发生额 |
| 索引8 | 期末余额 | 金额.1 |

## 关键配置参数

```python
# 列名映射配置
COLUMN_MAPPINGS = {
    'subject_code_col': '科目编码',      # A列，原账户代码
    'opening_balance_col': '期初余额',   # E列
    'debit_amount_col': '借方金额',      # F列
    'credit_amount_col': '贷方金额',     # G列
    'closing_balance_col': '期末余额',   # I列
}

# 报表科目编码提取规则
EXTRACT_RULES = {
    'method': 'first_n_digits',
    'digits': 4,
    'source_col': '科目编码',
    'target_col': '财务报表科目编码'
}
```

## 对照表匹配逻辑

对照表必须包含以下列：
- `报表科目编码`：4位编码，用于匹配
- `报表科目名称`：匹配后填充的科目名称
- `财务报表取数列`：取数来源（期末余额/借方发生额/贷方发生额）

匹配过程：
1. 使用`财务报表科目编码`（前4位）作为Key
2. 从对照表查找对应的`报表科目名称`和`财务报表取数列`
3. 未匹配项标记为NaN，支持弹窗手动修复

## 手动修复未匹配项

当存在未匹配的科目编码时，可以启用弹窗修复：

```python
from scripts.balance_cleaner import manual_fix_mapping

# 弹窗让用户输入
updated_mapping = manual_fix_mapping(
    unmatched_codes=['9999', '8888'],
    mapping_df=original_mapping
)

# updated_mapping 包含用户新增的映射记录
```

弹窗流程：
1. 弹出输入框："科目编码 XXXX 未匹配到报表科目名称，请输入："
2. 用户输入科目名称
3. 弹出选择框："取数来源（期末余额/借方发生额/贷方发生额）："
4. 重复直到所有未匹配项处理完毕

## 输出格式

清洗后的文件包含以下列：

| 列名 | 来源 | 说明 |
|-----|------|------|
| 公司名称 | 文件名/参数 | 公司名称 |
| 科目编码 | 原始A列 | 完整科目编码 |
| 财务报表科目编码 | 提取前4位 | 用于匹配对照表 |
| 报表科目名称 | 对照表匹配 | 标准化科目名称 |
| 期初余额 | 原始E列 | 期初金额 |
| 借方金额 | 原始F列 | 借方发生额 |
| 贷方金额 | 原始G列 | 贷方发生额 |
| 期末余额 | 原始I列 | 期末金额 |
| 取数来源 | 对照表匹配 | 期末余额/借方/贷方 |

## 一级科目汇总

清洗后可进行一级科目汇总：

```python
from scripts.balance_cleaner import group_by_subject

result_df = group_by_subject(
    df,
    group_cols=['公司名称', '报表科目名称', '取数来源'],
    amount_cols=['期初余额', '借方金额', '贷方金额', '期末余额']
)
```

汇总规则：
1. 筛选科目编码为4位的记录（一级科目）
2. 按公司名称+报表科目名称+取数来源分组
3. 根据取数来源决定取哪一列求和：
   - `期末余额` → 汇总期末余额列
   - `期初余额` → 汇总期初余额列
   - `借方发生额`/`借方金额` → 汇总借方金额列
   - `贷方发生额`/`贷方金额` → 汇总贷方金额列
4. 删除金额为0的行

## 财务报表对比

对比科目余额表汇总结果与财务报表：

```python
from scripts.balance_cleaner import compare_with_report, save_comparison_report

# 对比
compare_df = compare_with_report(balance_df, report_df)

# 保存（带差异高亮）
save_comparison_report(
    compare_df, 
    output_path="对比结果.xlsx",
    highlight_diff=True  # 差异单元格红色高亮
)
```

对比报告列：
- `公司名称`
- `财务报表名称`
- `金额-科目余额表`
- `金额-财务报表`
- `差异`（差异大于0.01的单元格红色高亮）

## 金额标准化

支持多种金额格式自动转换：

```python
from scripts.balance_cleaner import standardize_amount

standardize_amount("1,234.56")      # → 1234.56
standardize_amount("(100)")         # → -100.0（括号表示负数）
standardize_amount("-500.50")       # → -500.5
standardize_amount(1000)            # → 1000.0
```

## 处理边界情况

1. **列名不匹配**：使用索引暴力修改，不依赖原列名
2. **编码格式不统一**：提取纯数字前4位
3. **对照表未匹配**：保留空值，支持弹窗手动修复
4. **多级科目混合**：汇总时自动筛选一级科目（4位编码）
5. **金额格式多样**：自动处理逗号分隔、括号负数等

## 完整示例

```python
import logging
import pandas as pd
from pathlib import Path
from scripts.balance_cleaner import (
    process_balance_folder,
    group_by_subject,
    compare_with_report,
    save_comparison_report,
    run_cleaning_gui
)

logging.basicConfig(level=logging.INFO)

# ============ 方式1：使用GUI ============
if __name__ == "__main__":
    run_cleaning_gui()

# ============ 方式2：代码批量处理 ============
def batch_process_example():
    # 读取对照表
    mapping_df = pd.read_excel("对照表.xlsx")
    
    # 处理整个文件夹
    result_df, output_dir = process_balance_folder(
        folder_path="./原始余额表/",
        mapping_df=mapping_df,
        auto_fix=True  # 启用弹窗修复未匹配项
    )
    
    # 一级科目汇总
    summary_df = group_by_subject(result_df)
    summary_file = output_dir / "汇总结果.xlsx"
    summary_df.to_excel(summary_file, index=False)
    print(f"汇总结果已保存: {summary_file}")
    
    # 对比财务报表
    report_df = pd.read_excel("财务报表.xlsx")
    compare_df = compare_with_report(summary_df, report_df)
    
    # 保存对比结果（带高亮）
    compare_file = output_dir / "对比结果.xlsx"
    save_comparison_report(compare_df, compare_file)
    print(f"对比结果已保存: {compare_file}")

# ============ 方式3：详细统计 ============
def detailed_stats_example():
    # 清洗...
    result_df, _ = process_balance_folder("./原始/", mapping_df)
    
    # 统计
    print(f"总记录数: {len(result_df)}")
    print(f"科目数: {result_df['报表科目名称'].nunique()}")
    print(f"公司数: {result_df['公司名称'].nunique()}")
    
    # 未匹配统计
    unmatched = result_df[result_df['报表科目名称'].isna()]
    if len(unmatched) > 0:
        print(f"\n警告: {len(unmatched)} 条记录未匹配")
        print(unmatched['财务报表科目编码'].unique())
```

## API参考

### 主要函数

**clean_balance_sheet()**
清洗单个科目余额表（完整流程）

**process_balance_folder()**
批量处理文件夹中的所有科目余额表

**group_by_subject()**
按科目分组汇总（一级科目汇总）

**compare_with_report()**
对比科目余额表汇总结果和财务报表

**save_comparison_report()**
保存对比报告（带差异高亮）

**manual_fix_mapping()**
弹窗让用户逐个修正未匹配的科目编码

### GUI函数

**run_cleaning_gui()**
启动清洗GUI图形界面

## 参考资料

- 列名映射详细规则：[references/column_mapping.md](references/column_mapping.md)
