---
name: 报表取数与核对
description: 财务报表数据自动提取与核对工具。从各公司财务报表中提取数据，与科目余额表进行自动核对，标记差异项。支持基础配置表、批量处理、差异高亮显示等功能。
---

# 报表取数与核对 Skill

## 功能概述

本Skill提供从财务报表自动取数并与科目余额表核对的功能，确保报表数据与账面数据一致。

**核心特性：**
- ✅ **基础配置表读取**：支持Excel格式的多公司配置
- ✅ **批量报表取数**：自动提取各公司指定工作表数据
- ✅ **数据自动清洗**：去除序号、括号、标准化科目名称
- ✅ **自动核对差异**：报表金额 vs 科目余额表金额
- ✅ **差异高亮标记**：有差异项自动标记
- ✅ **汇总统计报告**：一致性率、差异明细统计

## 核心流程

```
步骤1：选择基础配置表（含各公司报表路径）
    ↓
步骤2：选择科目余额表（清洗后）
    ↓
批量取数
    ├── 读取各公司报表
    ├── 提取指定工作表
    ├── 清洗科目名称
    └── 汇总报表数据
    ↓
自动核对
    ├── 按科目名称汇总余额表
    ├── 报表金额 vs 余额表金额
    ├── 计算差异
    └── 标记一致/有差异
    ↓
生成核对报告
```

## 配置表格式

基础工作表Excel格式：

| 公司名称 | 报表路径 | 报表文件名 | 工作表名称 | 数据起始行 | 数据起始列 |
|---------|---------|-----------|-----------|-----------|-----------|
| 北京腾益 | D:\\数据\\腾益 | 资产负债表.xlsx | Sheet1 | 5 | 1 |
| 南京智宏 | D:\\数据\\智宏 | 资产负债表.xlsx | 报表 | 6 | 2 |

**说明：**
- 数据起始行/列：报表中实际数据开始的行列号（1-based）
- 假设第一列为科目名称，第二列为金额

## 数据清洗规则

1. **去除序号前缀**：一、二、三、1. 2. 3. 等
2. **去除括号内容**：(xxx)、（xxx）
3. **去除加减前缀**：+、-、加、减
4. **标准化空值**：空白、"nan"等视为空

## 核对逻辑

| 对比项 | 报表数据 | 余额表数据 |
|-------|---------|-----------|
| 分组依据 | 报表科目名称 | 匹配报表科目名称 |
| 金额列 | 金额 | 期末余额 |
| 容差 | ≤0.01视为一致 | ≤0.01视为一致 |
| 差异标记 | 一致/有差异 | 有差异时显示差异金额 |

## 使用方式

### 方式1：通过财务底稿工具箱GUI（推荐）

在财务底稿工具箱中选择"报表取数与核对"功能模块。

### 方式2：独立运行GUI

```python
from scripts.report_gui import run_report_gui

# 启动图形界面
run_report_gui()
```

### 方式3：代码调用

```python
from pathlib import Path
from scripts.report_extractor import ReportExtractor
from scripts.report_comparator import ReportComparator

# 1. 报表取数
extractor = ReportExtractor()
report_df, stats = extractor.extract_all(Path("基础配置表.xlsx"))
print(f"成功: {stats['success']}/{stats['total_companies']}")

# 2. 核对
balance_df = pd.read_excel("清洗后余额表.xlsx")
comparator = ReportComparator(tolerance=0.01)
result_df = comparator.compare_all(
    report_df, 
    balance_df, 
    company_list=stats['success_list']
)

# 3. 生成汇总
summary = comparator.generate_summary(result_df)
print(f"一致率: {summary['consistency_rate']:.2f}%")
```

## 输出报告格式

核对结果Excel包含列：

| 列名 | 说明 |
|-----|------|
| 公司名称 | 所属公司 |
| 报表科目名称 | 清洗后的科目名称 |
| 报表金额 | 从报表提取的金额 |
| 期末余额 | 科目余额表期末余额 |
| 差异 | 报表金额 - 期末余额 |
| 核对状态 | 一致/有差异 |
| 需关注 | 有差异时标记"是" |

## 核心类说明

### ReportExtractor

报表取数器，负责从各公司报表提取数据。

```python
from scripts.report_extractor import ReportExtractor

extractor = ReportExtractor()
report_df, stats = extractor.extract_all(Path("配置表.xlsx"))
```

### ReportComparator

报表核对器，负责对比报表与余额表。

```python
from scripts.report_comparator import ReportComparator

comparator = ReportComparator(tolerance=0.01)
result = comparator.compare_company(
    report_df, balance_df, company_name="北京腾益"
)
```
