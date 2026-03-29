---
name: 未审报表取数
description: 未审报表取数工具。将报表取数结果中的金额写入底稿审定表，并自动计算与明细表期末余额合计的差异。适用于财务审计中的报表数据与底稿数据核对场景。
---

# 未审报表取数 Skill

## 功能概述

本Skill提供报表取数结果与底稿文件的自动核对功能：

1. **智能匹配**：根据公司名和科目名自动匹配报表数据与底稿
2. **金额写入**：将报表未审数写入底稿审定表
3. **差异计算**：自动计算差异（报表金额 - 明细表期末余额合计）

## 核心流程

```
读取报表取数结果
    ↓
遍历底稿文件夹
    ↓
匹配公司名和科目名
    ↓
找到报表金额
    ↓
写入审定表（报表未审数 + 差异公式）
```

## 使用方式

### 方式1：代码调用（推荐）

```python
from scripts.reconciliation import run_reconciliation, ReconciliationEngine

# 便捷函数方式
result = run_reconciliation(
    report_file="D:/项目/报表取数结果.xlsx",
    archive_folder="D:/项目/底稿/江苏讯汇设备制造有限公司",
    log_callback=lambda msg: print(f"[LOG] {msg}"),
    progress_callback=lambda cur, total, name: print(f"{cur}/{total}: {name}")
)

print(f"总计: {result['total']}")
print(f"成功: {result['success']}")
print(f"跳过: {result['skipped']}")
print(f"失败: {result['failed']}")

# 详细结果
for detail in result['details']:
    print(f"{detail['file']}: {detail['status']} - {detail.get('message', '')}")
```

### 方式2：使用引擎类（更灵活）

```python
from scripts.reconciliation import ReconciliationEngine

# 初始化引擎
engine = ReconciliationEngine(log_callback=print)

# 核对单个底稿
result = engine.reconcile_archive(
    archive_path=Path("D:/项目/底稿/应付账款.xlsx"),
    report_df=pd.read_excel("D:/项目/报表取数结果.xlsx"),
    target_company="江苏讯汇设备制造有限公司"
)

print(f"状态: {result['status']}")
print(f"报表金额: {result.get('report_amount')}")
```

### 方式3：批量核对

```python
from scripts.reconciliation import ReconciliationEngine

engine = ReconciliationEngine()

results = engine.reconcile_all(
    report_file="D:/项目/报表取数结果.xlsx",
    archive_folder="D:/项目/底稿/江苏讯汇设备制造有限公司",
    progress_callback=lambda cur, total, name: print(f"进度: {cur}/{total} - {name}")
)
```

## 输入数据格式

### 报表取数结果文件

| 列名 | 说明 |
|-----|------|
| 公司名称/公司/企业 | 公司全称 |
| 报表科目/科目名称/项目 | 报表科目名称 |
| 金额/期末金额/本期金额 | 报表金额 |

### 底稿文件

**文件名要求**：包含科目关键词（如"应付账款"、"应收账款"等）

**工作表要求**：
- 审定表：用于写入核对数据（默认第一个工作表）
- 明细表-本年：用于计算差异（必须包含"期末余额"列）

## 输出数据格式

在底稿审定表中添加两列：

| 列名 | 行1（标题） | 行2（数据） |
|-----|-----------|-----------|
| 报表未审数 | 报表未审数 | 从报表取数结果匹配到的金额 |
| 差异 | 差异 | Excel公式：报表未审数 - SUMIF(明细表期末余额列, "<>合计") |

## API参考

### ReconciliationEngine

#### 构造函数
```python
engine = ReconciliationEngine(log_callback=None)
```
- `log_callback`: 可选的日志回调函数，接收(message)参数

#### reconcile_archive
核对单个底稿文件。
```python
result = engine.reconcile_archive(
    archive_path=Path("底稿文件.xlsx"),
    report_df=pd.DataFrame,
    target_company="公司名称"
)
```
返回：`{'status': str, 'message': str, 'report_amount': float}`

#### reconcile_all
批量核对底稿文件夹。
```python
result = engine.reconcile_all(
    report_file="报表取数结果.xlsx",
    archive_folder="底稿文件夹/",
    progress_callback=None
)
```
返回：`{'total': int, 'success': int, 'skipped': int, 'failed': int, 'details': List}`

### 便捷函数

#### run_reconciliation
```python
from scripts.reconciliation import run_reconciliation

result = run_reconciliation(
    report_file="报表取数结果.xlsx",
    archive_folder="底稿文件夹/",
    log_callback=None,
    progress_callback=None
)
```

## 常见问题

### Q: 找不到匹配数据？
A: 检查报表取数结果中的公司名是否与底稿文件夹名匹配（支持模糊匹配）

### Q: 差异公式显示#REF!错误？
A: 检查明细表-本年是否存在"期末余额"列，且数据行未被删除

### Q: 文件打开报错？
A: 可能是openpyxl版本问题，尝试更新：`pip install -U openpyxl`

## 依赖

- pandas
- openpyxl
