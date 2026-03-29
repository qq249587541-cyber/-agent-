---
name: 往来账龄分析
description: 往来科目账龄分析工具。使用FIFO（先进先出）方法计算应收账款、应付账款等往来科目的账龄分布。资产类科目支持6档账龄（1年以内、1-2年、2-3年、3-4年、4-5年、5年以上），负债类科目支持4档账龄（1年以内、1-2年、2-3年、3年以上）。支持单文件多工作表模式，自动识别上年账龄数据并滚动计算本年账龄分布。适用于财务审计中的往来款项账龄分析场景。
---

# 往来账龄分析 Skill

## 功能概述

本Skill提供往来科目（应收/应付/预收/预付等）的FIFO账龄自动计算功能，支持从上年账龄数据滚动计算本年账龄分布。

### 主要特性

- **智能表头识别**：自动扫描查找表头行，无需固定行号
- **自动字段匹配**：支持多种字段命名变体（如"借方金额"/"借方发生额"）
- **双模式账龄**：资产类6档、负债类4档自动识别
- **GUI图形界面**：提供友好的可视化操作界面
- **文件夹批量处理**：一次处理多个科目文件

**账龄分档规则：**
- **资产类科目**（应收账款、预付账款、其他应收款）：6档
  - 1年以内、1-2年、2-3年、3-4年、4-5年、5年以上
- **负债类科目**（应付账款、预收账款、合同负债、其他应付款）：4档
  - 1年以内、1-2年、2-3年、3年以上

## 核心流程

```
扫描文件夹识别科目文件
    ↓
自动查找"本年"/"上年"工作表
    ↓
智能识别表头行和字段列
    ↓
读取上年账龄数据
    ↓
FIFO账龄计算（支持6档/4档）
    ↓
写回结果到本年工作表
```

## 账龄计算原理

### 资产类科目（6档账龄）

**科目范围**：应收账款、预付账款、其他应收款

**特点**：借方增加，贷方减少

**账龄滚动规则**：

| 上年账龄 | 本年账龄 |
|---------|---------|
| 1年以内 | 1-2年 |
| 1-2年 | 2-3年 |
| 2-3年 | 3-4年 |
| 3-4年 | 4-5年 |
| 4-5年 | 5年以上 |
| 5年以上 | 5年以上 |

**FIFO计算示例**：
```
期初余额: 35,000 (上年账龄: 1年以内5,000 + 1-2年10,000 + 2-3年5,000 + 3-4年5,000 + 4-5年5,000 + 5年以上5,000)
借方发生: 20,000 (本年新增)
贷方发生: 15,000 (本年回款)
期末余额: 40,000

计算过程:
1. 上年账龄滚动:
   - 上年1年以内(5,000) → 本年1-2年(5,000)
   - 上年1-2年(10,000) → 本年2-3年(10,000)
   - 上年2-3年(5,000) → 本年3-4年(5,000)
   - 上年3-4年(5,000) → 本年4-5年(5,000)
   - 上年4-5年(5,000) → 本年5年以上(5,000)
   - 上年5年以上(5,000) → 本年5年以上(5,000)

2. 期初分配（合计35,000）:
   1-2年: 5,000 | 2-3年: 10,000 | 3-4年: 5,000 | 4-5年: 5,000 | 5年以上: 10,000

3. 贷方15,000先冲期初（FIFO从旧到新）:
   - 冲1-2年: 5,000（冲完）
   - 冲2-3年: 10,000（冲完）

4. 本年账龄:
   - 1年以内: 20,000（借方未冲）
   - 1-2年: 0
   - 2-3年: 0
   - 3-4年: 5,000
   - 4-5年: 5,000
   - 5年以上: 10,000
   
   合计: 40,000 ✓
```

### 负债类科目（4档账龄）

**科目范围**：应付账款、预收账款、合同负债、其他应付款

**特点**：贷方增加，借方减少

**账龄滚动规则**：

| 上年账龄 | 本年账龄 |
|---------|---------|
| 1年以内 | 1-2年 |
| 1-2年 | 2-3年 |
| 2-3年 | 3年以上 |
| 3年以上 | 3年以上 |

## 使用方式

### 方式1：GUI图形界面（推荐）

```python
from scripts.aging_analyzer import run_aging_gui

# 启动图形界面
run_aging_gui()
```

GUI操作步骤：
1. 点击"选择底稿文件夹"选择包含往来科目Excel文件的文件夹
2. 系统自动识别科目类型和工作表
3. 点击"开始账龄分析"
4. 查看处理日志和结果

### 方式2：代码调用 - 批量处理

```python
from pathlib import Path
from scripts.aging_analyzer import AgingAnalyzerEngine

# 初始化分析器
engine = AgingAnalyzerEngine()

# 批量处理整个文件夹
folder_path = Path("底稿文件夹路径")
stats = engine.process_all(folder_path)

print(f"总科目: {stats['total']}")
print(f"成功: {stats['success']}")
print(f"失败: {stats['failed']}")

for detail in stats['details']:
    status = "✓" if detail['status'] == 'success' else "✗"
    print(f"{status} {detail['subject']}")
```

### 方式3：代码调用 - 单个文件处理

```python
from pathlib import Path
from scripts.aging_analyzer import AgingAnalyzerEngine, SubjectDataSource

# 初始化
engine = AgingAnalyzerEngine()

# 创建数据源（单文件多工作表模式）
source = SubjectDataSource(subject_name="应收账款", category="asset")
source.file_path = Path("应收账款明细.xlsx")
source.current_year_sheet = "明细表-本年"
source.last_year_sheet = "明细表-上年"

# 处理
success = engine.process_single_subject(source)
print(f"处理结果: {'成功' if success else '失败'}")
```

### 方式4：带回调的详细控制

```python
from pathlib import Path
from scripts.aging_analyzer import AgingAnalyzerEngine

def log_handler(message: str, level: str):
    """自定义日志处理"""
    print(f"[{level}] {message}")

def progress_handler(current: int, total: int, subject: str):
    """进度回调"""
    percent = int(current / total * 100)
    print(f"进度: {percent}% - 正在处理 {subject} ({current}/{total})")

# 使用回调初始化
engine = AgingAnalyzerEngine(log_callback=log_handler)

# 批量处理
folder_path = Path("底稿文件夹路径")
stats = engine.process_all(folder_path, progress_callback=progress_handler)
```

## 输入数据格式

### 文件命名要求

系统通过文件名自动识别科目类型：

| 科目 | 文件名关键词 |
|-----|------------|
| 应收账款 | "应收"、"应收账款" |
| 预付账款 | "预付"、"预付账款" |
| 其他应收款 | "其他应收" |
| 应付账款 | "应付"、"应付账款" |
| 预收账款 | "预收"、"预收账款" |
| 合同负债 | "合同负债" |
| 其他应付款 | "其他应付" |

### 工作表命名要求

系统通过工作表名识别"本年"和"上年"数据：

| 类型 | 支持的命名 |
|-----|-----------|
| 本年 | "本年"、"当年"、"本期"、"期末" |
| 上年 | "上年"、"去年"、"上期"、"期初" |

### 本年明细表必需列

| 列名 | 关键词（用于识别） | 说明 |
|-----|------------------|------|
| 账户名称 | 账户名称、客户名称、供应商名称、单位名称、往来单位 | 往来单位名称 |
| 期初余额 | 期初余额、期初数、年初余额、期初 | 期初欠款 |
| 借方发生额 | 借方发生额、借方金额、借方、本期借方 | 借方发生 |
| 贷方发生额 | 贷方发生额、贷方金额、贷方、本期贷方 | 贷方发生 |
| 期末余额 | 期末余额、期末数、年末余额、期末、余额 | 期末欠款 |

**注意**：系统会自动扫描前50行查找包含这些字段的表头行，无需固定在特定行。

### 上年账龄表必需列

#### 资产类（6档）

| 列名 | 关键词 |
|-----|-------|
| 账户名称 | 账户名称、客户名称、供应商名称 |
| 1年以内 | 审定1年以内、1年以内、1年内 |
| 1-2年 | 审定1-2年、1-2年 |
| 2-3年 | 审定2-3年、2-3年 |
| 3-4年 | 审定3-4年、3-4年 |
| 4-5年 | 审定4-5年、4-5年 |
| 5年以上 | 审定5年以上、5年以上 |

**注意**：如果上年表只有"3年以上"列而没有细分，工具会将3年以上金额归入相应档位。

#### 负债类（4档）

| 列名 | 关键词 |
|-----|-------|
| 账户名称 | 同上 |
| 1年以内 | 同上 |
| 1-2年 | 同上 |
| 2-3年 | 同上 |
| 3年以上 | 审定3年以上、3年以上 |

## 输出数据格式

### 资产类输出列（6档）

| 列名 | 说明 |
|-----|------|
| 1年以内 | 账龄1年以内的金额 |
| 1-2年 | 账龄1-2年的金额 |
| 2-3年 | 账龄2-3年的金额 |
| 3-4年 | 账龄3-4年的金额 |
| 4-5年 | 账龄4-5年的金额 |
| 5年以上 | 账龄5年以上的金额 |

### 负债类输出列（4档）

| 列名 | 说明 |
|-----|------|
| 1年以内 | 账龄1年以内的金额 |
| 1-2年 | 账龄1-2年的金额 |
| 2-3年 | 账龄2-3年的金额 |
| 3年以上 | 账龄3年以上的金额 |

**输出行为**：
- 如果工作表中已存在账龄列，则更新数据
- 如果不存在，则在最后添加新列
- 原文件会被直接修改保存

## 特殊情况处理

### 1. 无上年数据

如果没有上年明细表，系统会：
- **资产类**：期初余额全部作为"1-2年"，本年发生额作为"1年以内"
- **负债类**：期初余额全部作为"1-2年"，本年发生额作为"1年以内"

### 2. 上年账龄分类与当前不匹配

**资产类上年只有4档（3年以上），当前需要6档**：
```
处理逻辑:
上年3年以上 → 本年3-4年（全部归入，保守处理）
本年4-5年、5年以上初始为0
```

**期初余额与上年账龄合计不匹配**：
```
if 上年账龄合计 > 期初余额:
    按比例缩减各账龄金额
elif 上年账龄合计 < 期初余额:
    差额部分作为"1-2年"
```

### 3. 回款/付款超过期初余额

如果回款/付款超过期初，先冲完期初各账龄，剩余部分冲本年发生额。

### 4. 表头识别失败

如果自动识别失败：
- 系统会记录错误日志
- 跳过该文件继续处理其他文件
- 建议检查文件格式是否符合要求

## 完整示例

```python
import logging
from pathlib import Path
from scripts.aging_analyzer import AgingAnalyzerEngine, run_aging_gui

# 设置日志
logging.basicConfig(level=logging.INFO)

# ============ 方式1：使用GUI ============
if __name__ == "__main__":
    run_aging_gui()

# ============ 方式2：代码批量处理 ============
def batch_process_example():
    # 初始化分析器
    engine = AgingAnalyzerEngine()
    
    # 定义要处理的底稿文件夹
    archive_folder = Path("D:/审计项目/2024年底稿/往来科目")
    
    # 批量处理
    stats = engine.process_all(archive_folder)
    
    # 打印汇总
    print(f"\n{'='*50}")
    print(f"账龄分析汇总")
    print(f"{'='*50}")
    print(f"总科目数: {stats['total']}")
    print(f"成功: {stats['success']}")
    print(f"失败: {stats['failed']}")
    
    # 分别显示成功和失败的科目
    success_subjects = [d['subject'] for d in stats['details'] if d['status'] == 'success']
    failed_subjects = [d['subject'] for d in stats['details'] if d['status'] == 'failed']
    
    if success_subjects:
        print(f"\n成功科目: {', '.join(success_subjects)}")
    if failed_subjects:
        print(f"\n失败科目: {', '.join(failed_subjects)}")

# ============ 方式3：带详细日志的处理 ============
def detailed_process_example():
    logs = []
    
    def collect_log(message: str, level: str):
        logs.append((level, message))
        print(f"[{level}] {message}")
    
    engine = AgingAnalyzerEngine(log_callback=collect_log)
    
    folder = Path("底稿文件夹")
    stats = engine.process_all(folder)
    
    # 保存日志到文件
    with open("aging_process.log", "w", encoding="utf-8") as f:
        for level, message in logs:
            f.write(f"[{level}] {message}\n")
    
    print(f"\n日志已保存到 aging_process.log")
```

## API参考

### AgingAnalyzerEngine

主要分析引擎类。

#### 构造函数
```python
engine = AgingAnalyzerEngine(log_callback=None)
```
- `log_callback`: 可选的日志回调函数，接收(message, level)参数

#### 主要方法

**process_all(folder_path, progress_callback=None)**
```python
stats = engine.process_all(
    folder_path=Path("底稿文件夹"),
    progress_callback=lambda current, total, subject: print(f"{current}/{total}: {subject}")
)
```
批量处理文件夹中的所有科目文件。

**process_single_subject(source)**
```python
success = engine.process_single_subject(source)
```
处理单个科目数据源。

**scan_and_pair_files(folder_path)**
```python
sources = engine.scan_and_pair_files(folder_path)
```
扫描文件夹并配对"本年"/"上年"工作表。

### SubjectDataSource

数据源配置类。

```python
source = SubjectDataSource(subject_name="应收账款", category="asset")
source.file_path = Path("文件.xlsx")
source.current_year_sheet = "明细表-本年"
source.last_year_sheet = "明细表-上年"
```

### 便捷函数

**run_aging_gui()**
启动图形界面。

```python
from scripts.aging_analyzer import run_aging_gui
run_aging_gui()
```

## 参考资料

- FIFO计算详细规则：[references/fifo_calculation.md](references/fifo_calculation.md)
- 科目分类说明：[references/subject_categories.md](references/subject_categories.md)
