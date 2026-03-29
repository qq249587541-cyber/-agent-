---
name: 底稿数据搬运
description: 财务审计底稿数据搬运工具。将清洗后的科目余额表数据自动搬运到对应底稿文件中，支持往来科目（应收/应付/预收/预付等）的数据迁移。包括底稿识别、匹配清单校验、数据筛选、动态表头写入、GUI交互、搬运清单生成等功能。适用于财务审计工作中的底稿自动化处理场景。
---

# 底稿数据搬运 Skill

## 功能概述

本Skill提供从科目余额表到底稿文件的自动化数据搬运功能，主要用于往来科目明细的迁移。

**核心特性：**
- ✅ **匹配清单校验**：校验科目是否在匹配清单中且状态为"已匹配"
- ✅ **动态表头识别**：自动扫描前15行识别表头位置
- ✅ **后台线程处理**：GUI保持响应，不卡顿
- ✅ **用户确认弹窗**：显示明细预览，用户确认后才写入
- ✅ **搬运清单生成**：自动生成到桌面的搬运清单Excel
- ✅ **完整GUI界面**：三步选择流程，进度显示

## 核心流程

```
步骤1：选择科目余额表
    ↓
步骤2：选择底稿文件夹（自动过滤清单文件）
    ↓
步骤2.5：选择匹配清单（校验哪些科目需要搬运）
    ↓
遍历底稿文件
    ├── 识别科目类型（从文件名）
    ├── 校验匹配清单（ValidationEngine）
    ├── 读取底稿结构（三工作表）
    ├── 从余额表筛选数据
    ├── 用户确认弹窗（显示明细预览和期末余额）
    ├── 动态识别表头行
    ├── 取消合并单元格
    └── 写入底稿
    ↓
生成搬运清单到桌面
```

## 支持科目类型

| 科目名称 | 识别关键词 | 分类 |
|---------|-----------|------|
| 应收账款 | 应收、应收账款 | 资产类 |
| 预付账款 | 预付、预付账款、预付款 | 资产类 |
| 其他应收款 | 其他应收、其他应收款 | 资产类 |
| 应付账款 | 应付、应付账款、应付款 | 负债类 |
| 预收账款 | 预收、预收账款 | 负债类 |
| 合同负债 | 合同负债 | 负债类 |
| 其他应付款 | 其他应付、其他应付款 | 负债类 |

## 使用方式

### 方式1：GUI图形界面（推荐）

```python
from scripts.archive_transfer import run_transfer_gui

# 启动图形界面
run_transfer_gui()
```

GUI操作步骤：
1. 点击"步骤1：选择科目余额表"
2. 点击"步骤2：选择底稿文件夹"
3. 点击"步骤2.5：选择匹配清单文件"
4. 点击"开始处理"
5. 对每个科目确认搬运（显示明细预览和期末余额）
6. 查看生成的搬运清单

### 方式2：代码调用（完整流程）

```python
from pathlib import Path
from scripts.archive_transfer import ArchiveProcessor, ValidationEngine, TransferEvent, EventType
from queue import Queue

# 初始化
balance_file = Path("清洗后/清洗后_余额表.xlsx")
archive_files = list(Path("底稿/").glob("*.xlsx"))
matched_file = Path("匹配清单.xlsx")
callback_queue = Queue()

# 创建处理器
processor = ArchiveProcessor(
    balance_file_path=balance_file,
    archive_files=archive_files,
    matched_json_path=matched_file,
    callback_queue=callback_queue
)

# 执行处理
processor.process_all()

# 处理结果
while not callback_queue.empty():
    event = callback_queue.get()
    if event.type == EventType.COMPLETE:
        print(f"处理完成：{event.payload['message']}")
        if event.payload.get('report_path'):
            print(f"搬运清单：{event.payload['report_path']}")
```

### 方式3：代码调用（简化的无GUI流程）

```python
from pathlib import Path
from scripts.archive_transfer import process_transfer

# 批量处理（无GUI）
results = process_transfer(
    balance_file="清洗后/清洗后_余额表.xlsx",
    archive_folder="底稿文件夹/",
    matched_subjects_file="匹配清单.xlsx"
)

print(f"总文件数: {results['total']}")
for r in results['results']:
    print(f"{r['file']}: {r['status']}")
```

### 方式4：分步调用

```python
from pathlib import Path
from scripts.archive_transfer import (
    ValidationEngine,
    load_balance_data,
    filter_intercourse_data
)

# 1. 加载余额表
balance_df = load_balance_data("余额表.xlsx")

# 2. 初始化验证引擎
validator = ValidationEngine(Path("匹配清单.xlsx"))
success, msg = validator.load()
print(msg)  # 加载成功，共 X 个科目

# 3. 校验科目
is_valid, reason, subject_info = validator.validate("应收账款")
if is_valid:
    print(f"校验通过，期末余额: {subject_info['期末余额']}")

# 4. 筛选数据
filtered_df = filter_intercourse_data(balance_df, subject_name="应收账款")
print(f"筛选到 {len(filtered_df)} 条记录")
```

## 底稿结构要求

### 工作表名称

底稿文件应包含以下工作表（支持模糊匹配）：

| 工作表类型 | 匹配模式 |
|-----------|---------|
| 审定表 | 审定表、审定 |
| 明细表-本年 | 明细表-本年、明细表本年、本年明细、明细表 |
| 明细表-上年 | 明细表-上年、明细表上年、上年明细 |

### 明细表表头

工具自动扫描前15行识别表头，需要的列：

| 列名 | 关键词（用于识别） |
|-----|------------------|
| 序号 | 序号、No、编号、行号 |
| 账户名称 | 账户名称、往来单位、客户名称、供应商、单位名称 |
| 账户代码2 | 账户代码2、科目代码2、辅助核算代码、客户代码 |
| 期初余额 | 期初余额、期初数、年初余额 |
| 借方金额 | 借方金额、借方发生额、借方、本期增加 |
| 贷方金额 | 贷方金额、贷方发生额、贷方、本期减少 |
| 期末余额 | 期末余额、期末数、年末余额 |

## 匹配清单格式

用于校验哪些科目需要搬运的清单文件：

| 列名 | 说明 |
|-----|------|
| 科目名称 | 往来科目名称 |
| 余额表科目编码 | 科目编码 |
| 期末余额 | 用于校验的余额 |
| 匹配状态 | "已匹配"/"成功"才处理，其他状态跳过 |

## 数据筛选规则

从余额表筛选往来明细的规则：

1. **科目匹配**：匹配`报表科目名称`列
2. **账户名称有效**：非空、非"nan"、非""
3. **排除无效行**：不包含"合计"、"小计"、"序号"等关键词
4. **分组聚合**：按`账户名称`+`账户代码2`分组，金额求和

## 写入底稿规则

### 动态表头识别

工具自动扫描底稿前15行，识别包含完整列名的表头行。

### 数据写入

- 从表头下一行开始写入
- 自动处理合并单元格（取消合并后写入）
- 序号自动生成（1、2、3...）
- 金额格式化为 `#,##0.00`

### 写入列映射

| 数据源列 | 底稿目标列 |
|---------|-----------|
| 账户名称 | 账户名称列 |
| 账户代码2 | 账户代码2列（可为空） |
| 期初余额 | 期初余额列 |
| 借方金额 | 借方金额列 |
| 贷方金额 | 贷方金额列 |
| 期末余额 | 期末余额列 |

## 搬运清单格式

处理完成后自动生成的搬运清单（保存到桌面）：

| 列名 | 说明 |
|-----|------|
| subject_name | 科目名称 |
| archive_name | 底稿文件名 |
| record_count | 搬运记录数 |
| closing_balance | 匹配清单期末余额 |
| backup_name | 备份文件名（当前版本不生成） |
| timestamp | 处理时间戳 |

## 核心类说明

### ValidationEngine

匹配清单校验引擎。

```python
from scripts.archive_transfer import ValidationEngine

validator = ValidationEngine(Path("匹配清单.xlsx"))
success, msg = validator.load()  # 加载匹配清单

# 校验科目
is_valid, reason, subject_info = validator.validate("应收账款")
# subject_info = {'余额表科目编码': '...', '期末余额': 10000.0, '匹配状态': '已匹配'}
```

### ArchiveProcessor

后台处理器，在工作线程中执行搬运任务。

```python
from scripts.archive_transfer import ArchiveProcessor
from queue import Queue

queue = Queue()
processor = ArchiveProcessor(
    balance_file_path=balance_file,
    archive_files=archive_files,
    matched_json_path=matched_file,
    callback_queue=queue
)

# 在后台线程执行
from concurrent.futures import ThreadPoolExecutor
executor = ThreadPoolExecutor(max_workers=1)
executor.submit(processor.process_all)
```

### IntercourseTransferApp

GUI主控制器。

```python
import tkinter as tk
from scripts.archive_transfer import IntercourseTransferApp

root = tk.Tk()
app = IntercourseTransferApp(root)
root.mainloop()
```

## 完整示例

```python
import logging
from pathlib import Path
from scripts.archive_transfer import run_transfer_gui, process_transfer

logging.basicConfig(level=logging.INFO)

# ============ 方式1：使用GUI ============
if __name__ == "__main__":
    run_transfer_gui()

# ============ 方式2：代码批量处理 ============
def batch_process_example():
    results = process_transfer(
        balance_file="D:/审计项目/余额表/清洗后_余额表.xlsx",
        archive_folder="D:/审计项目/底稿/往来科目/",
        matched_subjects_file="D:/审计项目/匹配清单.xlsx"
    )
    
    print(f"\n{'='*50}")
    print(f"搬运汇总")
    print(f"{'='*50}")
    print(f"总文件数: {results['total']}")
    
    success_count = sum(1 for r in results['results'] if r['status'] == 'success')
    skipped_count = sum(1 for r in results['results'] if r['status'] == 'skipped')
    
    print(f"成功: {success_count}")
    print(f"跳过: {skipped_count}")
    
    for r in results['results']:
        icon = "✓" if r['status'] == 'success' else "○" if r['status'] == 'skipped' else "✗"
        print(f"{icon} {r['file']}: {r.get('subject', '')}")
```

## 错误处理

常见错误及处理：

| 错误 | 原因 | 处理 |
|-----|------|------|
| 无法识别科目类型 | 文件名不含关键词 | 检查文件名是否包含"应收"/"应付"等 |
| 缺少明细表-本年 | 底稿工作表缺失 | 检查底稿结构 |
| 没有符合条件的明细 | 余额表无该科目数据 | 检查余额表是否包含该科目 |
| 匹配清单校验失败 | 科目不在清单中或状态不对 | 检查匹配清单 |
| 匹配清单文件已丢失 | 文件被删除或移动 | 重新选择匹配清单文件 |

## 参考资料

- 科目配置详情：[references/subject_config.md](references/subject_config.md)
- 底稿结构规范：[references/archive_structure.md](references/archive_structure.md)
