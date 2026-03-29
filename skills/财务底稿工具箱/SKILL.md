---
name: 财务底稿工具箱
description: 财务审计底稿一体化处理工具。整合科目余额表清洗、底稿数据搬运、往来账龄分析三个功能，提供统一的GUI界面，支持路径配置保存、流程自动化执行。适用于完整的财务审计底稿处理工作流。
---

# 财务底稿工具箱

## 功能概述

本工具将三个独立的财务处理功能整合为一体化工作流：

```
科目余额表清洗 → 底稿数据搬运 → 往来账龄分析（自动检测并询问）
```

**核心特性：**
- ✅ **路径配置保存**：一次配置，下次自动加载
- ✅ **一键执行流程**：自动按顺序执行三个步骤
- ✅ **智能往来检测**：搬运后自动识别往来科目并询问账龄分析
- ✅ **步骤独立执行**：也可单独执行某个步骤
- ✅ **完整日志输出**：实时显示处理进度和结果

## 使用方式

### 方式1：GUI图形界面（推荐）

```python
from scripts.financial_toolkit import run_toolkit_gui

# 启动一体化工具箱
run_toolkit_gui()
```

**操作步骤：**
1. **配置路径**：选择余额表文件夹、对照表、底稿文件夹、匹配清单
2. **保存配置**：点击"保存配置"（下次自动加载）
3. **选择执行模式**：
   - **完整流程**：清洗 → 搬运 → 账龄（如果是往来科目会询问）
   - **仅清洗**：只执行科目余额表清洗
   - **仅搬运**：只执行底稿数据搬运
   - **仅账龄**：只执行账龄分析
4. 查看实时日志和最终结果

### 方式2：代码调用

```python
from pathlib import Path
from scripts.financial_toolkit import FinancialToolkit

# 初始化工具箱
toolkit = FinancialToolkit()

# 设置路径
toolkit.config = {
    'balance_folder': 'D:/项目/余额表/',
    'mapping_file': 'D:/项目/对照表.xlsx',
    'archive_folder': 'D:/项目/底稿/',
    'matched_file': 'D:/项目/匹配清单.xlsx'
}

# 执行完整流程
toolkit.run_full_workflow()
```

### 方式3：分步执行

```python
from scripts.financial_toolkit import FinancialToolkit

toolkit = FinancialToolkit()
toolkit.load_config()  # 加载保存的配置

# 步骤1：清洗科目余额表
toolkit.run_cleaning()

# 步骤2：搬运底稿数据
toolkit.run_transfer()

# 步骤3：检测往来科目并询问是否执行账龄分析
if toolkit.has_intercourse_subjects():
    toolkit.run_aging()  # 或弹出确认对话框
```

## 配置说明

### 配置文件位置

配置文件自动保存到：`~/.kimi/financial_toolkit_config.json`

### 配置项

| 配置项 | 说明 | 示例 |
|-------|------|------|
| `balance_folder` | 科目余额表文件夹路径 | `D:/2024年报/余额表/` |
| `mapping_file` | 对照表文件路径 | `D:/2024年报/对照表.xlsx` |
| `archive_folder` | 底稿文件夹路径 | `D:/2024年报/底稿/` |
| `matched_file` | 匹配清单文件路径 | `D:/2024年报/匹配清单.xlsx` |
| `output_folder` | 清洗后文件输出目录 | `D:/2024年报/清洗后/` |

### 对照表格式

| 报表科目编码 | 报表科目名称 | 财务报表取数列 |
|------------|------------|--------------|
| 1122 | 应收账款 | 期末余额 |
| 2202 | 应付账款 | 期末余额 |

### 匹配清单格式

| 科目名称 | 余额表科目编码 | 期末余额 | 匹配状态 |
|---------|--------------|---------|---------|
| 应收账款 | 1122 | 100000 | 已匹配 |
| 应付账款 | 2202 | 50000 | 已匹配 |

## 工作流程详解

### 完整流程（推荐）

```
开始
  ↓
[配置检查] 检查所有路径是否有效
  ↓
[步骤1：清洗] 清洗科目余额表
  - 读取原始余额表
  - 标准化列名
  - 匹配对照表
  - 弹窗修复未匹配项
  - 保存清洗后文件
  ↓
[步骤2：搬运] 搬运底稿数据
  - 遍历底稿文件
  - 校验匹配清单
  - 筛选往来数据
  - 用户确认后写入
  - 生成搬运清单
  ↓
[检测往来科目] 扫描搬运的底稿
  - 识别应收/应付/预收/预付等
  ↓
有往来科目？
  ├─ 是 → [询问用户] "是否进行账龄分析？"
  │         ↓
  │       用户确认？
  │         ├─ 是 → [步骤3：账龄分析]
  │         └─ 否 → 结束
  └─ 否 → 结束
```

### 账龄分析触发条件

当底稿文件名包含以下关键词时，视为往来科目：
- 应收账款、应收
- 预付账款、预付
- 其他应收款、其他应收
- 应付账款、应付
- 预收账款、预收
- 合同负债
- 其他应付款、其他应付

## 界面说明

### 主界面布局

```
+--------------------------------------------------+
|              财务底稿工具箱 v1.0                  |
+--------------------------------------------------+
|  【路径配置】                                     |
|  余额表文件夹: [____________] [浏览...]          |
|  对照表文件:   [____________] [浏览...]          |
|  底稿文件夹:   [____________] [浏览...]          |
|  匹配清单:     [____________] [浏览...]          |
|                                                   |
|  [保存配置]  [加载配置]                          |
+--------------------------------------------------+
|  【执行模式】                                     |
|  (•) 完整流程（清洗→搬运→账龄询问）              |
|  ( ) 仅清洗科目余额表                            |
|  ( ) 仅搬运底稿数据                              |
|  ( ) 仅执行账龄分析                              |
|                                                   |
|  [开始执行]                                      |
+--------------------------------------------------+
|  【处理日志】                                     |
|  ...                                             |
|  ...                                             |
+--------------------------------------------------+
```

## API参考

### FinancialToolkit类

```python
from scripts.financial_toolkit import FinancialToolkit

toolkit = FinancialToolkit()
```

#### 主要方法

**load_config()**
加载保存的配置文件。

```python
toolkit.load_config()
```

**save_config()**
保存当前配置到文件。

```python
toolkit.save_config()
```

**run_cleaning()**
执行科目余额表清洗。

```python
result = toolkit.run_cleaning()
# result: {'success': True, 'output_dir': '...', 'file_count': 5}
```

**run_transfer()**
执行底稿数据搬运。

```python
result = toolkit.run_transfer()
# result: {'success': True, 'processed': 5, 'skipped': 2}
```

**run_aging()**
执行往来账龄分析。

```python
result = toolkit.run_aging()
# result: {'success': True, 'total': 5, 'success_count': 4}
```

**run_full_workflow()**
执行完整工作流程。

```python
toolkit.run_full_workflow(skip_aging_confirm=False)  # 询问是否执行账龄
```

**has_intercourse_subjects()**
检查是否存在往来科目底稿。

```python
if toolkit.has_intercourse_subjects():
    print("检测到往来科目")
```

## 完整示例

```python
import logging
from scripts.financial_toolkit import run_toolkit_gui, FinancialToolkit

logging.basicConfig(level=logging.INFO)

# ============ 方式1：使用GUI ============
if __name__ == "__main__":
    run_toolkit_gui()

# ============ 方式2：代码批量处理 ============
def batch_process():
    toolkit = FinancialToolkit()
    
    # 设置配置
    toolkit.config = {
        'balance_folder': 'D:/审计项目/2024/余额表/',
        'mapping_file': 'D:/审计项目/2024/对照表.xlsx',
        'archive_folder': 'D:/审计项目/2024/底稿/往来/',
        'matched_file': 'D:/审计项目/2024/匹配清单.xlsx',
        'output_folder': 'D:/审计项目/2024/清洗后/'
    }
    
    # 保存配置供下次使用
    toolkit.save_config()
    
    # 执行完整流程
    toolkit.run_full_workflow(skip_aging_confirm=True)  # 自动执行账龄，不询问

# ============ 方式3：分步执行（可人工干预） ============
def step_by_step():
    toolkit = FinancialToolkit()
    toolkit.load_config()
    
    # 步骤1：清洗
    print("="*50)
    print("步骤1：清洗科目余额表")
    print("="*50)
    cleaning_result = toolkit.run_cleaning()
    
    if not cleaning_result['success']:
        print("清洗失败，停止执行")
        return
    
    print(f"清洗完成，输出目录: {cleaning_result['output_dir']}")
    
    # 步骤2：搬运
    print("\n" + "="*50)
    print("步骤2：搬运底稿数据")
    print("="*50)
    transfer_result = toolkit.run_transfer()
    
    if not transfer_result['success']:
        print("搬运失败")
        return
    
    # 步骤3：询问是否执行账龄分析
    if toolkit.has_intercourse_subjects():
        print("\n检测到往来科目，是否执行账龄分析？")
        response = input("输入 y 继续: ")
        if response.lower() == 'y':
            toolkit.run_aging()
```
