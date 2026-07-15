---
name: fenbufenxiang-summary
description: 从Excel文件夹或PDF文件中提取"分部分项工程量清单与计价表"，按单位工程/单项工程/专业分别生成sheet，汇总为一个Excel文件，保留原始格式（合并单元格、字体、边框、列宽、行高）。触发词：分部分项工程量清单计价表汇总、清单汇总、提取分部分项、工程量清单汇总、PDF转Excel清单。
---

# 分部分项工程量清单与计价表汇总

## Overview

从用户提供的Excel文件夹或PDF文件中，自动提取所有"分部分项工程量清单与计价表"数据，按专业分别生成sheet，输出为一个汇总Excel文件。完整保留原始格式（合并单元格、字体、边框、列宽、行高）。

## 触发条件

- 用户提供Excel文件夹路径，要求提取"分部分项工程量清单与计价表"并汇总
- 用户提供PDF文件路径，要求提取"分部分项工程量清单与计价表"并生成Excel
- 用户提到"清单汇总""分部分项汇总""工程量清单计价表"等关键词

## 环境准备

使用前需确保Python环境已安装依赖包：

```bash
# 使用managed Python venv
VENV_PYTHON="C:/Users/70485/.workbuddy/binaries/python/envs/default/Scripts/python.exe"

# 安装依赖（首次使用时）
$VENV_PYTHON -m pip install openpyxl PyMuPDF --quiet
```

## 工作流程

### 步骤1：判断输入类型

- 如果用户提供的是**文件夹路径** → 使用Excel提取脚本
- 如果用户提供的是**PDF文件路径**（.pdf/.PDF） → 使用PDF提取脚本

### 步骤2A：Excel文件夹提取

运行脚本 `scripts/extract_from_excel.py`：

```bash
VENV_PYTHON="C:/Users/70485/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
SCRIPT="C:/Users/70485/.workbuddy/skills/fenbufenxiang-summary/scripts/extract_from_excel.py"

$VENV_PYTHON "$SCRIPT" --input "<用户提供的Excel文件夹路径>" --output "<输出文件路径>"
```

**脚本行为：**
- 递归扫描文件夹下所有 `.xlsx` 文件（跳过 `~$` 临时文件）
- 在每个文件中查找包含"分部分项工程量清单与计价表"的sheet
- 按 `文件夹/单项工程/专业/专业.xlsx` 路径结构解析单项工程和专业名称
- 使用 `copy_sheet()` 完整复制单元格值、字体、边框、填充、对齐、合并单元格、列宽、行高
- sheet命名规则：`单项工程-专业`（如"整修改造工程-装饰工程"）
- 自动处理sheet名超31字符和非法字符

### 步骤2B：PDF文件提取

运行脚本 `scripts/extract_from_pdf.py`：

```bash
VENV_PYTHON="C:/Users/70485/.workbuddy/binaries/python/envs/default/Scripts/python.exe"
SCRIPT="C:/Users/70485/.workbuddy/skills/fenbufenxiang-summary/scripts/extract_from_pdf.py"

$VENV_PYTHON "$SCRIPT" --input "<用户提供的PDF文件路径>" --output "<输出文件路径>"
```

**脚本行为：**
- 使用PyMuPDF扫描所有页面，定位包含"分部分项工程量清单与计价表"的页面
- 通过页面文本中的"工程名称："提取专业分组
- 使用 `page.find_tables()` 检测表格并提取数据
- 自动识别行类型：数据行、分类标题行、本页小计行、合计行
- 处理跨页续行（项目特征文本跨页拼接）
- 按原始Excel的10列结构（A-J）写入，包含：
  - 标题行（A1:J1合并，宋体18pt加粗）
  - 工程名称行、标段名称行
  - 表头行（序号/项目编码/项目名称/项目特征/计量单位/工程数量/金额（元））
  - 数据行（项目名称C:D合并，工程数量G:H合并）
  - 分类行、本页小计行、合计行（合并单元格+边框）
- 列宽与原始Excel一致：A=5.5, B=12, C=7.75, D=5.5, E=19.13, F=7.25, G=6.63, H=1.88, I=9.13, J=10.13
- 边框：A列左侧medium，J列右侧medium，其余thin

### 步骤3：验证输出

脚本运行后，验证输出文件：
- 检查sheet数量是否与专业数量一致
- 检查每个sheet的行数和列数
- 检查合并单元格、字体、边框是否正确

### 步骤4：交付

使用 `present_files` 工具将生成的Excel文件呈现给用户。

## 注意事项

1. **Python路径**：始终使用managed venv路径 `C:/Users/70485/.workbuddy/binaries/python/envs/default/Scripts/python.exe`
2. **openpyxl的page_setup陷阱**：在 `data_only=True` 模式下访问 `page_setup.fitToPage` 会报错（NoneType），需用try/except包裹
3. **PDF工程名称解析**：PDF中的"工程名称："后紧跟的文本即为专业分组依据，格式通常为"单项工程名+专业名"（如"整修改造工程装饰工程"）
4. **sheet名限制**：Excel sheet名最多31字符，不能包含 `\ / ? * [ ]`，脚本会自动截断和替换
5. **输出文件命名**：默认为"分部分项工程量清单与计价表汇总.xlsx"，PDF来源则加"(PDF提取)"后缀
