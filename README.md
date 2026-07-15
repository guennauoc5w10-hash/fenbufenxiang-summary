# 分部分项工程量清单与计价表汇总工具

从 Excel 文件夹或 PDF 文件中自动提取"分部分项工程量清单与计价表"，按单位工程/单项工程/专业分别生成 Sheet，汇总为一个 Excel 文件，完整保留原始格式（合并单元格、字体、边框、列宽、行高）。

## 功能特点

- **双数据源支持**：Excel 文件夹 + PDF 文件
- **格式完整保留**：合并单元格、字体、边框、对齐、列宽、行高
- **自动专业分组**：按工程名称自动识别专业并分 Sheet 展示
- **跨页续行处理**：PDF 中跨页的项目特征文本自动拼接
- **命令行参数化**：支持任意输入/输出路径

## 环境要求

- Python 3.10+
- 依赖包：`openpyxl`、`PyMuPDF`

```bash
pip install openpyxl PyMuPDF
```

## 使用方法

### 从 Excel 文件夹提取

适用于已有一组按 `单项工程/专业/专业.xlsx` 结构组织的 Excel 文件。

```bash
python scripts/extract_from_excel.py --input <Excel文件夹路径> --output <输出文件路径>
```

**示例：**
```bash
python scripts/extract_from_excel.py --input ./Excel --output ./汇总表.xlsx
```

**文件夹结构要求：**
```
Excel/
├── 单项工程A/
│   ├── 专业1/
│   │   └── 专业1.xlsx    # 包含"分部分项工程量清单与计价表"sheet
│   └── 专业2/
│       └── 专业2.xlsx
└── 单项工程B/
    └── 专业X/
        └── 专业X.xlsx
```

### 从 PDF 文件提取

适用于只有一个完整 PDF 文件（含所有专业的分部分项表）的场景。

```bash
python scripts/extract_from_pdf.py --input <PDF文件路径> --output <输出文件路径> [--bid-name <标段名称>]
```

**示例：**
```bash
python scripts/extract_from_pdf.py --input ./工程文件.PDF --output ./汇总表.xlsx --bid-name "XX工程施工总承包"
```

## 输出格式

每个专业生成一个独立 Sheet，Sheet 命名规则：`单项工程-专业`（如"整修改造工程-装饰工程"）。

### Sheet 结构（10列 A-J）

| 列 | 内容 | 说明 |
|----|------|------|
| A | 序号 | 1, 2, 3... |
| B | 项目编码 | 如 010101001001 |
| C-D | 项目名称 | 合并单元格 |
| E | 项目特征 | 多行文本 |
| F | 计量单位 | m, m², m³, t, 项... |
| G-H | 工程数量 | 合并单元格 |
| I | 综合单价 | 金额（元） |
| J | 合价 | 金额（元） |

### 特殊行类型

- **分类标题行**：如"1.1 土石方工程"
- **本页小计行**：每页数据小计
- **合计行**：全部数据合计

## 技术细节

- Excel 提取使用 `openpyxl` 的 `copy.copy()` 完整复制单元格样式
- PDF 提取使用 `PyMuPDF (fitz)` 的 `page.find_tables()` 检测表格
- 自动处理 openpyxl 在 `data_only=True` 模式下 `page_setup` 的 NoneType 问题
- Sheet 名自动截断至 31 字符并替换非法字符

## 文件结构

```
fenbufenxiang-summary/
├── SKILL.md                        # WorkBuddy Skill 定义文件
├── README.md                       # 本文件
├── LICENSE                         MIT 协议
├── scripts/
│   ├── extract_from_excel.py       # Excel 文件夹提取脚本
│   └── extract_from_pdf.py         # PDF 文件提取脚本
└── references/
    └── technical_notes.md          # 技术参考文档
```

## 作为 WorkBuddy Skill 使用

本工具同时也是 [WorkBuddy](https://www.codebuddy.cn/) 的 Skill。将整个文件夹放入 `~/.workbuddy/skills/` 目录即可自动加载，在对话中提到"分部分项工程量清单计价表汇总"等关键词时自动触发。

## License

MIT License - 详见 [LICENSE](LICENSE)
