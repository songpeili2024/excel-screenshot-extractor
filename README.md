<div align="center">

# 📊 Excel Screenshot Extractor

**Turn any table screenshot into an editable Excel file — in seconds.**

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Python 3.8+](https://img.shields.io/badge/Python-3.8+-blue.svg)](https://www.python.org/downloads/)
[![Powered by OpenAI](https://img.shields.io/badge/Powered%20by-OpenAI%20Vision-412991.svg)](https://openai.com)

[English](#features) · [中文文档](#中文说明)

</div>

---

## The Problem

We've all been there:

> 📱 Someone sends you an **Excel screenshot** on WeChat / Slack / Email.
> 😤 You need the actual data, but now you have to **manually retype the entire table**.

This happens millions of times daily in offices worldwide. It's slow, error-prone, and completely unnecessary.

## The Solution

**Excel Screenshot Extractor** uses AI vision to instantly convert table screenshots into editable `.xlsx` files.

```bash
# One command, that's it
python scripts/extract_table.py screenshot.png
```

<table>
<tr>
<th>📥 Input (Screenshot)</th>
<th>📤 Output (.xlsx)</th>
</tr>
<tr>
<td>A photo of a spreadsheet</td>
<td>A real, editable Excel file with all data preserved</td>
</tr>
</table>

## Features

- 🧠 **AI-Powered** — Uses OpenAI Vision API (GPT-4o) for accurate table recognition
- 📐 **Structure Preservation** — Maintains rows, columns, and headers exactly as shown
- 🎯 **Smart Type Detection** — Numbers stay numbers, dates stay dates
- ✨ **Auto-Formatting** — Bold headers, adaptive column widths, clean layout
- 🌐 **Multi-Source** — Works with screenshots from WeChat, Slack, web pages, PDFs, any source
- 🤖 **Agent Integration** — Works as an [OpenClaw](https://github.com/openclaw/openclaw) skill for AI assistant workflows

## Quick Start

### Installation

```bash
pip install openpyxl openai pillow
```

### Usage

```bash
# Basic — outputs to Desktop
python scripts/extract_table.py screenshot.png

# Specify output directory
python scripts/extract_table.py screenshot.png --output ~/Documents

# Custom filename
python scripts/extract_table.py screenshot.png --name "Sales_Data.xlsx"
```

### Environment Setup

```bash
export OPENAI_API_KEY="sk-..."
```

## How It Works

```
Screenshot → Base64 Encode → OpenAI Vision API → JSON Table Data → .xlsx File
```

1. **Image Input** — Accepts PNG, JPG, JPEG, BMP, WebP
2. **AI Recognition** — GPT-4o analyzes the image and extracts structured table data
3. **Data Formatting** — JSON output is parsed and cleaned
4. **Excel Generation** — openpyxl creates a properly formatted `.xlsx` file with:
   - Bold headers (configurable)
   - Adaptive column widths
   - CJK character width support
   - Proper data types

## Python API

```python
from scripts.extract_table import extract_excel_from_screenshot

result = extract_excel_from_screenshot(
    image_path="table_screenshot.png",
    output_dir="./output",
    output_name="report.xlsx"
)

print(result)
# {
#   "success": true,
#   "rows": 15,
#   "cols": 6,
#   "headers": ["Name", "Q1", "Q2", "Q3", "Q4", "Total"],
#   "output_file": "./output/report.xlsx"
# }
```

## OpenClaw Integration

This project doubles as an [OpenClaw](https://github.com/openclaw/openclaw) skill. Install it and your AI assistant can automatically extract tables from any screenshot you share:

**Trigger phrases:**
- "提取这个excel截图"
- "把这个表格截图转成excel"
- "识别图片中的表格数据"
- "extract table from this screenshot"

## Configuration

| Option | Default | Description |
|--------|---------|-------------|
| `OPENAI_API_KEY` | — | Your OpenAI API key (required) |
| `bold_header` | `true` | Bold the header row |
| `auto_width` | `true` | Auto-fit column widths |

## Limitations

- Merged cells are flattened (the value goes to the top-left cell)
- Very large images may exceed Vision API token limits
- Complex nested tables may need manual review
- Requires an OpenAI API key

## Roadmap

- [ ] Batch processing (multiple screenshots at once)
- [ ] Local OCR fallback (PaddleOCR / Tesseract)
- [ ] Merged cell detection and preservation
- [ ] Chart/diagram data extraction
- [ ] Web UI for non-technical users
- [ ] Support for handwritten tables

## Contributing

Contributions are welcome! Please feel free to submit a Pull Request.

1. Fork the repository
2. Create your feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add amazing feature'`)
4. Push to the branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

## License

This project is licensed under the MIT License — see the [LICENSE](LICENSE) file for details.

---

## 中文说明

### 解决什么问题？

在微信、钉钉、飞书等办公场景中，**发送 Excel 截图**是最常见的数据分享方式——方便发送者，却苦了接收者：需要手动重建整个表格。

**Excel 截图提取器**用 AI 视觉能力，一键将表格截图转为可编辑的 `.xlsx` 文件。

### 使用方法

```bash
# 安装依赖
pip install openpyxl openai pillow

# 设置 API Key
export OPENAI_API_KEY="sk-..."

# 提取表格
python scripts/extract_table.py 截图.png
```

### 特性

- 🧠 基于 OpenAI Vision API，识别准确率高
- 📐 保留原始表格结构（行、列、表头）
- 🎯 智能类型推断（数字、日期、文本）
- ✨ 自动格式化（表头加粗、列宽自适应、中文宽度适配）
- 🤖 可作为 OpenClaw 技能，AI 助手自动识别截图中的表格

---

<div align="center">

**Made with ❤️ and AI** · Powered by [OpenAI Vision](https://openai.com) · Built for [OpenClaw](https://github.com/openclaw/openclaw)

</div>
