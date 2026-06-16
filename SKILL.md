---
name: excel-screenshot-extractor
description: |
  从 Excel 截图中自动识别并提取表格数据，生成可编辑的 .xlsx 文件。
  解决日常工作中"截图发数据、接收方手动重建表格"的低效问题。
  
  触发词：提取excel截图、识别表格截图、截图转excel、图片转表格、
         excel screenshot、extract table from image、图片表格识别
  
  支持场景：
  1. 微信/钉钉/飞书收到的 Excel 截图
  2. 网页上的表格截图
  3. PDF 中的表格截图
  4. 任何包含表格结构的图片
keywords:
  - excel截图
  - 表格截图
  - 截图转excel
  - 图片转表格
  - 表格识别
  - OCR表格
  - extract excel
  - screenshot to excel
  - image to table
metadata:
  openclaw:
    emoji: "📊"
---

# Excel 截图提取器

## 功能说明

自动识别 Excel/表格截图，提取数据并生成 .xlsx 文件，避免手动重建表格。

## 使用方式

### 方式1：直接发送截图
用户发送图片时，Agent 自动检测是否为表格截图，若是则：
1. 提取表格结构和数据
2. 生成 .xlsx 文件
3. 发送文件给用户

### 方式2：明确指令
- "提取这个excel截图的数据"
- "把这个表格截图转成excel"
- "识别图片中的表格"

## 技术方案

### 方案1：OpenAI Vision API（推荐）
使用 GPT-4o/GPT-4.1 的视觉能力识别表格：

```bash
# 调用 OpenAI Vision API
python scripts/extract_table.py --image <图片路径> --output <输出路径>
```

**优点**：
- 无需本地安装 OCR
- 支持复杂表格（合并单元格、复杂格式）
- 理解语义，处理模糊/遮挡

**缺点**：
- 需要 API key
- 大图可能超 token 限制

### 方案2：本地 OCR（备选）
使用 PaddleOCR / Tesseract + 表格结构识别：

```bash
# 使用 PaddleOCR
python scripts/extract_table_local.py --image <图片路径> --output <输出路径>
```

**优点**：
- 免费、离线可用
- 处理速度快

**缺点**：
- 需要安装依赖
- 复杂表格识别率较低

## 工作流程

```
图片输入 → 表格检测 → 数据提取 → 格式化 → 生成.xlsx → 返回文件
   ↓           ↓           ↓         ↓         ↓
 图片路径   是否为表格   OCR识别   数据清洗   openpyxl写入
```

## 输出格式

生成的 Excel 文件：
- 保留原始表格结构（行、列）
- 自动推断数据类型（数字、日期、文本）
- 表头加粗（可选）
- 自适应列宽

## 示例

### 输入
微信收到的 Excel 截图（包含销售数据表格）

### 输出
```python
# extract_result.json
{
  "success": true,
  "rows": 10,
  "cols": 5,
  "headers": ["产品名称", "数量", "单价", "总价", "备注"],
  "data": [
    ["产品A", 100, 25.5, 2550, ""],
    ["产品B", 50, 30.0, 1500, "急件"],
    ...
  ],
  "output_file": "extracted_table_20260616.xlsx"
}
```

## 配置项

在 `config.json` 中配置：

```json
{
  "ocr_method": "openai",  // openai 或 local
  "output_dir": "~/Desktop",
  "auto_detect": true,     // 是否自动检测图片中的表格
  "bold_header": true,     // 表头是否加粗
  "auto_width": true       // 是否自适应列宽
}
```

## 依赖

- OpenAI API（推荐）或 PaddleOCR
- Python 3.8+
- openpyxl（Excel 生成）
- Pillow（图片处理）

## 安装

```bash
# 安装依赖
pip install openpyxl pillow

# 如果使用 OpenAI Vision
pip install openai

# 如果使用本地 OCR
pip install paddleocr paddlepaddle
```
