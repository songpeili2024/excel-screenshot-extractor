# Excel 截图提取器

自动识别 Excel/表格截图，提取数据并生成可编辑的 .xlsx 文件。

## 安装

```bash
pip install openpyxl openai pillow
```

## 使用方法

### 1. 命令行使用

```bash
# 基本用法
python scripts/extract_table.py 截图.png

# 指定输出目录
python scripts/extract_table.py 截图.png --output ~/Documents

# 指定文件名
python scripts/extract_table.py 截图.png --name "销售数据.xlsx"
```

### 2. 在 OpenClaw 中使用

发送 Excel 截图给 Agent，自动识别并生成 Excel 文件。

或使用指令：
- "提取这个excel截图"
- "把这个表格截图转成excel"
- "识别图片中的表格数据"

## 示例

### 输入
一张包含销售数据表格的截图

### 输出
自动生成 `extracted_table_20260616.xlsx` 文件，包含：
- 完整的表格数据
- 自动识别的表头（加粗）
- 自适应列宽

## 配置

支持通过环境变量配置：
- `OPENAI_API_KEY`: OpenAI API Key

## 注意事项

- 支持常见图片格式：PNG, JPG, JPEG, BMP
- 复杂表格（合并单元格）可能需要人工校验
- 需要 OpenAI API 访问权限
