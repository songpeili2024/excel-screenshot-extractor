#!/usr/bin/env python3
"""
Excel 截图提取器 - 核心脚本
从图片中识别表格并生成 .xlsx 文件
"""

import argparse
import base64
import json
import os
import sys
from datetime import datetime
from pathlib import Path
from typing import Optional

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    print("请安装 openpyxl: pip install openpyxl")
    sys.exit(1)

try:
    from openai import OpenAI
except ImportError:
    print("请安装 openai: pip install openai")
    sys.exit(1)


def encode_image(image_path: str) -> str:
    """将图片编码为 base64"""
    with open(image_path, "rb") as f:
        return base64.b64encode(f.read()).decode("utf-8")


def extract_table_with_vision(
    image_path: str,
    api_key: Optional[str] = None,
    model: str = "gpt-4o"
) -> dict:
    """
    使用 OpenAI Vision API 提取表格数据
    
    Args:
        image_path: 图片路径
        api_key: OpenAI API key（可从环境变量获取）
        model: 使用的模型
    
    Returns:
        包含表格数据的字典
    """
    client = OpenAI(api_key=api_key or os.getenv("OPENAI_API_KEY"))
    
    # 编码图片
    base64_image = encode_image(image_path)
    
    # 构造提示词
    prompt = """请仔细分析这张图片，提取其中的表格数据。

要求：
1. 识别表格的每一行和每一列
2. 保留原始表格结构
3. 正确识别表头（如果有）
4. 数字保持数字格式，文本保持文本格式
5. 空单元格用空字符串表示

请以 JSON 格式返回，格式如下：
{
  "success": true,
  "headers": ["列1", "列2", ...],
  "data": [
    ["行1数据1", "行1数据2", ...],
    ["行2数据1", "行2数据2", ...],
    ...
  ],
  "has_header": true/false
}

如果图片中没有表格，返回：
{
  "success": false,
  "message": "未检测到表格"
}

只返回 JSON，不要有其他内容。"""

    # 调用 API
    response = client.chat.completions.create(
        model=model,
        messages=[
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/jpeg;base64,{base64_image}"
                        }
                    }
                ]
            }
        ],
        max_tokens=4096
    )
    
    # 解析返回
    content = response.choices[0].message.content
    
    # 提取 JSON（可能被 ```json 包裹）
    if "```json" in content:
        content = content.split("```json")[1].split("```")[0].strip()
    elif "```" in content:
        content = content.split("```")[1].split("```")[0].strip()
    
    try:
        result = json.loads(content)
        return result
    except json.JSONDecodeError:
        return {
            "success": False,
            "message": f"解析失败: {content[:200]}"
        }


def create_excel_from_data(
    data: dict,
    output_path: str,
    bold_header: bool = True,
    auto_width: bool = True
) -> str:
    """
    从提取的数据生成 Excel 文件
    
    Args:
        data: 提取的表格数据
        output_path: 输出文件路径
        bold_header: 是否加粗表头
        auto_width: 是否自适应列宽
    
    Returns:
        生成的文件路径
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "提取数据"
    
    headers = data.get("headers", [])
    rows = data.get("data", [])
    has_header = data.get("has_header", True)
    
    # 写入表头
    if headers and has_header:
        ws.append(headers)
        if bold_header:
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center")
        start_row = 2
    else:
        start_row = 1
    
    # 写入数据
    for row in rows:
        ws.append(row)
    
    # 自适应列宽
    if auto_width:
        for col_idx, column in enumerate(ws.columns, 1):
            max_length = 0
            column_letter = get_column_letter(col_idx)
            for cell in column:
                try:
                    if cell.value:
                        cell_length = len(str(cell.value))
                        # 中文宽度计算
                        chinese_count = sum(1 for c in str(cell.value) if '\u4e00' <= c <= '\u9fff')
                        cell_length = cell_length + chinese_count * 0.8
                        max_length = max(max_length, cell_length)
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)  # 最大50
            ws.column_dimensions[column_letter].width = adjusted_width
    
    # 保存文件
    wb.save(output_path)
    return output_path


def extract_excel_from_screenshot(
    image_path: str,
    output_dir: Optional[str] = None,
    output_name: Optional[str] = None,
    api_key: Optional[str] = None
) -> dict:
    """
    主函数：从截图提取 Excel
    
    Args:
        image_path: 图片路径
        output_dir: 输出目录（默认桌面）
        output_name: 输出文件名（默认自动生成）
        api_key: OpenAI API key
    
    Returns:
        处理结果
    """
    # 检查文件
    if not os.path.exists(image_path):
        return {"success": False, "message": f"文件不存在: {image_path}"}
    
    # 设置输出路径
    if output_dir is None:
        output_dir = os.path.join(os.path.expanduser("~"), "Desktop")
    
    if output_name is None:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_name = f"extracted_table_{timestamp}.xlsx"
    
    output_path = os.path.join(output_dir, output_name)
    
    print(f"正在分析图片: {image_path}")
    
    # 提取表格数据
    result = extract_table_with_vision(image_path, api_key)
    
    if not result.get("success"):
        return {
            "success": False,
            "message": result.get("message", "提取失败")
        }
    
    print(f"识别到 {len(result.get('data', []))} 行数据")
    
    # 生成 Excel
    create_excel_from_data(result, output_path)
    
    return {
        "success": True,
        "rows": len(result.get("data", [])),
        "cols": len(result.get("headers", [])),
        "headers": result.get("headers", []),
        "output_file": output_path,
        "message": f"成功提取并生成 Excel 文件: {output_path}"
    }


def main():
    parser = argparse.ArgumentParser(description="从 Excel 截图提取数据并生成 .xlsx 文件")
    parser.add_argument("image", help="图片路径")
    parser.add_argument("--output", "-o", help="输出目录（默认桌面）")
    parser.add_argument("--name", "-n", help="输出文件名")
    parser.add_argument("--api-key", help="OpenAI API Key（或设置 OPENAI_API_KEY 环境变量）")
    
    args = parser.parse_args()
    
    result = extract_excel_from_screenshot(
        image_path=args.image,
        output_dir=args.output,
        output_name=args.name,
        api_key=args.api_key
    )
    
    print(json.dumps(result, ensure_ascii=False, indent=2))
    
    return 0 if result["success"] else 1


if __name__ == "__main__":
    sys.exit(main())
