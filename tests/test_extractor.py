"""
测试 Excel 截图提取器
"""

import sys
import os

# 添加脚本目录到路径
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', 'scripts'))

from extract_table import create_excel_from_data


def test_create_excel():
    """测试 Excel 生成功能"""
    
    # 模拟提取的数据
    mock_data = {
        "success": True,
        "headers": ["产品名称", "数量", "单价", "总价", "备注"],
        "data": [
            ["产品A", 100, 25.5, 2550, ""],
            ["产品B", 50, 30.0, 1500, "急件"],
            ["产品C", 200, 15.8, 3160, "待确认"],
            ["产品D", 75, 42.3, 3172.5, ""],
        ],
        "has_header": True
    }
    
    # 使用当前工作目录
    output_path = os.path.join(os.getcwd(), "test_output.xlsx")
    
    result = create_excel_from_data(
        data=mock_data,
        output_path=output_path,
        bold_header=True,
        auto_width=True
    )
    
    print(f"[OK] 测试文件已生成: {result}")
    
    # 验证文件存在
    if os.path.exists(output_path):
        print(f"[OK] 文件验证成功")
        print(f"   行数: {len(mock_data['data'])} + 1 行表头")
        print(f"   列数: {len(mock_data['headers'])}")
        return True
    else:
        print("[ERROR] 文件未生成")
        return False


if __name__ == "__main__":
    success = test_create_excel()
    sys.exit(0 if success else 1)
