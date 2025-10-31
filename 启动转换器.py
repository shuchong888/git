#!/usr/bin/env python3
"""
数据格式转换器启动脚本
"""

import sys
import os

# 添加当前目录到Python路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

try:
    from data_format_converter import main

    if __name__ == "__main__":
        print("启动数据格式转换器...")
        print("主要功能: Excel文件转JSON格式")
        print("支持格式: 签证材料配置、客人数据")
        print("=" * 50)
        main()

except ImportError as e:
    print(f"导入错误: {e}")
    print("请确保所有必要的模块都已正确安装")
    print("如果缺少openpyxl，请运行: pip install openpyxl")
    sys.exit(1)

except Exception as e:
    print(f"程序运行错误: {e}")
    sys.exit(1)