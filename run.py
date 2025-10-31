#!/usr/bin/env python3
"""
签证资料收集系统启动脚本
"""

import sys
import os

# 添加当前目录到Python路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

try:
    from main_app import main

    if __name__ == "__main__":
        print("启动签证资料收集系统...")
        main()

except ImportError as e:
    print(f"导入错误: {e}")
    print("请确保所有必要的模块都已正确安装")
    sys.exit(1)

except Exception as e:
    print(f"程序运行错误: {e}")
    sys.exit(1)