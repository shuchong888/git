#!/usr/bin/env python3
"""
签证资料收集系统打包脚本
将项目打包成独立的Windows可执行文件
"""

import os
import sys
import shutil
import subprocess

def check_requirements():
    """检查打包所需的工具"""
    print("检查打包环境...")
    
    try:
        import PyInstaller
        print("✓ PyInstaller 已安装")
    except ImportError:
        print("正在安装 PyInstaller...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
        print("✓ PyInstaller 安装完成")

def build_executable():
    """构建可执行文件"""
    print("
开始构建可执行文件...")
    
    # 清理之前的构建
    dirs_to_clean = ["build", "dist", "__pycache__"]
    for dir_name in dirs_to_clean:
        if os.path.exists(dir_name):
            shutil.rmtree(dir_name)
    
    # 运行PyInstaller
    try:
        subprocess.check_call([
            sys.executable, "-m", "PyInstaller", 
            "--onefile",
            "--windowed",
            "--name=签证资料收集系统",
            "--add-data=holidays.json;.",
            "--add-data=workdays.json;.",
            "--add-data=system_config.json;.",
            "--add-data=visa_types_config.json;.",
            "--add-data=visa_materials_data.json;.",
            "--hidden-import=pandas",
            "--hidden-import=openpyxl",
            "--hidden-import=tkinter",
            "--hidden-import=tkinter.ttk",
            "--hidden-import=tkinter.filedialog",
            "--hidden-import=pyperclip",
            "run.py"
        ])
        print("✓ 可执行文件构建成功")
        return True
    except subprocess.CalledProcessError as e:
        print(f"✗ 构建失败: {e}")
        return False

def create_readme():
    """创建说明文件"""
    readme_content = """# 签证资料收集系统 v1.0

## 系统简介
这是一个用于管理签证资料收集的桌面应用程序。

## 使用方法
1. 双击 `签证资料收集系统.exe` 启动程序
2. 首次运行会自动创建示例数据

## 注意事项
- 请勿删除程序目录下的 `.json` 配置文件
- 建议定期备份数据文件
"""
    
    with open("README.md", "w", encoding="utf-8") as f:
        f.write(readme_content)
    print("✓ 说明文件已创建")

def main():
    print("=" * 50)
    print("    签证资料收集系统 - Windows打包工具")
    print("=" * 50)
    
    if not os.path.exists("run.py"):
        print("✗ 错误：未找到 run.py 文件")
        input("按回车键退出...")
        return
    
    try:
        check_requirements()
        create_readme()
        
        if build_executable():
            print("
" + "=" * 50)
            print("          打包完成！")
            print("=" * 50)
            print("
可执行文件位于: dist/签证资料收集系统.exe")
            print("用户可以直接运行此文件")
        else:
            print("
✗ 打包失败")
    
    except Exception as e:
        print(f"
✗ 错误: {e}")
    
    input("
按回车键退出...")

if __name__ == "__main__":
    main()
