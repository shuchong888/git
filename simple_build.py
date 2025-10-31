#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Simple build script for visa tracker application
"""

import os
import sys
import subprocess
import shutil

def main():
    print("=" * 50)
    print("    签证资料收集系统打包工具")
    print("=" * 50)

    # Check if run.py exists
    if not os.path.exists("run.py"):
        print("Error: run.py not found")
        input("Press Enter to exit...")
        return

    try:
        # Install PyInstaller if not present
        print("Checking PyInstaller...")
        try:
            import PyInstaller
            print("PyInstaller already installed")
        except ImportError:
            print("Installing PyInstaller...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])

        # Clean previous builds
        print("Cleaning previous builds...")
        for dir_name in ["build", "dist"]:
            if os.path.exists(dir_name):
                shutil.rmtree(dir_name)

        # Build executable
        print("Building executable...")
        cmd = [
            sys.executable, "-m", "PyInstaller",
            "--onefile",
            "--windowed",
            "--name=VisaTracker",
            "--add-data=holidays.json;.",
            "--add-data=workdays.json;.",
            "--add-data=system_config.json;.",
            "--add-data=visa_types_config.json;.",
            "--add-data=visa_materials_data.json;.",
            "run.py"
        ]

        subprocess.check_call(cmd)

        if os.path.exists("dist/VisaTracker.exe"):
            print("SUCCESS: Executable created at dist/VisaTracker.exe")
        else:
            print("ERROR: Executable not found")

    except Exception as e:
        print(f"Error: {e}")

    input("Press Enter to exit...")

if __name__ == "__main__":
    main()