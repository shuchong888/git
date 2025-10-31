@echo off
chcp 65001 > nul
echo ========================================
echo    签证资料收集系统 - 完整打包工具
echo ========================================
echo.

echo 检查运行环境...
if not exist "run.py" (
    echo 错误：未找到 run.py 文件
    echo 请在项目根目录下运行此脚本
    pause
    exit /b 1
)

echo 正在检查依赖环境...
python -c "import PyInstaller" 2>nul
if errorlevel 1 (
    echo 正在安装 PyInstaller...
    python -m pip install pyinstaller
    if errorlevel 1 (
        echo PyInstaller 安装失败，请检查网络连接
        pause
        exit /b 1
    )
)

echo ✓ 环境检查通过
echo.

echo 开始打包应用程序...
echo.

rem 清理之前的构建
if exist "build" rmdir /s /q "build"
if exist "dist" rmdir /s /q "dist"
if exist "visa_tracker_release" rmdir /s /q "visa_tracker_release"

echo 使用 PyInstaller 构建可执行文件...
python -m PyInstaller ^
    --onefile ^
    --windowed ^
    --name="VisaTracker" ^
    --add-data="holidays.json;." ^
    --add-data="workdays.json;." ^
    --add-data="system_config.json;." ^
    --add-data="visa_types_config.json;." ^
    --add-data="visa_materials_data.json;." ^
    --hidden-import="pandas" ^
    --hidden-import="openpyxl" ^
    --hidden-import="tkinter" ^
    --hidden-import="tkinter.ttk" ^
    --hidden-import="tkinter.filedialog" ^
    --hidden-import="tkinter.messagebox" ^
    --hidden-import="pyperclip" ^
    run.py

if errorlevel 1 (
    echo.
    echo ✗ 构建失败！
    pause
    exit /b 1
)

if not exist "dist\VisaTracker.exe" (
    echo ✗ 可执行文件未生成
    pause
    exit /b 1
)

echo ✓ 可执行文件构建成功
echo.

echo 创建发布包...
mkdir "visa_tracker_release"

rem 复制主程序
copy "dist\VisaTracker.exe" "visa_tracker_release\" >nul
echo ✓ 复制主程序

rem 复制配置文件
copy "holidays.json" "visa_tracker_release\" >nul 2>&1
copy "workdays.json" "visa_tracker_release\" >nul 2>&1
copy "system_config.json" "visa_tracker_release\" >nul 2>&1
copy "visa_types_config.json" "visa_tracker_release\" >nul 2>&1
copy "visa_materials_data.json" "visa_tracker_release\" >nul 2>&1
echo ✓ 复制配置文件

rem 创建脚本文件（已在之前创建，这里直接复制）
echo @echo off > "visa_tracker_release\启动程序.bat"
echo chcp 65001 ^> nul >> "visa_tracker_release\启动程序.bat"
echo title 签证资料收集系统 >> "visa_tracker_release\启动程序.bat"
echo echo 正在启动签证资料收集系统... >> "visa_tracker_release\启动程序.bat"
echo start "" "VisaTracker.exe" >> "visa_tracker_release\启动程序.bat"

echo ✓ 创建启动脚本

rem 创建安装脚本（简化版）
echo @echo off > "visa_tracker_release\安装程序.bat"
echo chcp 65001 ^> nul >> "visa_tracker_release\安装程序.bat"
echo echo 正在创建桌面快捷方式... >> "visa_tracker_release\安装程序.bat"
echo set "desktop=%%USERPROFILE%%\Desktop" >> "visa_tracker_release\安装程序.bat"
echo powershell -Command "$WshShell = New-Object -comObject WScript.Shell; $Shortcut = $WshShell.CreateShortcut('%%desktop%%\签证资料收集系统.lnk'); $Shortcut.TargetPath = '%%~dp0VisaTracker.exe'; $Shortcut.WorkingDirectory = '%%~dp0'; $Shortcut.Save()" >> "visa_tracker_release\安装程序.bat"
echo echo ✓ 桌面快捷方式创建完成 >> "visa_tracker_release\安装程序.bat"
echo pause >> "visa_tracker_release\安装程序.bat"

echo ✓ 创建安装脚本

rem 创建使用说明
echo # 签证资料收集系统 v1.0 > "visa_tracker_release\使用说明.txt"
echo. >> "visa_tracker_release\使用说明.txt"
echo 这是一个用于管理签证资料收集的桌面应用程序。 >> "visa_tracker_release\使用说明.txt"
echo. >> "visa_tracker_release\使用说明.txt"
echo 使用方法： >> "visa_tracker_release\使用说明.txt"
echo 1. 双击 VisaTracker.exe 启动程序 >> "visa_tracker_release\使用说明.txt"
echo 2. 或运行 安装程序.bat 创建快捷方式 >> "visa_tracker_release\使用说明.txt"
echo. >> "visa_tracker_release\使用说明.txt"
echo 注意事项： >> "visa_tracker_release\使用说明.txt"
echo - 程序数据保存在程序目录下 >> "visa_tracker_release\使用说明.txt"
echo - 请勿删除.json配置文件 >> "visa_tracker_release\使用说明.txt"
echo - 建议定期备份数据文件 >> "visa_tracker_release\使用说明.txt"

echo ✓ 创建使用说明

echo.
echo ========================================
echo          打包完成！
echo ========================================
echo.
echo 发布包内容：
dir "visa_tracker_release" /B
echo.
echo 发布目录：visa_tracker_release
echo.
echo 用户使用步骤：
echo 1. 将 visa_tracker_release 目录复制到任意位置
echo 2. 运行 安装程序.bat 创建桌面快捷方式
echo 3. 双击桌面快捷方式或直接运行 VisaTracker.exe
echo.
echo 是否打开发布目录？
set /p choice="输入 Y 打开目录 (直接回车跳过): "
if /i "%choice%"=="Y" (
    explorer "visa_tracker_release"
)

echo.
echo 打包完成！可以将 visa_tracker_release 目录分发给用户。
echo.
pause