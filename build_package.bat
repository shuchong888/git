@echo off
chcp 65001 > nul
echo ========================================
echo    签证资料收集系统 - Windows打包工具
echo ========================================
echo.

echo 检查运行环境...
if not exist "run.py" (
    echo 错误：未找到 run.py 文件
    echo 请在项目根目录下运行此脚本
    pause
    exit /b 1
)

echo 正在检查 PyInstaller...
python -c "import PyInstaller" 2>nul
if errorlevel 1 (
    echo 正在安装 PyInstaller...
    python -m pip install pyinstaller
    if errorlevel 1 (
        echo PyInstaller 安装失败
        pause
        exit /b 1
    )
)

echo ✓ PyInstaller 已准备就绪
echo.

echo 开始打包应用程序...
echo.

rem 清理之前的构建
if exist "build" rmdir /s /q "build"
if exist "dist" rmdir /s /q "dist"

rem 使用 PyInstaller 打包
python -m PyInstaller ^
    --onefile ^
    --windowed ^
    --name="签证资料收集系统" ^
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
    echo ✗ 打包失败！
    echo 请检查错误信息
    pause
    exit /b 1
)

echo.
echo ========================================
echo          打包完成！
echo ========================================
echo.

if exist "dist\签证资料收集系统.exe" (
    echo ✓ 可执行文件已生成: dist\签证资料收集系统.exe
    echo.

    rem 创建发布目录
    if exist "visa_tracker_release" rmdir /s /q "visa_tracker_release"
    mkdir "visa_tracker_release"

    rem 复制文件到发布目录
    copy "dist\签证资料收集系统.exe" "visa_tracker_release\" >nul
    echo ✓ 复制可执行文件到发布目录

    rem 创建使用说明
    echo # 签证资料收集系统 v1.0 > "visa_tracker_release\使用说明.txt"
    echo. >> "visa_tracker_release\使用说明.txt"
    echo 这是一个用于管理签证资料收集的桌面应用程序。 >> "visa_tracker_release\使用说明.txt"
    echo. >> "visa_tracker_release\使用说明.txt"
    echo 使用方法： >> "visa_tracker_release\使用说明.txt"
    echo 1. 双击"签证资料收集系统.exe"启动程序 >> "visa_tracker_release\使用说明.txt"
    echo 2. 首次运行会自动创建示例数据 >> "visa_tracker_release\使用说明.txt"
    echo. >> "visa_tracker_release\使用说明.txt"
    echo 注意事项： >> "visa_tracker_release\使用说明.txt"
    echo - 程序数据将保存在程序目录下 >> "visa_tracker_release\使用说明.txt"
    echo - 请勿删除.json配置文件 >> "visa_tracker_release\使用说明.txt"
    echo - 建议定期备份数据文件 >> "visa_tracker_release\使用说明.txt"

    echo ✓ 创建使用说明

    rem 创建启动脚本
    echo @echo off > "visa_tracker_release\启动程序.bat"
    echo chcp 65001 ^> nul >> "visa_tracker_release\启动程序.bat"
    echo echo 正在启动签证资料收集系统... >> "visa_tracker_release\启动程序.bat"
    echo start "" "签证资料收集系统.exe" >> "visa_tracker_release\启动程序.bat"

    echo ✓ 创建启动脚本

    echo.
    echo 发布包已准备完成！
    echo 发布目录：visa_tracker_release
    echo.
    echo 用户只需将 visa_tracker_release 目录复制到任意位置即可使用
    echo.

    rem 询问是否打开发布目录
    set /p choice="是否打开发布目录？(Y/N): "
    if /i "%choice%"=="Y" (
        explorer "visa_tracker_release"
    )

) else (
    echo ✗ 未找到生成的可执行文件
)

echo.
pause