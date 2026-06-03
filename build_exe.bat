@echo off
chcp 65001 >nul
title 打包 EM_AUTO.py 为 EXE (快速模式)
echo.
echo ========================================
echo   EM自动化脚本 - EXE 打包工具 v2
echo   快速打包模式 (~1-2 分钟)
echo ========================================
echo.

:: 检查 Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未找到 Python，请先安装 Python 3.10+
    pause
    exit /b 1
)

:: 安装 PyInstaller（如果需要）
pip show pyinstaller >nul 2>&1
if errorlevel 1 (
    echo [1/3] 正在安装 PyInstaller...
    pip install pyinstaller --quiet
) else (
    echo [1/3] ✅ PyInstaller 已就绪
)

:: 执行快速打包
echo.
echo [2/3] 开始打包 EXE（目录模式，速度快）...
echo     预计 1-3 分钟...
echo.

pyinstaller --noconfirm ^
    --onedir ^
    --windowed ^
    --name "EM_Automated_Scripts" ^
    --hidden-import "playwright" ^
    --hidden-import "playwright.sync_api" ^
    --hidden-import "pandas" ^
    --hidden-import "openpyxl" ^
    --hidden-import "schedule" ^
    --hidden-import "pyautogui" ^
    --hidden-import "pygetwindow" ^
    --hidden-import "PIL" ^
    EM_AUTO.py

if errorlevel 1 (
    echo.
    echo [错误] 打包失败！请检查上方错误信息
    pause
    exit /b 1
)

:: 复制辅助文件到输出目录
echo.
echo [3/3] 复制辅助文件...
copy "requirements.txt" "dist\EM_Automated_Scripts\" >nul 2>&1
copy "README.md" "dist\EM_Automated_Scripts\" >nul 2>&1
copy "edge.bat" "dist\EM_Automated_Scripts\" >nul 2>&1

:: 创建启动脚本
(
echo @echo off
echo title EM自动化脚本
echo cd /d "%%~dp0"
echo start /b "" "EM_Automated_Scripts.exe" %%*
echo exit
) > "dist\EM_Automated_Scripts\启动EM自动化脚本.bat"

:: 创建 ZIP 打包工具
(
echo @echo off
echo title 打包为ZIP
echo cd /d "%%~dp0"
echo powershell Compress-Archive -Path ".\*" -DestinationPath "..\EM_Automated_Scripts.zip" -Force
echo echo ✅ 已生成: ..\EM_Automated_Scripts.zip
echo pause
) > "dist\EM_Automated_Scripts\打包为ZIP.bat"

echo.
echo ========================================
echo   ✅ 打包成功！
echo ========================================
echo.
echo   输出路径: dist\EM_Automated_Scripts\
echo   ┌─────────────────────────────────────┐
echo   │  dist\EM_Automated_Scripts\         │
echo   │  ├─ EM_Automated_Scripts.exe  ← 主程序 │
echo   │  ├_internal\                  ← 依赖库  │
echo   │  ├─ 启动EM自动化脚本.bat       ← 双击运行 │
echo   │  ├─ edge.bat                   ← Edge调试  │
echo   │  └─ README.md                         │
echo   └─────────────────────────────────────┘
echo.
echo   使用方式:
echo   方式一: 双击 "启动EM自动化脚本.bat"
echo   方式二: 直接双击 "EM_Automated_Scripts.exe"
echo   分发时: 运行 "打包为ZIP.bat" 生成压缩包发送即可
echo.
pause
