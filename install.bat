
@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo =====================================
echo   HTML 教学课件工具 - 环境安装
echo =====================================

echo.
echo [1/3] 安装 Python 依赖...
py -m pip install -r requirements.txt

if errorlevel 1 (
    echo Python 依赖安装失败！
    pause
    exit /b 1
)

echo.
echo [2/3] 安装 Playwright Chromium...
py -m playwright install chromium

if errorlevel 1 (
    echo Chromium 安装失败！
    pause
    exit /b 1
)

echo.
echo [3/3] 检查安装...
py -c "import requests, PIL, bs4, playwright, pptx; print('Python 依赖检查通过！')"

if errorlevel 1 (
    echo 依赖检查失败！
    pause
    exit /b 1
)

echo.
echo =====================================
echo   安装完成！
echo =====================================
pause
