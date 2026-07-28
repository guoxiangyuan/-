@echo off
chcp 65001 >nul
title 编译 Excel 简繁转换工具

echo ================================================
echo   Excel 简繁转换工具 - 编译脚本
echo ================================================
echo.

:: 检查 Python
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [错误] 未找到 Python！请先安装 Python 3.8+
    echo 下载地址: https://www.python.org/downloads/
    echo 安装时请勾选 "Add Python to PATH"
    echo.
    pause
    exit /b 1
)

echo [1/3] 安装依赖库...
python -m pip install openpyxl zhconv pyinstaller -q --disable-pip-version-check
if %errorlevel% neq 0 (
    echo [错误] 依赖安装失败，请检查网络连接
    pause
    exit /b 1
)
echo        依赖安装完成！

echo.
echo [2/3] 编译 EXE 文件（需要几分钟）...
pyinstaller --onefile --console --name "ExcelConverter" ^
    --hidden-import openpyxl ^
    --hidden-import zhconv ^
    --collect-data zhconv ^
    --clean ^
    excel_converter.py

if %errorlevel% neq 0 (
    echo [错误] 编译失败！
    pause
    exit /b 1
)

echo.
echo [3/3] 整理输出目录...
if exist "dist\ExcelConverter.exe" (
    ren "dist\ExcelConverter.exe" "Excel简繁转换工具.exe"
)
if not exist "dist\input" mkdir "dist\input"
if not exist "dist\output" mkdir "dist\output"

echo.
echo ================================================
echo   编译成功！
echo.
echo   EXE 文件: dist\Excel简繁转换工具.exe
echo.
echo   使用说明:
echo   1. 将 dist 文件夹复制到任意位置
echo   2. 将要转换的 .xlsx/.xls 放入 input 文件夹
echo   3. 双击 "Excel简繁转换工具.exe" 运行
echo   4. 转换后的文件在 output 文件夹中
echo ================================================
echo.
pause
