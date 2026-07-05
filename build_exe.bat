@echo off
chcp 65001 >nul
cd /d "%~dp0"

REM 如果尚未安装 PyInstaller，请先执行：pip install pyinstaller

pyinstaller --onefile --windowed --name ExcelCompareTool gui_compare.py

echo 打包完成，exe 位于 dist\ExcelCompareTool.exe
pause
