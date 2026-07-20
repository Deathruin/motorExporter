@echo off
setlocal
cd /d "%~dp0"

python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm --onefile --windowed --name "渗透测试报告生成器" --add-data "模板.docx;." main.py

echo.
echo Build finished. EXE is in dist\
pause
