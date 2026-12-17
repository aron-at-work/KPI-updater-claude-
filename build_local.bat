@echo off
rem Optional: build the .exe on a Windows PC that has Python installed.
python -m pip install -r requirements.txt
python -m PyInstaller --onefile --windowed --name DB2-KPI-Updater --collect-submodules lxml app.py
echo.
echo Done. Your app is in the "dist" folder: dist\DB2-KPI-Updater.exe
pause
