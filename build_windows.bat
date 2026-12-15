@echo off
setlocal
cd /d "%~dp0"
py -3 -m venv .venv || goto error
call .venv\Scripts\activate.bat || goto error
python -m pip install -r requirements.txt pywin32 || goto error
python test_stock.py || goto error
python test_assistant.py || goto error
python test_inventory_ui.py || goto error
python -m PyInstaller --noconfirm --clean --windowed --onedir --hidden-import win32timezone --name LCDCatalogueDesktop app.py || goto error
python package_private.py || goto error
echo Build complete. Check dist for the ZIP and User-Guide.pdf here.
pause
exit /b 0
:error
echo BUILD FAILED. Do not send any previous ZIP.
pause
exit /b 1
