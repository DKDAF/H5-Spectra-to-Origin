@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
py -3.11 -m pip install --upgrade pip
py -3.11 -m pip install -r requirements.txt
py -3.11 -m PyInstaller --noconfirm --clean --onefile --windowed --name H5_Spectra_to_Origin h5_to_origin.py
if errorlevel 1 (
  echo.
  echo Сборка завершилась с ошибкой.
  pause
  exit /b 1
)
echo.
echo Готово: dist\H5_Spectra_to_Origin.exe
pause
