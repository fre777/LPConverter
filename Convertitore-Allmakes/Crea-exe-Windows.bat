@echo off
setlocal
cd /d "%~dp0"
py -3.12 -m venv .venv-windows
if errorlevel 1 goto failed
.venv-windows\Scripts\python.exe -m pip install -r requirements.txt pyinstaller==6.12.0
if errorlevel 1 goto failed
.venv-windows\Scripts\python.exe -m PyInstaller --noconfirm --clean --onedir --windowed --name Convertitore-Allmakes app.py
if errorlevel 1 goto failed
echo.
echo Pronto: dist\Convertitore-Allmakes\Convertitore-Allmakes.exe
echo Copiare tutta la cartella dist\Convertitore-Allmakes.
pause
exit /b 0

:failed
echo.
echo Creazione non riuscita. Servono Python 3.12 per Windows, il launcher py e Internet per scaricare le dipendenze.
pause
exit /b 1
