@echo off
rem Genera ArticleCited.exe. Este archivo debe estar junto a ArticleCited.py
cd /d "%~dp0"

py -3 -m venv .venv-build || goto :error
call .venv-build\Scripts\activate.bat
python -m pip install --upgrade pip || goto :error
python -m pip install requests pandas openpyxl tqdm langdetect python-docx pyinstaller || goto :error
python -m PyInstaller --noconfirm --clean --onefile --console --name ArticleCited --collect-all langdetect --collect-all docx ArticleCited.py || goto :error

echo.
echo Ejecutable creado: dist\ArticleCited.exe
pause
exit /b 0

:error
echo.
echo No se ha podido crear el ejecutable. Revise los mensajes anteriores.
pause
exit /b 1
