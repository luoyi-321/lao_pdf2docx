@echo off
rem Builds dist\LaoPDF2Word\ (portable app) and dist\LaoPDF2Word-Setup-1.0.0.exe (installer).
rem Needs: Python 3.10+ (python.org, "Add to PATH" ticked) and Inno Setup 6 (jrsoftware.org).
setlocal
cd /d "%~dp0"

where python >nul 2>nul || (echo Python not found. Install it from python.org and tick "Add python.exe to PATH". & pause & exit /b 1)

if not exist .build-venv python -m venv .build-venv || goto :fail
call .build-venv\Scripts\activate.bat
python -m pip install --upgrade pip || goto :fail
pip install -r requirements.txt -r requirements-web.txt pyinstaller || goto :fail

pyinstaller --noconfirm --clean --distpath dist --workpath build packaging\lao_pdf2docx.spec || goto :fail

set ISCC=
for %%P in ("%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" "%ProgramFiles%\Inno Setup 6\ISCC.exe" "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe") do if exist %%P set ISCC=%%P
if not defined ISCC (
  echo.
  echo Inno Setup 6 not found: skipped the installer.
  echo The portable app is in dist\LaoPDF2Word\  ^(zip that folder to share it^).
  pause & exit /b 0
)
%ISCC% packaging\installer.iss || goto :fail
echo.
echo Done: dist\LaoPDF2Word-Setup-1.0.0.exe
pause
exit /b 0

:fail
echo.
echo Build failed - see the messages above.
pause
exit /b 1
