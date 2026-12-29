@echo off
title KAVASU Dynamic Tool - Build MSI Installer (build_msi.bat)
echo ==========================================================
echo   KAVASU Dynamic Tool - Build MSI Installer
echo ==========================================================
rem Build the folder app and the MSI on your own PC.
rem Needs: Python 3.8 (same bit-ness as the target: 32-bit Python -> x86, 64-bit -> x64),
rem        pip install -r requirements-dev.txt, and WiX Toolset 3.14 (wixtoolset.org).
rem Run from the project folder:   installer\build_msi.bat x64     (or x86)
setlocal
set ARCH=%1
if "%ARCH%"=="" set ARCH=x64
if "%ARCH%"=="x64" (set PF=ProgramFiles64Folder) else (set PF=ProgramFilesFolder)
set WIX=%WIX%bin
for /f %%v in ('python -c "from app import __version__ as v;print(v)"') do set VER=%%v

python tools\make_icon.py || exit /b 1
python tools\make_installer_assets.py || exit /b 1
pyinstaller --noconfirm --onedir --windowed --name Dynamic-tool --icon assets\kavasu.ico main.py || exit /b 1

"%WIX%\heat.exe" dir dist\Dynamic-tool -cg AppFiles -dr INSTALLFOLDER -srd -gg -sfrag -sreg -var var.SourceDir -out installer\files.wxs || exit /b 1
"%WIX%\candle.exe" -nologo -ext WixUIExtension -arch %ARCH% -dSourceDir=dist\Dynamic-tool -dVersion=%VER% -dProgFiles=%PF% -out installer\obj\ installer\Dynamic-tool.wxs installer\files.wxs || exit /b 1
"%WIX%\light.exe" -nologo -sval -ext WixUIExtension -cultures:en-us -loc installer\custom.wxl -out dist\Dynamic-tool-%ARCH%.msi installer\obj\Dynamic-tool.wixobj installer\obj\files.wixobj || exit /b 1
echo.
echo Done: dist\Dynamic-tool-%ARCH%.msi
