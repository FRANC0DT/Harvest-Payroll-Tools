@echo off
setlocal
title Build the exe files
cd /d "%~dp0"

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (where python >nul 2>nul && set "PY=python")
if not defined PY goto nopython

echo Installing PyInstaller, xlrd, openpyxl and reportlab...
%PY% -m pip install --user pyinstaller xlrd openpyxl reportlab
if errorlevel 1 goto failed

echo.
echo Building ExcelDays_Converter.exe...
%PY% -m PyInstaller --noconfirm --onefile --console --name ExcelDays_Converter ExcelDays_Converter.py
if errorlevel 1 goto failed

echo.
echo Building Daily_Sheets.exe...
%PY% -m PyInstaller --noconfirm --onefile --console --collect-submodules reportlab.graphics.barcode --name Daily_Sheets Daily_Sheets.py
if errorlevel 1 goto failed

echo.
echo Building Print_From_List.exe...
%PY% -m PyInstaller --noconfirm --onefile --console --collect-submodules reportlab.graphics.barcode --name Print_From_List Print_From_List.py
if errorlevel 1 goto failed

echo.
echo Done: dist\ExcelDays_Converter.exe, dist\Daily_Sheets.exe and dist\Print_From_List.exe
echo Copy the exe files to one folder and drag files onto them. They don't need Python.
echo ExcelDays_settings.ini is created next to ExcelDays_Converter.exe on its first run.
echo.
pause
exit /b

:nopython
echo Python is needed once, to build the exe files.
echo Install it from https://www.python.org/downloads/ and tick "Add python.exe to PATH".
echo.
pause
exit /b 1

:failed
echo.
echo The build failed - see the messages above.
pause
exit /b 1

@echo off
setlocal
title Build the exe files
cd /d "%~dp0"

set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (where python >nul 2>nul && set "PY=python")
if not defined PY goto nopython

echo Installing PyInstaller, xlrd, openpyxl and reportlab...
%PY% -m pip install --user pyinstaller xlrd openpyxl reportlab
if errorlevel 1 goto failed

echo.
echo Building ExcelDays_Converter.exe...
%PY% -m PyInstaller --noconfirm --onefile --console --name ExcelDays_Converter ExcelDays_Converter.py
if errorlevel 1 goto failed

echo.
echo Building Daily_Sheets.exe...
%PY% -m PyInstaller --noconfirm --onefile --console --collect-submodules reportlab.graphics.barcode --name Daily_Sheets Daily_Sheets.py
if errorlevel 1 goto failed

echo.
echo Building Print_From_List.exe...
%PY% -m PyInstaller --noconfirm --onefile --console --collect-submodules reportlab.graphics.barcode --name Print_From_List Print_From_List.py
if errorlevel 1 goto failed

echo.
echo Done: dist\ExcelDays_Converter.exe, dist\Daily_Sheets.exe and dist\Print_From_List.exe
echo Copy the exe files to one folder and drag files onto them. They don't need Python.
echo ExcelDays_settings.ini is created next to ExcelDays_Converter.exe on its first run.
echo.
pause
exit /b

:nopython
echo Python is needed once, to build the exe files.
echo Install it from https://www.python.org/downloads/ and tick "Add python.exe to PATH".
echo.
pause
exit /b 1

:failed
echo.
echo The build failed - see the messages above.
pause
exit /b 1
