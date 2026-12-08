@echo off
setlocal
title Print From List
set "HERE=%~dp0"

rem Find Python: the py launcher first, then python.exe
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (where python >nul 2>nul && set "PY=python")
if not defined PY goto nopython

rem Install the packages on first run
%PY% -c "import xlrd, openpyxl, reportlab" >nul 2>nul
if errorlevel 1 goto install
goto run

:install
echo First run: installing xlrd, openpyxl and reportlab...
%PY% -m pip install --user xlrd openpyxl reportlab
if errorlevel 1 goto pipfail

:run
%PY% "%HERE%Print_From_List.py" %*
echo.
pause
exit /b

:nopython
echo Python is not installed on this computer.
echo Install it from https://www.python.org/downloads/ and tick "Add python.exe to PATH",
echo then drop the spreadsheet on this file again.
echo.
pause
exit /b 1

:pipfail
echo Couldn't install the packages. Check the internet connection and try again.
echo.
pause
exit /b 1

@echo off
setlocal
title Print From List
set "HERE=%~dp0"

rem Find Python: the py launcher first, then python.exe
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (where python >nul 2>nul && set "PY=python")
if not defined PY goto nopython

rem Install the packages on first run
%PY% -c "import xlrd, openpyxl, reportlab" >nul 2>nul
if errorlevel 1 goto install
goto run

:install
echo First run: installing xlrd, openpyxl and reportlab...
%PY% -m pip install --user xlrd openpyxl reportlab
if errorlevel 1 goto pipfail

:run
%PY% "%HERE%Print_From_List.py" %*
echo.
pause
exit /b

:nopython
echo Python is not installed on this computer.
echo Install it from https://www.python.org/downloads/ and tick "Add python.exe to PATH",
echo then drop the spreadsheet on this file again.
echo.
pause
exit /b 1

:pipfail
echo Couldn't install the packages. Check the internet connection and try again.
echo.
pause
exit /b 1
