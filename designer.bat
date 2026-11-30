@echo off
rem Launch the unideck Template Designer on Windows.
rem
rem   Double-click designer.bat, or from a Command Prompt:
rem     designer.bat                      start (or reuse) the designer and open a browser
rem     designer.bat --no-browser         other options are passed to the designer
rem     designer.bat --port 9000          use another port (or: set PORT=9000)
rem     designer.bat --reinstall          reinstall unideck first
rem     designer.bat build my.design.json out.potx    build a saved design without the GUI
rem
rem The unideck repository does not need to be on this computer. The script keeps its own
rem Python environment in %LOCALAPPDATA%\unideck-designer and installs unideck into it from
rem the first of these it finds:
rem   1. %UNIDECK_SOURCE%, if set: a wheel, a folder, or anything "pip install" accepts
rem   2. a unideck-*.whl file in the same folder as this script (keep only one there)
rem   3. the unideck source folder this script is in (installed editable)
rem When the wheel next to the script changes, it is installed again on the next start.
rem Needs Python 3.9 or newer (python.org or "winget install Python.Python.3.12"), and
rem internet access the first time, to download python-pptx, Pillow and lxml.
rem To remove everything it installed, delete %LOCALAPPDATA%\unideck-designer.

setlocal EnableExtensions
set "HERE=%~dp0"
if not defined PORT set "PORT=8765"
set "APPDIR=%LOCALAPPDATA%\unideck-designer"
set "VENV=%APPDIR%\venv"
set "VPY=%VENV%\Scripts\python.exe"
set "STAMP_FILE=%APPDIR%\installed-from.txt"
set "MODE=gui"
set "REINSTALL="
set "NOBROWSER="
set "ARGS="

if /i "%~1"=="build" set "MODE=build"

rem ---- options ----
:parse
if "%~1"=="" goto parsed
if /i "%~1"=="--reinstall" goto opt_reinstall
if /i "%~1"=="--port" goto opt_port
if /i "%~1"=="--no-browser" set "NOBROWSER=1"
set ARGS=%ARGS% %1
shift
goto parse
:opt_reinstall
set "REINSTALL=1"
shift
goto parse
:opt_port
set "PORT=%~2"
shift
shift
goto parse
:parsed
set "URL=http://127.0.0.1:%PORT%/"

rem ---- Python environment ----
if not exist "%VPY%" goto make_venv
"%VPY%" -c "import sys" >nul 2>&1
if not errorlevel 1 goto have_venv
echo The Python environment in "%VENV%" no longer works. Making a new one ...
rmdir /s /q "%VENV%"
:make_venv
call :find_python
if not defined PYTHON goto no_python
echo Creating a Python environment in "%VENV%" ...
if not exist "%APPDIR%" mkdir "%APPDIR%"
%PYTHON% -m venv "%VENV%"
if errorlevel 1 goto fail_venv
if not exist "%VPY%" goto fail_venv
:have_venv

rem ---- already running? just open it ----
if "%MODE%"=="build" goto check_install
"%VPY%" -c "import sys, urllib.request as u; sys.exit(b'Template Designer' not in u.urlopen(sys.argv[1], timeout=2).read())" "%URL%" >nul 2>&1
if errorlevel 1 goto check_install
echo Template Designer is already running at %URL%
if not defined NOBROWSER start "" "%URL%"
goto done

rem ---- install or update unideck ----
:check_install
call :find_source
if not defined SOURCE goto no_source
if defined REINSTALL goto install
rem reinstall when the source (or the wheel's size/time) differs from last time
"%VPY%" -c "import sys; sys.exit(open(sys.argv[1], encoding='utf-8').read() != sys.argv[2])" "%STAMP_FILE%" "%STAMP%" >nul 2>&1
if errorlevel 1 goto install
"%VPY%" -c "import unideck.designer" >nul 2>&1
if errorlevel 1 goto install
goto run

:no_source
"%VPY%" -c "import unideck.designer" >nul 2>&1
if not errorlevel 1 goto run
echo.
echo Could not find unideck to install.
echo Put the unideck-*.whl file in the same folder as this script:
echo   "%HERE%"
echo or set UNIDECK_SOURCE to a wheel or a unideck folder, then run this script again.
echo If you opened this script from inside the zip file, extract the zip first.
goto fail

:install
echo Installing unideck from "%SOURCE%" ...
echo (The first time, this downloads python-pptx, Pillow and lxml, so it needs internet.)
if "%EDITABLE%"=="1" goto install_editable
"%VPY%" -m pip install --disable-pip-version-check --quiet "%SOURCE%"
if errorlevel 1 goto fail_install
"%VPY%" -m pip install --disable-pip-version-check --quiet --force-reinstall --no-deps "%SOURCE%"
if errorlevel 1 goto fail_install
goto installed
:install_editable
"%VPY%" -m pip install --disable-pip-version-check --quiet -e "%SOURCE%"
if errorlevel 1 goto fail_install
:installed
"%VPY%" -c "import sys; open(sys.argv[1], 'w', encoding='utf-8').write(sys.argv[2])" "%STAMP_FILE%" "%STAMP%"

rem ---- run ----
:run
if "%MODE%"=="build" goto run_build
echo Starting the Template Designer at %URL%
echo Close this window or press Ctrl+C to stop it.
"%VPY%" -m unideck.designer --port %PORT% %ARGS%
if errorlevel 1 goto fail_run
goto done
:run_build
"%VPY%" -m unideck.designer %ARGS%
if errorlevel 1 goto fail_run
goto done

rem ---- helpers ----
:find_python
set "PYTHON="
py -3 -c "import sys; sys.exit(sys.version_info < (3, 9))" >nul 2>&1
if not errorlevel 1 set "PYTHON=py -3"
if defined PYTHON exit /b 0
python -c "import sys; sys.exit(sys.version_info < (3, 9))" >nul 2>&1
if not errorlevel 1 set "PYTHON=python"
exit /b 0

:find_source
set "SOURCE="
set "STAMP="
set "EDITABLE="
if not defined UNIDECK_SOURCE goto source_wheel
set "SOURCE=%UNIDECK_SOURCE%"
goto source_stamp
:source_wheel
for %%W in ("%HERE%unideck-*.whl") do set "SOURCE=%%~fW"
if defined SOURCE goto source_stamp
findstr /r /c:"^name *= *.unideck." "%HERE%pyproject.toml" >nul 2>&1
if errorlevel 1 exit /b 0
set "SOURCE=%HERE%."
set "EDITABLE=1"
:source_stamp
set "STAMP=%SOURCE%"
for %%W in ("%SOURCE%") do if /i "%%~xW"==".whl" set "STAMP=%%~fW %%~zW %%~tW"
exit /b 0

rem ---- errors ----
:no_python
echo.
echo Python 3.9 or newer is needed, and it was not found.
echo Install it from https://www.python.org/downloads/ and tick "Add python.exe to PATH",
echo or run this in a Command Prompt:   winget install Python.Python.3.12
echo Then run this script again.
goto fail
:fail_venv
echo.
echo Could not create the Python environment in "%VENV%".
goto fail
:fail_install
echo.
echo Installing unideck failed; see the messages above.
echo Check the internet connection, then run this script again with --reinstall.
goto fail
:fail_run
echo.
echo The designer stopped with an error; see the messages above.
echo If the port is in use, try:   designer.bat --port 9000
goto fail
:fail
echo.
pause
endlocal
exit /b 1
:done
endlocal
exit /b 0
