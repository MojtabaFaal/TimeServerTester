@echo off
setlocal EnableExtensions DisableDelayedExpansion
cd /d "%~dp0"
if errorlevel 1 goto folder_error

echo =============================================
echo   Time Server Tester - Windows EXE Builder
echo   Preferred build runtime: latest stable CPython 3.15+
echo =============================================
echo.

rem Use the newest installed stable CPython release, requiring 3.15 or newer. Never fall back to an older runtime.
where py >nul 2>&1
if errorlevel 1 goto try_python_command
set "PY_CMD=py -3"
%PY_CMD% -c "import sys; sys.exit(0 if sys.version_info >= (3,15) and sys.version_info.releaselevel == 'final' else 1)" >nul 2>&1
if not errorlevel 1 goto python_found

goto try_python_command

:try_python_command
where python >nul 2>&1
if errorlevel 1 goto python_missing
set "PY_CMD=python"
%PY_CMD% -c "import sys; sys.exit(0 if sys.version_info >= (3,15) and sys.version_info.releaselevel == 'final' else 1)" >nul 2>&1
if errorlevel 1 goto python_version_error

goto python_found

:python_found
%PY_CMD% -c "import sys; print('Selected Python:', sys.version.split()[0]); print('Executable:', sys.executable)"
if errorlevel 1 goto build_failed

if not exist ".venv\Scripts\python.exe" goto create_venv
".venv\Scripts\python.exe" -c "import sys; sys.exit(0 if sys.version_info >= (3,15) and sys.version_info.releaselevel == 'final' else 1)" >nul 2>&1
if not errorlevel 1 goto venv_ready
echo Existing virtual environment is not stable Python 3.15; recreating it...
rmdir /s /q ".venv"
if errorlevel 1 goto build_failed

:create_venv
echo Creating latest-stable Python virtual environment...
%PY_CMD% -m venv .venv
if errorlevel 1 goto build_failed

:venv_ready
if not exist "requirements-build.txt" goto requirements_missing

echo.
echo Upgrading pip and installing the newest stable compatible build dependencies...
".venv\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 goto build_failed
".venv\Scripts\python.exe" -m pip install --upgrade --prefer-binary -r requirements-build.txt
if errorlevel 1 goto build_failed

echo.
echo Checking dependency consistency...
".venv\Scripts\python.exe" -m pip check
if errorlevel 1 goto build_failed

echo Checking application and Windows notification imports...
".venv\Scripts\python.exe" -c "import PyInstaller, PIL, openpyxl, reportlab, arabic_reshaper, bidi, docx, yaml, tomli_w, windows_toasts; import winrt.windows.data.xml.dom, winrt.windows.ui.notifications; print('Dependency import check: OK')"
if errorlevel 1 goto build_failed

if not exist "TimeServerTester.py" goto source_missing
if not exist "TimeServerTester.spec" goto spec_missing
if not exist "generate_version_info.py" goto version_helper_missing
if not exist "timeserver.ico" goto icon_missing
if not exist "error_messages.json" goto catalog_missing
if not exist "internet_check_urls.json" goto internet_config_missing
if not exist "internet_connectivity.py" goto internet_module_missing
if not exist "flags\" goto flags_missing
if not exist "THIRD_PARTY_NOTICES.txt" goto third_party_notices_missing

echo.
rem Read APP_VERSION without importing or launching the application.
".venv\Scripts\python.exe" -c "import ast,pathlib; t=ast.parse(pathlib.Path('TimeServerTester.py').read_text(encoding='utf-8')); n=next(n for n in t.body if isinstance(n,ast.Assign) and any(isinstance(x,ast.Name) and x.id=='APP_VERSION' for x in n.targets)); print(ast.literal_eval(n.value))" > ".app_version.tmp"
if errorlevel 1 goto build_failed
set /p APP_VERSION=<".app_version.tmp"
del ".app_version.tmp" >nul 2>&1
if not defined APP_VERSION goto version_error

echo Generating Windows file Properties metadata for version %APP_VERSION%...
".venv\Scripts\python.exe" "generate_version_info.py"
if errorlevel 1 goto build_failed
if not exist "version_info.txt" goto version_info_missing

echo.
echo Building the single-file Windows application with embedded VERSIONINFO...
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean "TimeServerTester.spec"
if errorlevel 1 goto build_failed
if not exist "dist\TimeServerTester.exe" goto exe_missing

rem Keep only the versioned EXE in dist; the unversioned PyInstaller output is intermediate.
move /y "dist\TimeServerTester.exe" "dist\TimeServerTester_%APP_VERSION%.exe" >nul
if errorlevel 1 goto build_failed
".venv\Scripts\python.exe" -c "import hashlib,os,sys; p=sys.argv[1]; h=hashlib.sha256(); f=open(p,'rb'); [h.update(c) for c in iter(lambda:f.read(1048576),b'')]; print(h.hexdigest()+'  '+os.path.basename(p))" "dist\TimeServerTester_%APP_VERSION%.exe" > "dist\TimeServerTester_%APP_VERSION%.exe.sha256.txt"
if errorlevel 1 goto build_failed

echo.
echo SUCCESS: dist\TimeServerTester_%APP_VERSION%.exe
echo Release checksum: dist\TimeServerTester_%APP_VERSION%.exe.sha256.txt

echo Build runtime: latest installed stable Python 3.15 or newer
echo First run creates settings.json and error_log.txt beside the EXE.
echo crash_traceback.txt is also generated if a fatal Python error occurs.
echo Run the EXE as Administrator to use Windows Time Sync.
explorer.exe "%CD%\dist"
pause
exit /b 0

:python_missing
echo ERROR: Stable Python 3.15 or newer was not found.
echo Install the latest stable Python 3.15 or newer from https://www.python.org/downloads/windows/
echo If using the Python Install Manager, run: py install 3
echo Then verify with: py -3 --version
echo The builder intentionally does not fall back to Python versions older than 3.15.
goto build_failed

:python_version_error
echo ERROR: Stable Python 3.15 or newer is required for this build.
echo Detected Python:
python --version
echo Install the latest stable Python 3.15 or newer and ensure it is available through PATH or the Python Launcher.
goto build_failed

:requirements_missing
echo ERROR: requirements-build.txt is missing.
goto build_failed

:source_missing
echo ERROR: TimeServerTester.py is missing.
goto build_failed

:spec_missing
echo ERROR: TimeServerTester.spec is missing.
goto build_failed

:icon_missing
echo ERROR: timeserver.ico is missing.
goto build_failed

:catalog_missing
echo ERROR: error_messages.json is missing.
goto build_failed

:internet_config_missing
echo ERROR: internet_check_urls.json is missing.
goto build_failed

:internet_module_missing
echo ERROR: internet_connectivity.py is missing.
goto build_failed

:flags_missing
echo ERROR: bundled offline country flags folder is missing.
goto build_failed

:third_party_notices_missing
echo ERROR: THIRD_PARTY_NOTICES.txt is missing.
goto build_failed

:version_error
echo ERROR: Could not read APP_VERSION from TimeServerTester.py.
goto build_failed

:version_helper_missing
echo ERROR: generate_version_info.py is missing.
goto build_failed

:version_info_missing
echo ERROR: version_info.txt was not generated.
goto build_failed

:exe_missing
echo ERROR: PyInstaller finished, but the EXE was not found.
goto build_failed

:folder_error
echo ERROR: Could not open the folder containing this BAT file.
goto build_failed

:build_failed
echo.
echo BUILD FAILED. Read the error message above.
pause
exit /b 1
