@echo off
setlocal
pushd "%~dp0" || exit /b 1

if not exist "Pipfile.lock" goto missing_source
if not exist "frontend\frontend.py" goto missing_source
if not exist "bin\bundle_main.py" goto missing_source

if not defined CAT_VENV_DIR set "CAT_VENV_DIR=%CD%\.venv"
for %%I in ("%CAT_VENV_DIR%") do set "CAT_VENV_DIR=%%~fI"
set "PYTHON=%CAT_VENV_DIR%\Scripts\python.exe"

if exist "%PYTHON%" goto check_python
where uv >nul 2>&1
if errorlevel 1 goto create_with_py
uv venv --python 3.12 "%CAT_VENV_DIR%"
if errorlevel 1 goto setup_failed
goto check_python

:create_with_py
where py >nul 2>&1
if errorlevel 1 goto missing_python
py -3.12 -m venv "%CAT_VENV_DIR%"
if errorlevel 1 goto setup_failed

:check_python
"%PYTHON%" -c "import sys; sys.exit(0 if sys.version_info[:2] == (3, 12) else 1)"
if errorlevel 1 goto wrong_python

set "PATH=%CAT_VENV_DIR%\Scripts;%PATH%"
set "PIPENV_PYTHON=%PYTHON%"
set "PIPENV_VENV_IN_PROJECT=1"
set "PIPENV_IGNORE_VIRTUALENVS=1"

"%PYTHON%" -m pipenv --version >nul 2>&1
if not errorlevel 1 goto install_dependencies
where uv >nul 2>&1
if errorlevel 1 goto install_pipenv_with_pip
uv pip install --python "%PYTHON%" pipenv
if errorlevel 1 goto setup_failed
goto install_dependencies

:install_pipenv_with_pip
"%PYTHON%" -m pip install pipenv
if errorlevel 1 goto setup_failed

:install_dependencies
"%PYTHON%" -m pipenv install --deploy --system
if errorlevel 1 goto setup_failed

for %%D in ("input\jobs" "input\thresholds" "logs" "output") do (
    if not exist "%%~D" mkdir "%%~D"
    if errorlevel 1 goto setup_failed
)
set "PYTHONPATH=%CD%;%CD%\backend;%PYTHONPATH%"

if "%~1"=="" goto ui
if /i "%~1"=="--ui" goto ui
if /i "%~1"=="--run" goto ui
"%PYTHON%" "bin\bundle_main.py" %*
goto finished

:ui
if not defined CAT_HOST set "CAT_HOST=127.0.0.1"
if not defined CAT_PORT set "CAT_PORT=8501"
echo Starting CAT UI at http://%CAT_HOST%:%CAT_PORT%
"%PYTHON%" -m streamlit run "frontend\frontend.py" --server.address "%CAT_HOST%" --server.port "%CAT_PORT%" --server.headless true
goto finished

:missing_source
echo CAT source files are missing. Place this script in the root of an extracted CAT source release. >&2
goto setup_failed

:missing_python
echo Install uv or Python 3.12 with the Windows Python launcher, then try again. >&2
goto setup_failed

:wrong_python
echo The virtual environment at "%CAT_VENV_DIR%" must use Python 3.12. Choose another CAT_VENV_DIR or replace the environment. >&2
goto setup_failed

:setup_failed
echo CAT setup failed. >&2
popd
exit /b 1

:finished
set "CAT_EXIT_CODE=%ERRORLEVEL%"
popd
exit /b %CAT_EXIT_CODE%
