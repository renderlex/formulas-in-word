@echo off
setlocal
pushd "%~dp0"

if exist "venv\Scripts\pythonw.exe" goto :run

echo ==================================================
echo   First run - installing dependencies...
echo ==================================================
echo.

echo [1/4] Creating virtual environment...
python -m venv venv
if errorlevel 1 goto :nopython

echo [2/4] Installing packages...
venv\Scripts\pip install --no-cache-dir -r requirements.txt
if errorlevel 1 goto :installfail

echo [3/4] Installing PyTorch (~200 MB)...
venv\Scripts\pip install --no-cache-dir torch torchvision --index-url https://download.pytorch.org/whl/cpu
if errorlevel 1 goto :installfail

echo [4/4] Done!
echo.

:run
set NO_ALBUMENTATIONS_UPDATE=1
start "" "venv\Scripts\pythonw.exe" "formula_to_word.py"
popd
exit /b 0

:nopython
echo.
echo ERROR: Python not found in PATH!
echo Install Python 3.10+ from https://www.python.org
echo Make sure to check "Add Python to PATH"
pause
exit /b 1

:installfail
echo.
echo ERROR: Package installation failed!
pause
exit /b 1
