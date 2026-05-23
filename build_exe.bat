@echo off
echo ============================================================
echo   Varioskan Analyzer - Building Standalone Executable
echo ============================================================
echo.

REM Install PyInstaller if not present
pip show pyinstaller >nul 2>&1
if %ERRORLEVEL% neq 0 (
    echo Installing PyInstaller...
    pip install pyinstaller
)

echo.
echo Building executable...
echo.

REM Find customtkinter package path for asset bundling
for /f "delims=" %%P in ('python -c "import customtkinter, os; print(os.path.dirname(customtkinter.__file__))"') do set CTK_PATH=%%P

echo CustomTkinter path: %CTK_PATH%
echo.

pyinstaller --onedir --windowed --name VarioskanAnalyzer ^
    --add-data "gui;gui" ^
    --add-data "mic_analysis.py;." ^
    --add-data "fluorimetric_analysis.py;." ^
    --add-data "luminometric_analysis.py;." ^
    --add-data "experiment_config.py;." ^
    --add-data "%CTK_PATH%;customtkinter" ^
    --hidden-import "python_calamine" ^
    --hidden-import "openpyxl" ^
    --hidden-import "numpy" ^
    --hidden-import "pandas" ^
    --hidden-import "matplotlib" ^
    --hidden-import "matplotlib.backends.backend_tkagg" ^
    --hidden-import "customtkinter" ^
    --hidden-import "scipy" ^
    --hidden-import "scipy.optimize" ^
    --hidden-import "olefile" ^
    --collect-submodules "customtkinter" ^
    varioskan_gui.py

echo.
if %ERRORLEVEL% equ 0 (
    echo ============================================================
    echo   BUILD SUCCESSFUL
    echo   Executable: dist\VarioskanAnalyzer\VarioskanAnalyzer.exe
    echo ============================================================
) else (
    echo ============================================================
    echo   BUILD FAILED - see errors above
    echo ============================================================
)
echo.
pause
