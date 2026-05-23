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

REM Stage a default experiment_config.py for the bundle if the user
REM hasn't generated one from the GUI yet. The .gitignore keeps the
REM file out of source control either way.
if not exist experiment_config.py (
    if exist experiment_config.example.py (
        echo Staging experiment_config.example.py -^> experiment_config.py
        copy /Y experiment_config.example.py experiment_config.py >nul
    )
)

echo.
echo Building executable using VarioskanAnalyzer.spec...
echo.

pyinstaller --noconfirm VarioskanAnalyzer.spec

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
