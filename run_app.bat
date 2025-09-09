@echo off
echo ========================================
echo Excel AI Formatter - Quick Start
echo ========================================
echo.

REM Activate virtual environment if it exists
if exist "venv\Scripts\activate.bat" (
    echo Activating virtual environment...
    call venv\Scripts\activate.bat
    echo ✓ Virtual environment activated
    echo.
)

REM Start the app
echo Starting Excel AI Formatter...
echo.
echo Opening in browser at: http://localhost:8501
echo Press Ctrl+C to stop the app
echo.

streamlit run app.py --server.port 8501

echo.
echo App stopped. Press any key to exit...
pause >nul
