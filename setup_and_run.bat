@echo off
echo ========================================
echo Excel AI Formatter - Setup and Run
echo ========================================
echo.

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python is not installed or not in PATH
    echo Please install Python 3.11 or higher from https://python.org
    echo Make sure to check "Add Python to PATH" during installation
    pause
    exit /b 1
)

echo ✓ Python found
echo.

REM Check if pip is available
pip --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: pip is not available
    echo Please reinstall Python with pip included
    pause
    exit /b 1
)

echo ✓ pip found
echo.

REM Create virtual environment if it doesn't exist
if not exist "venv" (
    echo Creating virtual environment...
    python -m venv venv
    if errorlevel 1 (
        echo ERROR: Failed to create virtual environment
        pause
        exit /b 1
    )
    echo ✓ Virtual environment created
) else (
    echo ✓ Virtual environment already exists
)
echo.

REM Activate virtual environment
echo Activating virtual environment...
call venv\Scripts\activate.bat
if errorlevel 1 (
    echo ERROR: Failed to activate virtual environment
    pause
    exit /b 1
)
echo ✓ Virtual environment activated
echo.

REM Upgrade pip
echo Upgrading pip...
python -m pip install --upgrade pip
echo.

REM Install requirements
echo Installing required packages...
if exist "requirements.txt" (
    pip install -r requirements.txt
    if errorlevel 1 (
        echo ERROR: Failed to install requirements
        pause
        exit /b 1
    )
    echo ✓ All packages installed successfully
) else (
    echo Installing packages individually...
    pip install streamlit>=1.49.1
    pip install pandas>=2.3.2
    pip install openpyxl>=3.1.5
    pip install google-genai>=1.33.0
    pip install langchain>=0.3.27
    pip install langchain-openai>=0.3.32
    pip install openai>=1.106.0
    echo ✓ All packages installed successfully
)
echo.

REM Check for API key
if not defined GEMINI_API_KEY (
    echo WARNING: GEMINI_API_KEY environment variable not set
    echo The app will try to use the key from .env file or Streamlit secrets
    echo.
)

REM Check if all required files exist
echo Checking required files...
if not exist "app.py" (
    echo ERROR: app.py not found
    pause
    exit /b 1
)
if not exist "excel_formatter.py" (
    echo ERROR: excel_formatter.py not found
    pause
    exit /b 1
)
if not exist "langchain_agent.py" (
    echo ERROR: langchain_agent.py not found
    pause
    exit /b 1
)
if not exist "utils.py" (
    echo ERROR: utils.py not found
    pause
    exit /b 1
)
if not exist "logger_config.py" (
    echo ERROR: logger_config.py not found
    pause
    exit /b 1
)
echo ✓ All required files found
echo.

REM Create .streamlit directory if it doesn't exist
if not exist ".streamlit" (
    mkdir .streamlit
    echo ✓ Created .streamlit directory
)

REM Create basic config.toml if it doesn't exist
if not exist ".streamlit\config.toml" (
    echo [server] > .streamlit\config.toml
    echo headless = true >> .streamlit\config.toml
    echo port = 8501 >> .streamlit\config.toml
    echo [browser] >> .streamlit\config.toml
    echo gatherUsageStats = false >> .streamlit\config.toml
    echo ✓ Created basic Streamlit config
)

echo ========================================
echo Setup completed successfully!
echo ========================================
echo.
echo Starting Excel AI Formatter...
echo.
echo The app will open in your default browser at:
echo http://localhost:8501
echo.
echo To stop the app, press Ctrl+C in this window
echo.

REM Start the Streamlit app
streamlit run app.py --server.port 8501 --server.headless true

REM If we get here, the app has stopped
echo.
echo App stopped. Press any key to exit...
pause >nul
