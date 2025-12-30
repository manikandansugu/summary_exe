@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

title Excel Automation API Server

:: Check if silent mode (called from Electron)
if "%1"=="2" (
    set "SILENT_MODE=1"
) else (
    set "SILENT_MODE=0"
)

goto menu

:: ============================================
:: FUNCTION: CHECK IF DEPENDENCIES ARE INSTALLED
:: ============================================
:check_dependencies_installed
    echo Checking installed dependencies...
    pip list | findstr "fastapi" >nul
    if errorlevel 1 (
        if "%SILENT_MODE%"=="0" echo Dependencies not found. Will install...
        set "DEPS_INSTALLED=0"
    ) else (
        if "%SILENT_MODE%"=="0" echo Dependencies already installed.
        set "DEPS_INSTALLED=1"
    )
    goto :eof

:: ============================================
:: FUNCTION: SETUP AND START
:: ============================================
:setup_and_start
    :: Check if already in a virtual environment
    if defined VIRTUAL_ENV (
        if "%SILENT_MODE%"=="0" echo ✓ Already in virtual environment: %VIRTUAL_ENV%
        set "VENV_FOUND=1"
        goto :venv_ready
    )
    
    :: Check for existing venv
    set "VENV_FOUND=0"
    set "VENV_PATHS=venv .venv env"
    
    for %%p in (%VENV_PATHS%) do (
        if exist "%%p\Scripts\activate.bat" (
            if "%SILENT_MODE%"=="0" echo ✓ Found virtual environment: %%p
            call "%%p\Scripts\activate.bat"
            set "VENV_FOUND=1"
            goto :venv_ready
        )
    )
    
    :: Create venv if not found
    if "%VENV_FOUND%"=="0" (
        if "%SILENT_MODE%"=="0" echo Creating virtual environment...
        python -m venv venv
        
        if exist "venv\Scripts\activate.bat" (
            call "venv\Scripts\activate.bat"
            set "VENV_FOUND=1"
            if "%SILENT_MODE%"=="0" echo ✓ Virtual environment created and activated!
        ) else (
            echo ERROR: Failed to create virtual environment!
            if "%SILENT_MODE%"=="0" pause
            goto :error_exit
        )
    )
    
    :venv_ready
    
    :: Check if dependencies are already installed
    call :check_dependencies_installed
    
    :: Install requirements only if not already installed
    if "%DEPS_INSTALLED%"=="0" (
        if "%SILENT_MODE%"=="0" (
            echo.
            echo Installing dependencies...
        )
        if exist requirements.txt (
            pip install -r requirements.txt
            if "%SILENT_MODE%"=="0" echo ✓ Dependencies installed!
        ) else (
            if "%SILENT_MODE%"=="0" echo Creating default requirements.txt...
            (
                echo fastapi
                echo uvicorn[standard]
                echo python-multipart
                echo openpyxl
                echo Pillow
                echo selenium
                echo webdriver-manager
                echo py7zr
                echo charset-normalizer
            ) > requirements.txt
            pip install -r requirements.txt
            if "%SILENT_MODE%"=="0" echo ✓ Default dependencies installed!
        )
    ) else (
        if "%SILENT_MODE%"=="0" echo Skipping dependency installation - already installed.
    )
    
    :: Run test_selenium.py first
    if "%SILENT_MODE%"=="0" (
        echo.
        echo ============================================
        echo    RUNNING SELENIUM TEST
        echo ============================================
        echo.
    )
    if exist test_selenium.py (
        if "%SILENT_MODE%"=="0" echo Starting test_selenium.py...
        python test_selenium.py
        
        :: Check if test_selenium.py completed successfully
        if errorlevel 1 (
            if "%SILENT_MODE%"=="0" (
                echo ERROR: test_selenium.py failed!
                echo Please check the test and try again.
                pause
                goto :cleanup
            ) else (
                goto :cleanup
            )
        ) else (
            if "%SILENT_MODE%"=="0" echo ✓ test_selenium.py completed successfully!
        )
    ) else (
        if "%SILENT_MODE%"=="0" echo WARNING: test_selenium.py not found. Skipping test.
    )
    
    :: Start main.py
    if "%SILENT_MODE%"=="0" (
        echo.
        echo ============================================
        echo    STARTING EXCEL AUTOMATION API SERVER
        echo ============================================
        echo.
        echo Python Environment: 
        if "%VENV_FOUND%"=="1" (
            echo [✓] Virtual Environment Active
        ) else (
            echo [ ] System Python
        )
        echo.
    )
    python main.py
    
    goto :cleanup

:: ============================================
:: FUNCTION: START SERVER ONLY
:: ============================================
:start_only
    :: Check if already in a virtual environment
    if not defined VIRTUAL_ENV (
        echo WARNING: Virtual environment not active.
        echo Checking for existing venv...
        
        set "VENV_FOUND=0"
        set "VENV_PATHS=venv .venv env"
        
        for %%p in (%VENV_PATHS%) do (
            if exist "%%p\Scripts\activate.bat" (
                echo ✓ Found virtual environment: %%p
                call "%%p\Scripts\activate.bat"
                set "VENV_FOUND=1"
                goto :start_server
            )
        )
        
        if "%VENV_FOUND%"=="0" (
            echo ERROR: No virtual environment found!
            echo Please use option 1 to setup environment first.
            pause
            goto :cleanup
        )
    )
    
    :start_server
    :: Run test_selenium.py first
    echo.
    echo ============================================
    echo    RUNNING SELENIUM TEST
    echo ============================================
    echo.
    if exist test_selenium.py (
        echo Starting test_selenium.py...
        python test_selenium.py
        
        :: Check if test_selenium.py completed successfully
        if errorlevel 1 (
            echo ERROR: test_selenium.py failed!
            echo Please check the test and try again.
            pause
            goto :cleanup
        ) else (
            echo ✓ test_selenium.py completed successfully!
        )
    ) else (
        echo WARNING: test_selenium.py not found. Skipping test.
    )
    
    :: Start main.py
    echo.
    echo ============================================
    echo    STARTING EXCEL AUTOMATION API SERVER
    echo ============================================
    echo.
    python main.py
    
    goto :cleanup

:: ============================================
:: SILENT START (for Electron)
:: ============================================
:silent_start
    call :setup_and_start
    goto :eof

:: ============================================
:: MAIN MENU (only if not in silent mode)
:: ============================================
:menu
if "%SILENT_MODE%"=="1" goto :silent_start

cls
echo ============================================
echo    EXCEL AUTOMATION API - LAUNCH MENU
echo ============================================
echo.
if defined VIRTUAL_ENV (
    echo [✓] Virtual Environment: ACTIVE
) else (
    echo [ ] Virtual Environment: NOT ACTIVE
)

call :check_dependencies_installed >nul
if "%DEPS_INSTALLED%"=="1" (
    echo [✓] Dependencies: INSTALLED
) else (
    echo [ ] Dependencies: NOT INSTALLED
)
echo.
echo [1] Auto Start (Check/Create venv, install deps if needed, run)
echo [2] Start Server Only (Skip setup, just run)
echo [3] Exit
echo.
set /p choice="Select option [1-3]: "

if "%choice%"=="1" goto setup_and_start
if "%choice%"=="2" goto start_only
if "%choice%"=="3" goto exit
goto menu

:error_exit
echo Failed to setup environment. Exiting...
if "%SILENT_MODE%"=="0" pause
goto :cleanup

:cleanup
if defined VIRTUAL_ENV (
    if "%SILENT_MODE%"=="0" (
        echo.
        echo Deactivating virtual environment...
    )
    call deactivate
)
if "%SILENT_MODE%"=="0" (
    echo.
    echo Server stopped.
    pause
)
goto :menu

:exit
endlocal