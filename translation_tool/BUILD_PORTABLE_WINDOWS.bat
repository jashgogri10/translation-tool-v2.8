@echo off
setlocal enabledelayedexpansion
title Build Portable Translation Tool — No Install Required
color 0A
cd /d "%~dp0"

echo.
echo  ============================================================
echo   BUILDING PORTABLE TRANSLATION TOOL
echo   Creates a folder your team can run with ONE double-click
echo   No Python installation required on their machines.
echo  ============================================================
echo.

:: ── Config ────────────────────────────────────────────────────
set PYTHON_VERSION=3.11.9
set PYTHON_EMBED_URL=https://www.python.org/ftp/python/%PYTHON_VERSION%/python-%PYTHON_VERSION%-embed-amd64.zip
set GET_PIP_URL=https://bootstrap.pypa.io/get-pip.py
set OUTPUT_DIR=TranslationTool_Portable

:: ── Clean previous build ──────────────────────────────────────
if exist "%OUTPUT_DIR%" rmdir /s /q "%OUTPUT_DIR%"
mkdir "%OUTPUT_DIR%"
mkdir "%OUTPUT_DIR%\python"
mkdir "%OUTPUT_DIR%\app"
mkdir "%OUTPUT_DIR%\uploads"
mkdir "%OUTPUT_DIR%\outputs\processed_docs"
mkdir "%OUTPUT_DIR%\outputs\reports"
mkdir "%OUTPUT_DIR%\logs"
mkdir "%OUTPUT_DIR%\glossary"
mkdir "%OUTPUT_DIR%\compare_output"

echo [1/5] Downloading Python %PYTHON_VERSION% embeddable...
powershell -NoProfile -Command ^
  "Invoke-WebRequest -Uri '%PYTHON_EMBED_URL%' -OutFile 'python_embed.zip' -UseBasicParsing"
if not exist "python_embed.zip" (
    echo [ERROR] Download failed. Check internet connection.
    pause & exit /b 1
)

echo [2/5] Extracting Python...
powershell -NoProfile -Command ^
  "Expand-Archive -Path 'python_embed.zip' -DestinationPath '%OUTPUT_DIR%\python' -Force"
del python_embed.zip

:: Enable site-packages in embedded Python
:: The ._pth file needs "import site" uncommented
for %%f in ("%OUTPUT_DIR%\python\python*._pth") do (
    powershell -NoProfile -Command ^
      "(Get-Content '%%f') -replace '#import site','import site' | Set-Content '%%f'"
)

echo [3/5] Installing pip...
powershell -NoProfile -Command ^
  "Invoke-WebRequest -Uri '%GET_PIP_URL%' -OutFile '%OUTPUT_DIR%\python\get-pip.py' -UseBasicParsing"
"%OUTPUT_DIR%\python\python.exe" "%OUTPUT_DIR%\python\get-pip.py" --quiet
del "%OUTPUT_DIR%\python\get-pip.py"

echo [4/5] Installing dependencies...
"%OUTPUT_DIR%\python\python.exe" -m pip install ^
    streamlit python-docx lxml openpyxl ^
    --quiet --no-warn-script-location
if %errorlevel% neq 0 (
    echo [ERROR] Dependency install failed.
    pause & exit /b 1
)

echo [5/5] Copying app files...
:: Copy all Python source files
for %%f in (*.py) do copy "%%f" "%OUTPUT_DIR%\app\" >nul
:: Copy rules folder
xcopy /s /q "rules" "%OUTPUT_DIR%\app\rules\" >nul
:: Copy .streamlit config
if exist ".streamlit" xcopy /s /q ".streamlit" "%OUTPUT_DIR%\app\.streamlit\" >nul
:: Copy glossary if exists
if exist "glossary\English_to_Spanish.xlsx" (
    copy "glossary\English_to_Spanish.xlsx" "%OUTPUT_DIR%\glossary\" >nul
)

:: ── Create the RUN.bat that team members double-click ─────────
(
echo @echo off
echo setlocal enabledelayedexpansion
echo title Translation Target Detection Engine v2.7
echo cd /d "%%~dp0"
echo.
echo :: Kill any existing server on port 8501
echo for /f "tokens=5" %%%%p in ^('netstat -aon 2^>nul ^| findstr ":8501 " ^| findstr "LISTENING"'^) do ^(
echo     taskkill /F /PID %%%%p ^>nul 2^>^&1
echo ^)
echo timeout /t 1 /nobreak ^>nul
echo.
echo echo Starting Translation Tool...
echo echo Browser will open automatically.
echo echo Keep this window open while using the tool.
echo echo.
echo.
echo :: Start Streamlit
echo start "" /B python\python.exe -m streamlit run app\app.py ^
echo     --server.headless true ^
echo     --server.port 8501 ^
echo     --server.address localhost ^
echo     --browser.gatherUsageStats false ^
echo     --server.maxUploadSize 500
echo.
echo :: Wait for server then open browser
echo set /a tries=0
echo :poll
echo timeout /t 1 /nobreak ^>nul
echo set /a tries+=1
echo python\python.exe -c "import urllib.request; urllib.request.urlopen('http://localhost:8501', timeout=1)" ^>nul 2^>^&1
echo if %%errorlevel%% equ 0 goto :open
echo if %%tries%% geq 30 goto :open
echo goto :poll
echo :open
echo start "" http://localhost:8501
echo echo.
echo echo [READY] http://localhost:8501
echo echo [Keep this window open]
echo echo.
echo pause ^>nul
) > "%OUTPUT_DIR%\RUN.bat"

:: ── Fix app.py paths to work from inside the app subfolder ────
:: The app needs to find uploads/, outputs/ etc. relative to parent
powershell -NoProfile -Command ^
  "(Get-Content '%OUTPUT_DIR%\app\config.py') ^
   -replace 'os.path.dirname\(__file__\)', 'os.path.dirname(os.path.dirname(__file__))' ^
   | Set-Content '%OUTPUT_DIR%\app\config.py'"

echo.
echo  ============================================================
echo   SUCCESS! Portable build created: %OUTPUT_DIR%\
echo.
echo   HOW TO SHARE:
echo   1. ZIP the '%OUTPUT_DIR%' folder
echo   2. Send to your team
echo   3. They extract it and double-click RUN.bat
echo   4. Browser opens automatically — no installation needed!
echo.
echo   Folder size: approx 150-200 MB
echo  ============================================================
echo.
pause
