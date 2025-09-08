@echo off
title Compilador UNAD Excel Automatizador
color 0A

echo ================================================================
echo   COMPILADOR AUTOMATICO UNAD Excel Automatizador
echo ================================================================
echo.

REM --- 1. Buscar Python instalado ---
echo [BUSCANDO PYTHON...]
for %%P in (
    "%LocalAppData%\Programs\Python\Python313\python.exe"
    "%LocalAppData%\Programs\Python\Python312\python.exe"
    "%LocalAppData%\Programs\Python\Python311\python.exe"
    "%ProgramFiles%\Python311\python.exe"
    "%ProgramFiles%\Python312\python.exe"
    "%ProgramFiles%\Python313\python.exe"
) do (
    if exist %%P (
        set PYTHON_DIR=%%P
        goto :FOUND
    )
)

:FOUND
if not defined PYTHON_DIR (
    echo [ERROR] No se encontro Python en el sistema.
    goto :INSTALL_PYTHON311
)

echo [OK] Python encontrado en: %PYTHON_DIR%

REM --- 2. Verificar si PyInstaller existe ---
echo.
echo [VERIFICANDO PYINSTALLER...]
"%PYTHON_DIR%" -m pip show pyinstaller >nul 2>nul
if errorlevel 1 (
    echo [NO DETECTADO] Instalando PyInstaller...
    "%PYTHON_DIR%" -m pip install --upgrade pip
    "%PYTHON_DIR%" -m pip install pyinstaller || goto :INSTALL_PYTHON311
)

REM --- 3. Compilar con PyInstaller ---
echo.
echo [COMPILANDO...]
"%PYTHON_DIR%" -m PyInstaller --onefile --windowed --add-data "msedgedriver.exe;." --icon "icon.ico" --name="UnadExcelAutomatizador" completa_excel_unad_edge_Visual.py
goto :END

:INSTALL_PYTHON311
echo.
echo ================================================================
echo  [INFO] Instalando Python 3.11 porque el actual no sirve
echo ================================================================
echo.

set PYTHON_INSTALLER=python-3.11.9-amd64.exe

REM Descargar Python 3.11 si no existe
if not exist %PYTHON_INSTALLER% (
    echo Descargando instalador de Python 3.11...
    powershell -Command "Invoke-WebRequest -Uri https://www.python.org/ftp/python/3.11.9/python-3.11.9-amd64.exe -OutFile %PYTHON_INSTALLER%"
)

REM Instalar silenciosamente Python 3.11
echo Instalando Python 3.11...
start /wait %PYTHON_INSTALLER% /quiet InstallAllUsers=1 PrependPath=1 Include_pip=1

REM Buscar nueva ruta de Python 3.11
for %%P in (
    "%LocalAppData%\Programs\Python\Python311\python.exe"
    "%ProgramFiles%\Python311\python.exe"
) do (
    if exist %%P (
        set PYTHON_DIR=%%P
        goto :PY311_FOUND
    )
)

:PY311_FOUND
if not defined PYTHON_DIR (
    echo [ERROR] No se pudo instalar Python 3.11.
    pause
    exit /b
)

echo [OK] Python 3.11 instalado en: %PYTHON_DIR%

REM Instalar PyInstaller en el nuevo Python
"%PYTHON_DIR%" -m pip install --upgrade pip
"%PYTHON_DIR%" -m pip install pyinstaller

REM Compilar nuevamente
echo.
echo [COMPILANDO...]
"%PYTHON_DIR%" -m PyInstaller --onefile --windowed --add-data "msedgedriver.exe;." --icon "icon.ico" --name="UnadExcelAutomatizador" completa_excel_unad_edge_Visual.py

:END
echo.
echo ================================================================
echo   PROCESO FINALIZADO
echo ================================================================
pause
