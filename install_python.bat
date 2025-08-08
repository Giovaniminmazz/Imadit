@echo off
echo ========================================
echo    INSTALADOR AUTOMATICO DE PYTHON
echo ========================================
echo.

echo Verificando si Python ya esta instalado...
python --version >nul 2>&1
if %errorlevel% == 0 (
    echo Python ya esta instalado!
    python --version
    echo.
    echo Instalando dependencias...
    python -m pip install -r requirements.txt
    echo.
    echo ¡Instalacion completada!
    echo Para ejecutar la aplicacion: python Imedit.py
    pause
    exit /b
)

echo Python no encontrado. Instalando...
echo.

echo Descargando Python 3.11...
powershell -Command "& {Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.11.8/python-3.11.8-amd64.exe' -OutFile 'python-installer.exe'}"

if not exist python-installer.exe (
    echo Error: No se pudo descargar Python
    echo Por favor instala Python manualmente desde: https://www.python.org/downloads/
    pause
    exit /b
)

echo Instalando Python...
python-installer.exe /quiet InstallAllUsers=1 PrependPath=1 Include_test=0

echo Esperando que termine la instalacion...
timeout /t 30 /nobreak >nul

echo Verificando instalacion...
python --version >nul 2>&1
if %errorlevel% == 0 (
    echo ¡Python instalado exitosamente!
    python --version
    echo.
    echo Instalando dependencias...
    python -m pip install -r requirements.txt
    echo.
    echo ¡Instalacion completada!
    echo Para ejecutar la aplicacion: python Imedit.py
) else (
    echo Error: Python no se instalo correctamente
    echo Por favor instala Python manualmente desde: https://www.python.org/downloads/
)

echo.
echo Limpiando archivos temporales...
del python-installer.exe

pause 