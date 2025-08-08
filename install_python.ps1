# Script de instalación de Python para IMEDIT
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "   INSTALADOR AUTOMATICO DE PYTHON" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Verificar si Python ya está instalado
try {
    $pythonVersion = python --version 2>&1
    if ($LASTEXITCODE -eq 0) {
        Write-Host "✅ Python ya está instalado!" -ForegroundColor Green
        Write-Host $pythonVersion -ForegroundColor Yellow
        Write-Host ""
        Write-Host "Instalando dependencias..." -ForegroundColor Cyan
        python -m pip install -r requirements.txt
        Write-Host ""
        Write-Host "¡Instalación completada!" -ForegroundColor Green
        Write-Host "Para ejecutar la aplicación: python Imedit.py" -ForegroundColor Yellow
        Read-Host "Presiona Enter para continuar"
        exit
    }
} catch {
    # Python no encontrado, continuar con la instalación
}

Write-Host "Python no encontrado. Instalando..." -ForegroundColor Yellow
Write-Host ""

# Descargar Python
Write-Host "Descargando Python 3.11..." -ForegroundColor Cyan
$pythonUrl = "https://www.python.org/ftp/python/3.11.8/python-3.11.8-amd64.exe"
$installerPath = "python-installer.exe"

try {
    Invoke-WebRequest -Uri $pythonUrl -OutFile $installerPath
    Write-Host "✅ Descarga completada" -ForegroundColor Green
} catch {
    Write-Host "❌ Error al descargar Python" -ForegroundColor Red
    Write-Host "Por favor instala Python manualmente desde: https://www.python.org/downloads/" -ForegroundColor Yellow
    Read-Host "Presiona Enter para continuar"
    exit
}

# Instalar Python
Write-Host "Instalando Python..." -ForegroundColor Cyan
Start-Process -FilePath $installerPath -ArgumentList "/quiet", "InstallAllUsers=1", "PrependPath=1", "Include_test=0" -Wait

Write-Host "Esperando que termine la instalación..." -ForegroundColor Yellow
Start-Sleep -Seconds 30

# Verificar instalación
Write-Host "Verificando instalación..." -ForegroundColor Cyan
try {
    $pythonVersion = python --version 2>&1
    if ($LASTEXITCODE -eq 0) {
        Write-Host "✅ ¡Python instalado exitosamente!" -ForegroundColor Green
        Write-Host $pythonVersion -ForegroundColor Yellow
        Write-Host ""
        Write-Host "Instalando dependencias..." -ForegroundColor Cyan
        python -m pip install -r requirements.txt
        Write-Host ""
        Write-Host "¡Instalación completada!" -ForegroundColor Green
        Write-Host "Para ejecutar la aplicación: python Imedit.py" -ForegroundColor Yellow
    } else {
        Write-Host "❌ Error: Python no se instaló correctamente" -ForegroundColor Red
        Write-Host "Por favor instala Python manualmente desde: https://www.python.org/downloads/" -ForegroundColor Yellow
    }
} catch {
    Write-Host "❌ Error: Python no se instaló correctamente" -ForegroundColor Red
    Write-Host "Por favor instala Python manualmente desde: https://www.python.org/downloads/" -ForegroundColor Yellow
}

# Limpiar archivos temporales
Write-Host ""
Write-Host "Limpiando archivos temporales..." -ForegroundColor Cyan
if (Test-Path $installerPath) {
    Remove-Item $installerPath
}

Read-Host "Presiona Enter para continuar" 