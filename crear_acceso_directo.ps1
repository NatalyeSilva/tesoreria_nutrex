# =====================================================
# CREAR ACCESO DIRECTO - Correos Tesoreria
# =====================================================
#
# Que hace este script:
#   Crea un acceso directo en TU escritorio que abre
#   "correos_comprobantes.py" con ventana grafica (sin
#   consola negra de fondo), usando el Python instalado
#   en esta misma PC.
#
# Como ejecutarlo (elegi una opcion):
#
#   OPCION A - Doble clic:
#     Click derecho sobre este archivo > "Ejecutar con PowerShell"
#
#   OPCION B - Desde una terminal PowerShell:
#     1) Abrir PowerShell en esta carpeta (tesoreria)
#     2) Ejecutar:
#        powershell -ExecutionPolicy Bypass -File .\crear_acceso_directo.ps1
#
# Solo hace falta ejecutarlo UNA VEZ por PC. Si despues
# movés la carpeta del proyecto a otro lugar, volvé a
# correrlo para que el acceso directo apunte a la ruta nueva.
#
# =====================================================

$ErrorActionPreference = "Stop"

# Carpeta donde esta este script (funciona sin importar
# donde se descargue/clone el proyecto)
$carpetaProyecto = $PSScriptRoot
$scriptPython = Join-Path $carpetaProyecto "correos_comprobantes.py"

if (-not (Test-Path $scriptPython)) {
    Write-Host "ERROR: no se encontro 'correos_comprobantes.py' en $carpetaProyecto" -ForegroundColor Red
    exit 1
}

# Buscar pythonw.exe (version de Python sin consola) en esta PC
$comandoPython = Get-Command pythonw.exe -ErrorAction SilentlyContinue
if (-not $comandoPython) {
    Write-Host "ERROR: no se encontro 'pythonw.exe' instalado en esta PC." -ForegroundColor Red
    Write-Host "Instala Python (python.org) marcando la opcion 'Add to PATH' y volve a correr este script." -ForegroundColor Yellow
    exit 1
}
$rutaPythonw = $comandoPython.Source

# Armar el acceso directo en el escritorio del usuario actual
$escritorio = [Environment]::GetFolderPath('Desktop')
$rutaAccesoDirecto = Join-Path $escritorio "Correos Tesoreria.lnk"

$WshShell = New-Object -ComObject WScript.Shell
$Shortcut = $WshShell.CreateShortcut($rutaAccesoDirecto)
$Shortcut.TargetPath = $rutaPythonw
$Shortcut.Arguments = "`"$scriptPython`""
$Shortcut.WorkingDirectory = $carpetaProyecto
$Shortcut.Description = "Generador de Correos - Tesoreria Nutrex"
$Shortcut.Save()

Write-Host ""
Write-Host "Listo! Se creo el acceso directo en tu escritorio:" -ForegroundColor Green
Write-Host "  $rutaAccesoDirecto"
Write-Host ""
