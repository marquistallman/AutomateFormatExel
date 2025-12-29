# Este script configura el comando 'sistemax' en tu sistema Windows

# 1. Definir rutas
$scriptDir = $PSScriptRoot
# La ruta donde Visual Studio/dotnet genera el .exe por defecto
$targetDir = Join-Path $scriptDir "bin\Debug\net8.0"
$exePath = Join-Path $targetDir "sistemax.exe"

# 2. Verificar que existe el ejecutable
if (-not (Test-Path $exePath)) {
    Write-Host "Error: No se encuentra el archivo sistemax.exe." -ForegroundColor Red
    Write-Host "Por favor, ejecuta 'dotnet build' antes de correr este instalador."
    exit
}

# 3. Añadir al PATH de usuario (Permanente)
$currentPath = [Environment]::GetEnvironmentVariable("Path", "User")

if ($currentPath -notlike "*$targetDir*") {
    [Environment]::SetEnvironmentVariable("Path", "$currentPath;$targetDir", "User")
    Write-Host "¡Éxito! 'sistemax' ha sido añadido a tu PATH." -ForegroundColor Green
    Write-Host "IMPORTANTE: Cierra esta terminal y abre una nueva para empezar a usarlo escribiendo 'sistemax'." -ForegroundColor Yellow
} else {
    Write-Host "El comando 'sistemax' ya estaba configurado en tu sistema." -ForegroundColor Cyan
}

Read-Host "Presiona Enter para salir..."
