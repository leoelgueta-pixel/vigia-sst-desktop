param(
    [switch]$Completo,
    [switch]$Zip
)

$ErrorActionPreference = "Stop"
$ProjectRoot = $PSScriptRoot
Set-Location $ProjectRoot

$PortableDir = Join-Path $ProjectRoot "VigiaSST_Portable"
$RuntimeDir = Join-Path $PortableDir "runtime"

Write-Host "=== Construyendo paquete portable de Vigia SST ===" -ForegroundColor Cyan

# 1. Cerrar instancias en ejecucion desde la carpeta portable para evitar bloqueos
Get-Process pythonw, python -ErrorAction SilentlyContinue | Where-Object {
    $_.Path -like "$PortableDir*"
} | Stop-Process -Force -ErrorAction SilentlyContinue

# 2. Limpiar compilacion anterior si se solicita reconstruccion completa
if ($Completo -and (Test-Path $PortableDir)) {
    Write-Host "[1/6] Limpiando carpeta portable anterior..." -ForegroundColor Yellow
    Remove-Item $PortableDir -Recurse -Force
}

New-Item -ItemType Directory -Force -Path $PortableDir | Out-Null
New-Item -ItemType Directory -Force -Path "$PortableDir\app" | Out-Null

# 3. Sincronizar codigo fuente y recursos (excluyendo __pycache__)
Write-Host "[2/6] Sincronizando main.py, app/ y assets/..." -ForegroundColor Green
Copy-Item (Join-Path $ProjectRoot "main.py") -Destination $PortableDir -Force

robocopy (Join-Path $ProjectRoot "app") "$PortableDir\app" /MIR /XD __pycache__ /NFL /NDL /NJH /NJS | Out-Null
if ($LASTEXITCODE -ge 8) { throw "Error al sincronizar la carpeta app/ (Codigo robocopy: $LASTEXITCODE)" }

if (Test-Path (Join-Path $ProjectRoot "assets")) {
    robocopy (Join-Path $ProjectRoot "assets") "$PortableDir\assets" /MIR /NFL /NDL /NJH /NJS | Out-Null
}

# 4. Construir o verificar el entorno aislado de Python (runtime)
$NeedsRuntime = $Completo -or (-not (Test-Path "$RuntimeDir\pythonw.exe")) -or (-not (Test-Path "$RuntimeDir\Lib\site-packages\PySide6"))

if ($NeedsRuntime) {
    Write-Host "[3/6] Copiando interprete oficial de Python y librerias..." -ForegroundColor Green
    New-Item -ItemType Directory -Force -Path $RuntimeDir | Out-Null

    $PyCfg = Join-Path $ProjectRoot ".venv\pyvenv.cfg"
    if (-not (Test-Path $PyCfg)) {
        throw "No se encontro .venv\pyvenv.cfg. Verifica que el entorno virtual exista."
    }

    $PyHome = ((Get-Content $PyCfg | Where-Object { $_ -match "^home\s*=" }) -replace "^home\s*=\s*", "").Trim()
    robocopy $PyHome $RuntimeDir /E /XD site-packages __pycache__ Doc tcl Tools include Scripts /NFL /NDL /NJH /NJS | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "Error al copiar el runtime base de Python." }

    robocopy (Join-Path $ProjectRoot ".venv\Lib\site-packages") "$RuntimeDir\Lib\site-packages" /MIR /XD __pycache__ PyInstaller pyinstaller_hooks_contrib /NFL /NDL /NJH /NJS | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "Error al copiar site-packages." }

    # Generar archivo ._pth aislado segun la version de python3XX.zip
    $ZipFile = Get-ChildItem -Path $RuntimeDir -Filter "python3*.zip" | Select-Object -First 1
    if ($ZipFile) {
        $PthName = "$($ZipFile.BaseName)._pth"
        @(
            $ZipFile.Name,
            ".",
            "DLLs",
            "Lib",
            "Lib\site-packages",
            "..",
            "import site"
        ) | Set-Content -Path (Join-Path $RuntimeDir $PthName) -Encoding ASCII
    }
} else {
    Write-Host "[3/6] Runtime de Python ya existe (usa -Completo si instalaste librerias nuevas)." -ForegroundColor DarkGray
}

# 5. Generar lanzador portable .vbs y scripts de instalacion local .bat
Write-Host "[4/6] Generando lanzador 'Vigia SST.vbs' e instaladores .bat..." -ForegroundColor Green

@(
    'Set fso = CreateObject("Scripting.FileSystemObject")',
    'baseDir = fso.GetParentFolderName(WScript.ScriptFullName)',
    'Set WshShell = CreateObject("WScript.Shell")',
    'WshShell.CurrentDirectory = baseDir',
    'WshShell.Run """runtime\pythonw.exe"" ""main.py""", 1, False'
) | Set-Content -Path (Join-Path $PortableDir "Vigía SST.vbs") -Encoding Default

@(
    '@echo off',
    'title Instalador de Vigia SST',
    'echo ==================================================',
    'echo   Instalando Vigia SST - Gestion Preventiva DS 44',
    'echo ==================================================',
    'set "ORIGEN=%~dp0"',
    'set "DESTINO=%LOCALAPPDATA%\VigiaSST"',
    'taskkill /F /IM pythonw.exe >nul 2>&1',
    'if not exist "%DESTINO%" mkdir "%DESTINO%"',
    'echo [1/3] Copiando archivos de la aplicacion...',
    'robocopy "%ORIGEN%." "%DESTINO%" /MIR /XF "Instalar_Vigia_SST.bat" "Desinstalar_Vigia_SST.bat" /NFL /NDL /NJH /NJS >nul',
    'echo [2/3] Creando accesos directos en Menu Inicio y Escritorio...',
    'powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; $dest = ''%DESTINO%''; $target = Join-Path $dest ''runtime\pythonw.exe''; $ico = Join-Path $dest ''assets\vigia_sst.ico''; $nombre = ''Vig'' + [char]0x00ED + ''a SST.lnk''; $rutas = @((Join-Path $env:USERPROFILE (''Desktop\'' + $nombre)), (Join-Path $env:APPDATA (''Microsoft\Windows\Start Menu\Programs\'' + $nombre))); foreach ($r in $rutas) { $sc = $ws.CreateShortcut($r); $sc.TargetPath = $target; $sc.Arguments = ''main.py''; $sc.WorkingDirectory = $dest; if (Test-Path $ico) { $sc.IconLocation = $ico }; $sc.Save() }"',
    'echo [3/3] Instalacion completada correctamente.',
    'echo.',
    'echo Puedes abrir Vigia SST desde el Escritorio o el Menu Inicio.',
    'pause'
) | Set-Content -Path (Join-Path $PortableDir "Instalar_Vigia_SST.bat") -Encoding ASCII

@(
    '@echo off',
    'title Desinstalar Vigia SST',
    'taskkill /F /IM pythonw.exe >nul 2>&1',
    'rmdir /S /Q "%LOCALAPPDATA%\VigiaSST" >nul 2>&1',
    'powershell -NoProfile -ExecutionPolicy Bypass -Command "$nombre = ''Vig'' + [char]0x00ED + ''a SST.lnk''; Remove-Item (Join-Path $env:USERPROFILE (''Desktop\'' + $nombre)) -Force -ErrorAction SilentlyContinue; Remove-Item (Join-Path $env:APPDATA (''Microsoft\Windows\Start Menu\Programs\'' + $nombre)) -Force -ErrorAction SilentlyContinue"',
    'echo Vigia SST se ha desinstalado del sistema (tus datos en AppData\Roaming\VigiaSST se conservaron).',
    'pause'
) | Set-Content -Path (Join-Path $PortableDir "Desinstalar_Vigia_SST.bat") -Encoding ASCII

# 6. Empaquetar en ZIP si se solicita
if ($Zip) {
    $ZipOut = Join-Path $ProjectRoot "Vigia_SST_Portable_v1.0.zip"
    Write-Host "[5/6] Comprimiendo paquete en $ZipOut..." -ForegroundColor Green
    Compress-Archive -Path $PortableDir -DestinationPath $ZipOut -Force
} else {
    Write-Host "[5/6] Carpeta portable actualizada en: $PortableDir" -ForegroundColor Green
}

Write-Host "[6/6] === Proceso completado con exito ===" -ForegroundColor Cyan
