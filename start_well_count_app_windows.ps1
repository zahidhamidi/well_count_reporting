$ErrorActionPreference = "Stop"

$rootDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$backendDir = Join-Path $rootDir "backend"
$frontendDir = Join-Path $rootDir "frontend"

function Test-CommandExists {
    param([string]$Name)
    return [bool](Get-Command $Name -ErrorAction SilentlyContinue)
}

if (-not (Test-CommandExists "npm")) {
    Write-Host "npm is required but was not found in PATH."
    exit 1
}

Write-Host "Starting Well Count App..."

$backendNodeModules = Join-Path $backendDir "node_modules"
$frontendNodeModules = Join-Path $frontendDir "node_modules"

if (-not (Test-Path $backendNodeModules)) {
    Write-Host "Installing backend dependencies..."
    npm --prefix $backendDir install
}

if (-not (Test-Path $frontendNodeModules)) {
    Write-Host "Installing frontend dependencies..."
    npm --prefix $frontendDir install
}

$backendProcess = $null
$frontendProcess = $null

try {
    $backendProcess = Start-Process -FilePath "npm" -ArgumentList @("--prefix", $backendDir, "start") -WorkingDirectory $rootDir -PassThru
    $frontendProcess = Start-Process -FilePath "npm" -ArgumentList @("--prefix", $frontendDir, "run", "dev") -WorkingDirectory $rootDir -PassThru

    Write-Host "Backend: http://localhost:8787"
    Write-Host "Frontend: http://localhost:5173"
    Write-Host "Press Ctrl+C to stop both services."

    while (-not $backendProcess.HasExited -and -not $frontendProcess.HasExited) {
        Wait-Process -Id $backendProcess.Id -Timeout 1 -ErrorAction SilentlyContinue | Out-Null
        Wait-Process -Id $frontendProcess.Id -Timeout 1 -ErrorAction SilentlyContinue | Out-Null
    }
}
finally {
    Write-Host "Stopping services..."

    foreach ($process in @($frontendProcess, $backendProcess)) {
        if ($null -ne $process -and -not $process.HasExited) {
            try {
                Stop-Process -Id $process.Id -Force -ErrorAction SilentlyContinue
            }
            catch {
            }
        }
    }
}
