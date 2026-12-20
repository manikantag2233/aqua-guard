Write-Host "===================================================" -ForegroundColor Cyan
Write-Host "  Aqua Guard - Expo Go Wrapper Starter (SDK 58)" -ForegroundColor Cyan
Write-Host "===================================================" -ForegroundColor Cyan
Write-Host ""

# Ensure standard Windows executable extensions are recognized
if (-not $env:PATHEXT -or $env:PATHEXT -notlike "*.EXE*") {
    $env:PATHEXT = ".COM;.EXE;.BAT;.CMD;.VBS;.VBE;.JS;.JSE;.WSF;.WSH;.MSC;.CPL"
}

# Ensure Node is found
if (Test-Path "C:\Program Files\nodejs\node.exe") {
    $env:PATH = "C:\Program Files\nodejs;$env:PATH"
    $node = "C:\Program Files\nodejs\node.exe"
} else {
    $node = "node"
}

$rootDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }

# Start backend server in background only if port 8000 is not already listening
$port8000 = Get-NetTCPConnection -LocalPort 8000 -State Listen -ErrorAction SilentlyContinue
if ($port8000) {
    Write-Host "[1/2] Backend Simulation Server already running on port 8000." -ForegroundColor Green
} else {
    Write-Host "[1/2] Starting Backend Simulation Server (Port 8000)..." -ForegroundColor Yellow
    Start-Process $node -ArgumentList "`"$rootDir\backend\serve.js`""
}

# Sync dashboard HTML and start Expo (tunnel mode works across any Wi-Fi/router isolation)
Write-Host "[2/2] Starting Expo Development Server (Tunnel Mode)..." -ForegroundColor Yellow
Write-Host "Please wait a moment for the QR code to appear below..." -ForegroundColor Green
Write-Host ""
Set-Location "$rootDir\expo_wrapper"
& $node "sync-dashboard.js"
& $node "node_modules\expo\bin\cli" start --tunnel --clear

