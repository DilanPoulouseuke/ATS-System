param(
    [int]$Port = 5000,
    [switch]$NoBrowser
)

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot
$InstanceDir = Join-Path $ProjectRoot "instance"
$PidFile = Join-Path $InstanceDir "ats.pid"
$OutLog = Join-Path $InstanceDir "server.log"
$ErrLog = Join-Path $InstanceDir "server.err.log"
$Url = "http://127.0.0.1:$Port"

if (-not (Test-Path $InstanceDir)) {
    New-Item -ItemType Directory -Path $InstanceDir | Out-Null
}

function Test-ServerUp {
    try {
        $resp = Invoke-WebRequest -Uri $Url -UseBasicParsing -TimeoutSec 2
        return ($resp.StatusCode -ge 200 -and $resp.StatusCode -lt 500)
    } catch {
        return $false
    }
}

if (Test-ServerUp) {
    Write-Host "ATS Resume Analyzer is already running at $Url"
    if (-not $NoBrowser) { Start-Process $Url }
    exit 0
}

# Prefer a project virtualenv if present; otherwise resolve real python.exe / pythonw.exe.
$VenvPy = Join-Path $ProjectRoot ".venv\Scripts\python.exe"
$VenvPyw = Join-Path $ProjectRoot ".venv\Scripts\pythonw.exe"
if (Test-Path $VenvPyw) {
    $PythonExe = $VenvPyw
} elseif (Test-Path $VenvPy) {
    $PythonExe = $VenvPy
} else {
    $ResolvedPy = (& python -c "import sys; print(sys.executable)" 2>$null).Trim()
    if (-not $ResolvedPy) {
        throw "Could not locate Python executable on PATH."
    }
    $CandidatePyw = Join-Path (Split-Path -Parent $ResolvedPy) "pythonw.exe"
    $PythonExe = if (Test-Path $CandidatePyw) { $CandidatePyw } else { $ResolvedPy }
}

$env:PORT = "$Port"
$env:FLASK_DEBUG = "0"

$AppPath = Join-Path $ProjectRoot "app.py"
$Proc = Start-Process -FilePath $PythonExe `
    -ArgumentList @("`"$AppPath`"") `
    -WorkingDirectory $ProjectRoot `
    -WindowStyle Hidden `
    -RedirectStandardOutput $OutLog `
    -RedirectStandardError $ErrLog `
    -PassThru

Set-Content -Path $PidFile -Value $Proc.Id -Encoding ascii

$Ready = $false
for ($i = 0; $i -lt 40; $i++) {
    Start-Sleep -Milliseconds 250
    if ($Proc.HasExited) {
        $errText = if (Test-Path $ErrLog) { Get-Content $ErrLog -Tail 20 | Out-String } else { "" }
        Remove-Item $PidFile -ErrorAction SilentlyContinue
        throw "Server exited early (code $($Proc.ExitCode)). $errText"
    }
    if (Test-ServerUp) {
        $Ready = $true
        break
    }
}

if (-not $Ready) {
    Write-Warning "Server started (PID $($Proc.Id)), still warming up at $Url"
} else {
    Write-Host "ATS Resume Analyzer running in background (PID $($Proc.Id)) at $Url"
}
if (-not $NoBrowser) {
    Start-Process $Url
}
