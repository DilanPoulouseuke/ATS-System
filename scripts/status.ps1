param(
    [int]$Port = 5000
)

$ProjectRoot = Split-Path -Parent $PSScriptRoot
$PidFile = Join-Path $ProjectRoot "instance\ats.pid"
$ErrLog = Join-Path $ProjectRoot "instance\server.err.log"
$Url = "http://127.0.0.1:$Port"

$Running = $false
try {
    $Resp = Invoke-WebRequest -Uri $Url -UseBasicParsing -TimeoutSec 2
    $Running = ($Resp.StatusCode -ge 200 -and $Resp.StatusCode -lt 500)
} catch {
    $Running = $false
}

$SavedPid = if (Test-Path $PidFile) { (Get-Content $PidFile -ErrorAction SilentlyContinue | Select-Object -First 1).Trim() } else { "none" }
if ($Running) {
    Write-Host "Status: RUNNING at $Url (tracked PID: $SavedPid)"
} else {
    Write-Host "Status: STOPPED (port $Port not responding)"
}

if (Test-Path $ErrLog) {
    $Tail = Get-Content $ErrLog -Tail 5 -ErrorAction SilentlyContinue
    if ($Tail) {
        Write-Host "`nRecent log output:"
        $Tail | ForEach-Object { Write-Host "  $_" }
    }
}
