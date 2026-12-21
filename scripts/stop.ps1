param(
    [int]$Port = 5000
)

$ProjectRoot = Split-Path -Parent $PSScriptRoot
$PidFile = Join-Path $ProjectRoot "instance\ats.pid"
$Stopped = @()

if (Test-Path $PidFile) {
    $SavedPid = (Get-Content $PidFile -ErrorAction SilentlyContinue | Select-Object -First 1).Trim()
    if ($SavedPid -match '^\d+$') {
        $Proc = Get-Process -Id ([int]$SavedPid) -ErrorAction SilentlyContinue
        if ($Proc) {
            Stop-Process -Id $Proc.Id -Force -ErrorAction SilentlyContinue
            $Stopped += $Proc.Id
        }
    }
    Remove-Item $PidFile -Force -ErrorAction SilentlyContinue
}

# Also catch any dev/reloader server still listening on the configured port.
$Conns = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
foreach ($Conn in $Conns) {
    $Owner = $Conn.OwningProcess
    if ($Owner -and ($Stopped -notcontains $Owner)) {
        $Proc = Get-Process -Id $Owner -ErrorAction SilentlyContinue
        if ($Proc -and $Proc.ProcessName -like "python*") {
            Stop-Process -Id $Owner -Force -ErrorAction SilentlyContinue
            $Stopped += $Owner
        }
    }
}

if ($Stopped.Count -gt 0) {
    Write-Host "Stopped ATS Resume Analyzer (PID: $($Stopped -join ', '))."
} else {
    Write-Host "ATS Resume Analyzer was not running on port $Port."
}
