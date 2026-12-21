param(
    [ValidateSet("enable", "disable", "status")]
    [string]$Action = "status"
)

$ProjectRoot = Split-Path -Parent $PSScriptRoot
$StartupDir = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs\Startup"
$ShortcutPath = Join-Path $StartupDir "ATS Resume Analyzer.lnk"
$BgScript = Join-Path $ProjectRoot "scripts\start_background.ps1"

if ($Action -eq "enable") {
    $Shell = New-Object -ComObject WScript.Shell
    $Shortcut = $Shell.CreateShortcut($ShortcutPath)
    $Shortcut.TargetPath = "powershell.exe"
    $Shortcut.Arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$BgScript`" -NoBrowser"
    $Shortcut.WorkingDirectory = $ProjectRoot
    $Shortcut.Description = "Start ATS Resume Analyzer silently on Windows login"
    $Shortcut.Save()
    Write-Host "Enabled auto-start at login: $ShortcutPath"
} elseif ($Action -eq "disable") {
    if (Test-Path $ShortcutPath) {
        Remove-Item $ShortcutPath -Force
        Write-Host "Disabled auto-start at login."
    } else {
        Write-Host "Auto-start is already disabled."
    }
} else {
    if (Test-Path $ShortcutPath) {
        Write-Host "Auto-start: ENABLED ($ShortcutPath)"
    } else {
        Write-Host "Auto-start: DISABLED"
    }
}
