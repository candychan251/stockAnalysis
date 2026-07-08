$ErrorActionPreference = "Stop"

$ProjectDir = "G:\stockAnalysis"
$LogDir = Join-Path $ProjectDir "collector_output"
$InstallLog = Join-Path $LogDir "collector_install.log"
New-Item -ItemType Directory -Force -Path $LogDir | Out-Null

function Write-InstallLog {
  param([string]$Message)
  $Line = "$(Get-Date -Format 'yyyy-MM-ddTHH:mm:ss') $Message"
  Add-Content -LiteralPath $InstallLog -Value $Line -Encoding UTF8
}

Write-InstallLog "startup installer started"
$StartupDir = [Environment]::GetFolderPath("Startup")
$ShortcutPath = Join-Path $StartupDir "StockWarehouseCollector.lnk"
$RunnerPath = Join-Path $ProjectDir "run_warehouse_collector.ps1"

if (-not (Test-Path -LiteralPath $RunnerPath)) {
  Write-InstallLog "runner not found: $RunnerPath"
  throw "Collector runner not found: $RunnerPath"
}

$Shell = New-Object -ComObject WScript.Shell
$Shortcut = $Shell.CreateShortcut($ShortcutPath)
$Shortcut.TargetPath = "powershell.exe"
$Shortcut.Arguments = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$RunnerPath`""
$Shortcut.WorkingDirectory = $ProjectDir
$Shortcut.Description = "Stock analysis warehouse startup collector"
$Shortcut.Save()
Write-InstallLog "startup shortcut installed: $ShortcutPath"

Write-Host "Startup collector installed:"
Write-Host $ShortcutPath
