$ErrorActionPreference = "Stop"

$ProjectDir = "G:\stockAnalysis"
$LogDir = Join-Path $ProjectDir "collector_output"
$LauncherLog = Join-Path $LogDir "collector_launcher.log"
New-Item -ItemType Directory -Force -Path $LogDir | Out-Null

function Write-CollectorLog {
  param([string]$Message)
  $Line = "$(Get-Date -Format 'yyyy-MM-ddTHH:mm:ss') $Message"
  Add-Content -LiteralPath $LauncherLog -Value $Line -Encoding UTF8
}

Write-CollectorLog "launcher started"
$PythonCandidates = @(
  $env:STOCK_ANALYSIS_PYTHON,
  "C:\Users\yl\AppData\Local\Programs\Python\Python313\python.exe",
  "python"
) | Where-Object { $_ -and $_.Trim() -ne "" }

$Python = $null
foreach ($Candidate in $PythonCandidates) {
  try {
    if ($Candidate -eq "python") {
      $Python = $Candidate
      break
    }
    if (Test-Path -LiteralPath $Candidate) {
      $Python = $Candidate
      break
    }
  } catch {
  }
}

if (-not $Python) {
  Write-CollectorLog "python executable not found"
  throw "Python executable was not found. Set STOCK_ANALYSIS_PYTHON to your Python path."
}

Set-Location -LiteralPath $ProjectDir
Write-CollectorLog "project_dir=$ProjectDir python=$Python"

& $Python ".\warehouse_data_collector.py" `
  --warehouse-dir "F:\dataStorage" `
  --output-dir ".\collector_output" `
  --data-providers "eastmoney,akshare,tushare,baostock" `
  --history-days 260 `
  --data-request-interval 1.5 `
  --data-timeout 10 `
  --data-retries 2 `
  --max-consecutive-data-failures 8 `
  --retry-interval 300 `
  --min-success-ratio 1.0

$ExitCode = $LASTEXITCODE
Write-CollectorLog "collector exited exit_code=$ExitCode"
exit $ExitCode
