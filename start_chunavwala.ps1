$ErrorActionPreference = 'Stop'
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$venvPython = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
$pythonCommand = if (Test-Path -LiteralPath $venvPython) { $venvPython } else { (Get-Command python).Source }
$health = $null
try { $health = Invoke-RestMethod 'http://127.0.0.1:8765/api/health' -TimeoutSec 5 } catch { }
if ($health.app -eq 'Chunavwala Converter') {
    # Versions before this check have no version number, so they are out of date too.
    $outdated = (-not $health.version) -or $health.outdated
    $serverId = (Get-NetTCPConnection -LocalPort 8765 -State Listen | Select-Object -First 1).OwningProcess
    $working = @(Get-CimInstance Win32_Process -Filter "ParentProcessId=$serverId" |
        Where-Object { $_.CommandLine -match 'chunavwala_worker\.py|fix_worker\.py' }).Count -gt 0
    if (-not $outdated -or $working) {
        # The page shows a notice when it is out of date. Never stop a conversion that is running.
        Start-Process 'http://127.0.0.1:8765'
        exit 0
    }
    Write-Host 'The app was updated. Restarting it...'
    Stop-Process -Id $serverId -Force
    Wait-Process -Id $serverId -Timeout 15 -ErrorAction SilentlyContinue
}
& $pythonCommand -c "import fastapi, uvicorn, multipart, pymupdf, numpy, openpyxl, xlsxwriter, pyodbc, python_calamine"
if ($LASTEXITCODE -ne 0) {
    Write-Host 'Installing the packages the app needs. This can take a few minutes...'
    & $pythonCommand -m pip install -r (Join-Path $PSScriptRoot 'requirements-web.txt')
    if ($LASTEXITCODE -ne 0) { throw 'The packages could not be installed. Check the internet connection and the error above.' }
}
$logFolder = Join-Path $PSScriptRoot 'outputs\chunavwala'
New-Item -ItemType Directory -Force -Path $logFolder | Out-Null
$serverScript = Join-Path $PSScriptRoot 'chunavwala_server.py'
$errorLog = Join-Path $logFolder 'server-error.log'
$server = Start-Process -PassThru -FilePath $pythonCommand -ArgumentList @('-u', ('"' + $serverScript + '"')) -WorkingDirectory $PSScriptRoot -WindowStyle Hidden -RedirectStandardOutput (Join-Path $logFolder 'server.log') -RedirectStandardError $errorLog
for ($attempt = 0; $attempt -lt 30; $attempt++) {
    Start-Sleep -Seconds 1
    try {
        $health = Invoke-RestMethod 'http://127.0.0.1:8765/api/health' -TimeoutSec 2
        if ($health.app -eq 'Chunavwala Converter') {
            Start-Process 'http://127.0.0.1:8765'
            Write-Host 'Chunavwala Converter is running at http://127.0.0.1:8765'
            exit 0
        }
    } catch { }
    if ($server.HasExited) { break }
}
# Show the reason here, so that nobody has to look for the log file.
if (Test-Path -LiteralPath $errorLog) { Get-Content -LiteralPath $errorLog -Tail 8 | ForEach-Object { Write-Host $_ } }
throw "App did not start. The reason is shown above. Full log: $errorLog"
