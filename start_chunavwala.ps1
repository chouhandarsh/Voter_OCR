$ErrorActionPreference = 'Stop'
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$venvPython = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
$pythonCommand = if (Test-Path -LiteralPath $venvPython) { $venvPython } else { (Get-Command python).Source }
try {
    $health = Invoke-RestMethod 'http://127.0.0.1:8765/api/health' -TimeoutSec 2
    if ($health.app -eq 'Chunavwala Converter') { Start-Process 'http://127.0.0.1:8765'; exit 0 }
} catch { }
& $pythonCommand -c "import fastapi, uvicorn, multipart, pyodbc, python_calamine"
if ($LASTEXITCODE -ne 0) {
    Write-Host 'Installing the local interface dependencies...'
    & $pythonCommand -m pip install -r (Join-Path $PSScriptRoot 'requirements-web.txt')
    if ($LASTEXITCODE -ne 0) { throw 'Interface dependency installation failed.' }
}
$logFolder = Join-Path $PSScriptRoot 'outputs\chunavwala'
New-Item -ItemType Directory -Force -Path $logFolder | Out-Null
$serverScript = Join-Path $PSScriptRoot 'chunavwala_server.py'
Start-Process -FilePath $pythonCommand -ArgumentList @('-u', ('"' + $serverScript + '"')) -WorkingDirectory $PSScriptRoot -WindowStyle Hidden -RedirectStandardOutput (Join-Path $logFolder 'server.log') -RedirectStandardError (Join-Path $logFolder 'server-error.log')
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
}
throw "App did not start. Check $logFolder\server-error.log"
