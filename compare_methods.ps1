param(
    [string]$Pdf = 'C:\Users\darsh\Downloads\318_Maharajganj\318_Maharajganj\S24_318_001.pdf',
    [string]$Template = 'C:\Users\darsh\Downloads\AC_S04_151_Merged.csv',
    [string]$OutputFolder = '',
    [string]$ModelDirectory = ''
)
$ErrorActionPreference = 'Stop'
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
if (-not $OutputFolder) {
    $OutputFolder = Join-Path ([Environment]::GetFolderPath('UserProfile')) ('Downloads\OCR_Comparison_' + (Get-Date -Format 'yyyyMMdd_HHmmss'))
}
$venvPython = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
$pythonCommand = if (Test-Path -LiteralPath $venvPython) { $venvPython } else { 'python' }
$comparisonArguments = @((Join-Path $PSScriptRoot 'compare_methods.py'), '--pdf', $Pdf,
    '--template', $Template, '--output-dir', $OutputFolder)
if ($ModelDirectory) { $comparisonArguments += @('--model-dir', $ModelDirectory) }
Write-Host "Both Excel files and the differences report will be saved in: $OutputFolder"
& $pythonCommand @comparisonArguments
$comparisonExit = $LASTEXITCODE
if ($comparisonExit -ne 0) {
    Write-Host 'Comparison needs attention. Read the error above. No fake OCR result was substituted.'
}
exit $comparisonExit
