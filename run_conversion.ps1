param(
    [string]$Pdf = 'C:\Users\darsh\Downloads\S24_310_001.pdf',
    [string]$Template = 'C:\Users\darsh\Downloads\AC_S04_151_Merged.xlsx',
    [string]$Output = '',
    [string]$Pages = '',
    [switch]$Overwrite
)
$ErrorActionPreference = 'Stop'
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
if (-not $Output) { $Output = Join-Path $PSScriptRoot 'outputs\voter_conversion\S24_310_001.xlsx' }
$venvPython = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
$pythonCommand = if (Test-Path -LiteralPath $venvPython) { $venvPython } else { 'python' }
$converterArgs = @((Join-Path $PSScriptRoot 'voter_pdf_to_excel.py'), '--pdf', $Pdf, '--template', $Template,
                  '--output', $Output, '--device', 'gpu:0', '--english', 'transliterate')
if ($Pages) { $converterArgs += @('--pages', $Pages) }
if ($Overwrite) { $converterArgs += '--overwrite' }
& $pythonCommand @converterArgs
exit $LASTEXITCODE
