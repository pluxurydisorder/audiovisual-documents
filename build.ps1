param(
    [ValidateSet("all", "docx", "html", "pdf", "check", "clean")]
    [string]$Target = "all"
)
$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $Root

$PyLauncher = Get-Command py -ErrorAction SilentlyContinue
if ($null -ne $PyLauncher) {
    & py -3 scripts/build.py $Target
} else {
    $Python = Get-Command python -ErrorAction SilentlyContinue
    if ($null -eq $Python) {
        Write-Error "Python не найден. Установите Python 3.9+ и перезапустите PowerShell."
        exit 1
    }
    & python scripts/build.py $Target
}
if ($LASTEXITCODE -ne 0) { throw "Сборка завершилась с кодом $LASTEXITCODE" }
