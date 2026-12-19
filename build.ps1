# Run from the source directory with PowerShell.
[CmdletBinding()]
param([string]$Python = (Join-Path $PSScriptRoot '.venv\Scripts\python.exe'))

$ErrorActionPreference = 'Stop'
$Python = (Get-Command $Python -CommandType Application -ErrorAction Stop).Source
$Spec = Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.spec' -File
if (@($Spec).Count -ne 1) { throw 'Expected a single PyInstaller spec file.' }
Push-Location -LiteralPath $PSScriptRoot
try {
    & $Python -B -X utf8 -m unittest discover -s tests -v
    if ($LASTEXITCODE -ne 0) { throw 'Regression tests failed.' }
    & $Python -X utf8 -m PyInstaller --noconfirm --clean $Spec.FullName
    if ($LASTEXITCODE -ne 0) { throw 'PyInstaller failed.' }
    $Exe = Join-Path $PSScriptRoot ("dist\" + $Spec.BaseName + '.exe')
    Get-FileHash -LiteralPath $Exe -Algorithm SHA256 | Format-List Hash, Path
}
finally {
    Pop-Location
}
