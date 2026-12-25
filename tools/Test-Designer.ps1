$ErrorActionPreference = 'Stop'
Push-Location (Join-Path $PSScriptRoot '..')
try {
    & ./tools/Build-Designer.ps1
    cargo build -p calcforms-designer --example export_ev
    if ($LASTEXITCODE) { throw 'Could not build the fixture exporter' }
    if (!$env:CHROME -and $IsWindows) { $env:CHROME = "$env:ProgramFiles/Google/Chrome/Application/chrome.exe" }
    node experiments/designer-host/check.cjs
    if ($LASTEXITCODE) { throw 'Chrome designer test failed' }
} finally { Pop-Location }
