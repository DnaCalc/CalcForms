$ErrorActionPreference = 'Stop'
Push-Location (Join-Path $PSScriptRoot '..')
try {
    cargo test -p calcforms-formfile -p calcforms-designer -p calcforms-designer-cli
    if ($LASTEXITCODE) { throw 'Designer tests failed' }
    & ./tools/Build-Designer.ps1
    cargo build -p calcforms-designer --example export_ev
    if ($LASTEXITCODE) { throw 'Could not build the fixture exporter' }
    if (!$env:CHROME -and $IsWindows) { $env:CHROME = "$env:ProgramFiles/Google/Chrome/Application/chrome.exe" }
    node experiments/designer-host/check.cjs
    if ($LASTEXITCODE) { throw 'Chrome designer test failed' }
    node experiments/designer-host/embedded.cjs
    if ($LASTEXITCODE) { throw 'Embedded keyboard exercise failed' }
    node experiments/designer-host/readonly.cjs
    if ($LASTEXITCODE) { throw 'Read-only diagnostic exercise failed' }
    node experiments/designer-host/benchmark.cjs
    if ($LASTEXITCODE) { throw '200-control drag exercise failed' }
} finally { Pop-Location }
