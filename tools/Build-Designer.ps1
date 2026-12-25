$ErrorActionPreference = 'Stop'
Push-Location (Join-Path $PSScriptRoot '..')
try {
    cargo build --profile designer --target wasm32-unknown-unknown -p calcforms-designer-page
    if ($LASTEXITCODE) { throw 'Designer page build failed' }
    wasm-bindgen --target web --no-typescript --out-dir target/designer-web target/wasm32-unknown-unknown/designer/calcforms_designer_page.wasm
    if ($LASTEXITCODE) { throw 'wasm-bindgen failed' }
    cargo build -p calcforms-designer-cli
    if ($LASTEXITCODE) { throw 'Designer CLI build failed' }
} finally { Pop-Location }
