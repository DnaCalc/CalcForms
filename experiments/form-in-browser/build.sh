#!/bin/sh
# Builds the page into web/. Needs wasm-bindgen 0.2.117 on PATH. Serve web/ to open it.
set -e
cd "$(dirname "$0")"
target=${CARGO_TARGET_DIR:-target}
cargo build --lib --profile web --target wasm32-unknown-unknown
wasm-bindgen --target web --no-typescript --out-dir web/pkg "$target/wasm32-unknown-unknown/web/form_in_browser.wasm"
cp ../../fixtures/workbooks/data-entry/order-entry.xlsm ../../fixtures/workbooks/designer/*.xlsm web/pkg/
