# One DNA Calc dialog drawn by CalcForms, in a browser

A trial, not a product part. It opens DNA Calc's **Series** dialog on CalcForms controls and draws
it on a canvas. DNA Calc's own dialog model (`apps/dna-kit/src/dialog/model.rs`) decides access keys,
Enter, Escape and which fields are enabled; only the drawer is replaced. No code in DNA Calc changes.

- `vba/`: two modules on top of the CalcForms library. `Dialog.bas` makes the controls, `Watch.cls`
  reports their changes.
- `src/lib.rs`: loads the library in a VM of its own, lays the dialog out and passes keys and mouse on.
- `src/web.rs`: the text measurer and the painter for a canvas.
- `src/series.rs`: a copy of the dialog's specification from DNA Calc.
- `web/`: the page. `trial.times` in the console holds the timings.

It needs `CalcVBA` and `DnaCalc` checked out beside this repository, as `../calcvba` and
`../dnacalc`, and wasm-bindgen 0.2.117 on the PATH.

    cargo test the_series
    ./build.sh
    python3 -m http.server --directory web

`node compare.cjs calcforms web` times it in Chrome through Playwright; `node compare.cjs dnacalc
<bundle folder>` times the present dialog in DNA Calc's page the same way. `CHROME` and `PLAYWRIGHT`
name the browser and the Playwright module.
