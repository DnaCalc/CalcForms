# A workbook's modal form in a browser

A trial, not a product part. The page reads `order-entry.xlsm`, runs a macro that shows its form, and
the macro waits at `Show` until the form closes. A `MsgBox`, in the macro or in one of the form's
handlers, waits in the same way. All of it is VBA on CalcVBA's VM: the page only passes input on,
draws the Scene and shows VBA's messages.

- `src/lib.rs`: the page's calls on `calcforms_calcvba_adapter::session::FormSession`.
- `web/`: the page. The macro's text can be edited there.
- `check.cjs`: plays the input that Excel's answers were recorded with, in Chrome, and compares
  state, event order and focus after each step.

It needs wasm-bindgen 0.2.117 on the PATH.

    ./build.sh
    python3 -m http.server --directory web
    node check.cjs

`?file=all-controls.xlsm&form=Ev` shows a form with every control type, and
`?file=controls.xlsm&form=UserForm1` a small one, both without the workbook's macros.

Not here yet: a form shown modeless, and a message in `UserForm_Initialize`.
