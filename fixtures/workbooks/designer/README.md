# Forms saved by Excel's designer

Own work, copied from DNA Calc's `apps/dnacalc/tests/fixtures/userforms/` (dc-3ir9d). Excel 16.0 build
20625 saved both forms on 2026-12-10; their designer storage is as Excel wrote it.

- `all-controls.xlsm`: form `Ev`, with one of every MSForms control type, a Frame with controls, and a
  MultiPage with two pages.
- `controls.xlsm`: form `UserForm1`, a small entry form.

`crates/calcforms-calcvba-adapter/tests/saved_controls.rs` reads them with its own macros, because their
macros write to a worksheet. `experiments/form-in-browser` shows them.
