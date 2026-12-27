# RefEdit

Excel's control for a reference, as a library of that name: a text box with a button at its end that
folds the form away while the person points at cells. A workbook's form that holds one opens with it
(`calcforms-calcvba-adapter::office`), and an application's own windows can use it too.

The control knows no sheet. Its host does the pointing:

- `OxReducer.PickState` says whether a RefEdit has the focus, its text, its selection, its place on the
  form and whether the form is folded. A workbook's form tells the same to `CalcForms.Pump.Picks`.
- `OxReducer.TakePick` gives the box its new text, which counts as typed: `Change` runs.
- `OxReducer.FoldPick`, the button, Enter and Escape fold the form or bring it back. The host then shows
  only the box.

Without such a host it is a text box, and its button raises `DropButtonClick`.

Names and members are those of `REFEDIT.DLL` (Excel 16.0.20729). `MouseIcon`, `CurX`, `CurY`,
`CanPaste`, `Copy`, `Cut`, `Paste` and `RowSource` are missing, as is `Controls.Add("RefEdit.Ctrl")`.
