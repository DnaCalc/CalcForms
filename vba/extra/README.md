# CalcFormsExtra

Controls that MSForms doesn't have, for an application's own windows. `vba/calcforms` stays a strict
copy of MSForms; this library stands beside it and refers to it as `MSForms`.

A control here implements `MSForms.IOxControl` and is put on a form with
`Form.Controls.AddControl Control, Name`. A control that opens a list over the form also implements
`MSForms.IOxDropDown`.

| Control | What it is |
| --- | --- |
| `ColorPalette` | Colors to choose from, on the form or, with `DropDown = True`, in a list that a colored box opens |
