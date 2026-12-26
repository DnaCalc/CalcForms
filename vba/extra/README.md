# CalcFormsExtra

Controls that MSForms doesn't have, for an application's own windows. `vba/calcforms` stays a strict
copy of MSForms; this library stands beside it and refers to it as `MSForms`.

A control here implements `MSForms.IOxControl` and is put on a form with
`Form.Controls.AddControl Control, Name`. A control that opens a list over the form also implements
`MSForms.IOxDropDown`.

| Control | What it is |
| --- | --- |
| `ColorPalette` | Colors to choose from, on the form or, with `DropDown = True`, in a list that a colored box opens |
| `Gallery` | Pictures to choose from in lines, with headings, lines and rows over the whole width between them |
| `MenuList` | The rows of a menu, with pictures, check marks, access keys, shortcuts, submenus, lines and headings |
| `RibbonButton` | A picture and a caption, large or small, that can be on or off and can have an arrow for a menu |
| `RibbonGroup` | The caption and the edge line of a group of a ribbon, with a corner button |
| `SheetTabs` | The tabs of a workbook's sheets: active, selected, colored, marked, dragged to another place, scrolled, with a button for a new one |
| `Slider` | A value on a line, with a mark in the middle, as for a zoom |
| `TreeList` | Rows with rows below them that open and close, with a paler text at the right and check boxes. `AddList` takes any number of rows at once, and a closed one can have its rows given when it is opened |

`SpinEdit` is no control: it joins a `TextBox` and a `SpinButton` on a form into one box for a number,
with a unit, a range and a step.

`ExPaint.bas` holds what they paint alike.
