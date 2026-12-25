# Excel UserForm exports

These are unmodified exports through Excel 16.0's VBComponents API on Windows
on 25 December 2026. The project was a fresh workbook with no user macros.
The form has no event code. To reproduce, add a form (component type 3), name
it Blank, set Width to 240 and Height to 180, and export to Blank.frm.
Call Designer.Controls.Add("Forms." & kind & ".1") without changing the
properties in this order, then export the same form to Samples.frm.

| Kind | Width (pt) | Height (pt) |
|---|---:|---:|
| Frame | 216 | 144 |
| MultiPage | 144 | 108 |
| TabStrip | 144 | 108 |
| Label | 72 | 18 |
| TextBox | 72 | 18 |
| ComboBox | 72 | 18 |
| ListBox | 72 | 72 |
| CheckBox | 108 | 18 |
| OptionButton | 108 | 18 |
| ToggleButton | 36 | 40 |
| CommandButton | 72 | 24 |
| ScrollBar | 12.75 | 63.8 |
| SpinButton | 12.75 | 25.5 |
| Image | 72 | 72 |

These sizes come from programmatic creation. Equivalence with a click in
the Toolbox remains to be checked.

In a separate run, exporting BeforeEdit, renaming the component to AfterEdit
and exporting to ChosenFile.frm left the first pair in place. Both Begin and
VB_Name said AfterEdit. OleObjectBlob named ChosenFile.frx. The caption
"Café 東" produced the bytes 43 61 66 E9 20 3F on this Windows-1252 system.
CalcForms refuses unrepresentable text to prevent that loss.
