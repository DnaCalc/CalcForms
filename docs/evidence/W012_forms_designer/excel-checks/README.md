# Excel checks

Ev.frm and Ev.frx came from the designer browser test using the project's
all-controls.xlsm fixture. Keep them together. The form contains the original
fixture's VBA. Review the code before choosing to run it.

On 25 December 2026, Excel 16.0 on Windows imported the pair through
VBComponents.Import into a temporary workbook. The designer reported 25
controls. Frame2 contained OptionButton3 (Collect, TabIndex 1) and
OptionButton4 (Send by post, TabIndex 0). Default, Cancel and Apply each had
Top 324. Excel exported the component again. The check did not run macros.

1. In a disposable workbook import Ev.frm from the Visual Basic editor.
   Record any message and compare the design with [the preview](preview.png).
2. Inspect the Delivery group and the three buttons. After reviewing the
   code, run the form and compare display and tab traversal. Record differences
   caused by Initialize separately.
3. Export to an empty directory. Compare the two control trees with
   calcforms-designer show and keep the new pair for a stream comparison.
4. In a new component measure Toolbox click sizes, default grid, drag into
   Frame, paste position and TabIndex, stacking, default events, spacing,
   Arrange Buttons and Center in Form. Export before and after each change.
   Include the ShapeCookie and client-size rectangle checks in W012 §11.

![Browser designer](designer.png)

## Rules awaiting a direct VBE check

The following behaviors are assumed from the brief or from programmatic
creation. Recheck each with the same version and DPI in Excel.

| Assumed behavior | Check in Excel |
|---|---|
| A click uses the [programmatic sizes](../../../../crates/calcforms-formfile/templates/README.md). | Click once with each tool and compare Width and Height. |
| The initial grid is 6 pt. | Inspect the Options dialog in a fresh profile and export a new form. |
| Default Click and Change declarations have no parameters. | Double-click each control and compare the first procedure line. |
| A drop onto a Frame changes the parent. | Drag in and out, then inspect the Frame's Controls collection. |
| The last selection anchors alignment and spacing changes use the grid. | Set three unequal sizes and record the results of Increase, Decrease, Center and Arrange. |
| Paste offsets the copy by one grid step and appends it in tab order. | Paste twice and inspect positions and TabIndex. |
| Later controls paint over earlier ones. | Overlap labels, change the order, export, reopen and compare. |
| A structure change advances ShapeCookie. | Export before and after moving, adding and deleting one control and compare the records. |
| A client-sized resource rectangle can be retained during edits. | Import, resize, export and compare the rectangle and ClientWidth and ClientHeight. |
