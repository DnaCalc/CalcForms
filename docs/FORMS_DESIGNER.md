# CalcForms Designer

This is the in-development W012 designer. It opens an exported VBA UserForm
with a matching .frx. It never compiles the form's own module. Use copies
of important forms until you have checked them in both target hosts.

## Build and launch

The standalone editor opens a native window. The designer is a VBA
project in [vba/designer](../vba/designer). It runs in CalcVBA alongside
the MSForms and CalcFormsExtra libraries. Both the desktop host and the
embeddable canvas use this project. The edited form is data and cannot
supply executable modules to that session.

Build the Windows application with Rust from the CalcForms checkout.

```powershell
cargo build -p calcforms-designer-cli
target/debug/calcforms-designer new Demo.frm --size 420x300
target/debug/calcforms-designer open Demo.frm
```

For a faster native build, run `cargo build --profile designer -p calcforms-designer-cli`.
On Windows double-click `target/designer/calcforms-designer.exe` to pick an
exported form, or drop a .frm onto the executable in Explorer. Keep its
matching .frx in the same directory.

For the optional embedded host, install the wasm32-unknown-unknown target
and wasm-bindgen 0.2.117. Run `pwsh -File tools/Build-Designer.ps1`.
The equivalent Cargo commands are

```sh
cargo build --profile designer --target wasm32-unknown-unknown -p calcforms-designer-page
wasm-bindgen --target web --no-typescript --out-dir target/designer-web target/wasm32-unknown-unknown/designer/calcforms_designer_page.wasm
cargo build -p calcforms-designer-cli
```

Only the serve command reads the generated WebAssembly files from
target/designer-web in the build checkout. Keep that folder in place.
Stop the local process when you close the tab. Each process serves one form.

Any editor can run the open command with the full path to the selected
.frm file. In VS Code, add a process task to the tasks array in tasks.json.
Adjust the executable path for your checkout.

```json
{
  "label": "Design VBA form",
  "type": "process",
  "command": "C:/Work/DnaCalc/CalcForms/target/debug/calcforms-designer.exe",
  "args": ["open", "${file}"],
  "problemMatcher": []
}
```

For an embedded editor use the [host protocol](specs/FORMS_DESIGNER_HOSTS.md).

## Editing

Choose a tool and click or draw on the form. Double-click a tool to keep
using it. Press Escape to return to the pointer. Shift-click or Ctrl-click
to change the selection. The last control supplies the alignment reference.
Drag a handle to resize. Hold Alt to suppress grid snapping or Shift to
constrain motion. Use the wheel to pan and Ctrl-wheel to zoom.

| Keys | Action |
|---|---|
| Alt+B | Choose an object. Ctrl+Enter adds or removes it from the selection |
| Alt+T | Choose a tool with arrow keys and Enter |
| Alt+E, Alt+O, Alt+V, Alt+P | Edit, Format, View and Page menus |
| F2, F4 | Rename or choose a property |
| Tab, Shift+Tab | Move through controls |
| Arrows, Shift+arrows | Move or resize |
| Ctrl+arrows | Move by one screen pixel at 100% |
| Ctrl+J, Ctrl+K | Bring forward to the front or send to the back |
| Ctrl+Z, Ctrl+Y, Ctrl+S | Undo, redo, save |
| F7, double-click | Request code or a default event |

Select a property value to edit it. Enter accepts and Escape cancels.
For a color, pick a swatch with the mouse or arrow keys. The palette also
offers system colors and a custom OLE value with red in the low byte. Select a Frame before
opening View → Tab order to change only that group's tab sequence.
Click a name, use Move up or Move down, then OK. With the keyboard,
use the arrows to select, Shift+arrows to reorder and Enter to accept.

Select Font to open the font dialog. Tab switches between family and size.
Ctrl+B, Ctrl+I and Ctrl+U toggle bold, italic and underline. Select Picture
to load or clear an image. The Windows picker and embedded host accept
BMP, GIF, JPEG and ICO. A PNG needs conversion to BMP, which loses
transparency. The editor asks before converting. The image limit is
16 MB and 4096 pixels on each side. Animated GIFs show their first frame.

In the standalone editor double-clicking a control or pressing Enter
locates its default event in the exported file. If the procedure is
missing the designer stages an empty procedure for the next save.
The status bar shows its line number. A host receives an open_code
request instead and owns all changes to the module text.

Renaming a component changes the VBA name. The export files retain the paths
you chose, as observed in Excel. Event procedures keep their old names.
Folders with a .basproj file use UTF-8. Use --utf8 for other ASCII-only files that will receive UTF-8 text. The standalone
fallback is Windows-1252 and unrepresentable characters prevent saving.

## Automation

```text
calcforms-designer check Demo.frm
calcforms-designer show Demo.frm
calcforms-designer apply Demo.frm edits.json --out Revised.frm
calcforms-designer draw Revised.frm Revised.png --scale 2
calcforms-designer snapshot Revised.frm Editor.png
```

An edits file contains an array of commands. Coordinates are in points.
An array nested inside the outer array is one undo step.

```json
[
  {"op":"add","kind":"Frame","name":"Delivery","left":12,"top":12,"width":180,"height":80},
  {"op":"add","kind":"OptionButton","name":"Collect","parent":"Delivery","left":6,"top":12},
  {"op":"set","name":"Collect","property":"Caption","value":"Collect from store"},
  {"op":"add","kind":"OptionButton","name":"Post","parent":"Delivery","left":6,"top":36},
  {"op":"tab_order","parent":"Delivery","names":["Post","Collect"]}
]
```

Omitting --out updates the original pair. A save rereads code from disk.
A competing design change stops the save. If the editor cannot parse the
pair, the window displays a read-only diagnostic and refuses edits and
saves. The CLI check command also reports the error. Recovery files ending in .bak
hold the previous pair if replacement was interrupted. Copy both to a safe
directory and remove the .bak suffix there before reopening. Keep .new
files for diagnosis until you have verified the recovered pair.

## Verification

Set PLAYWRIGHT to the installed Node module directory and CHROME to the
browser executable. Run `pwsh -File tools/Test-Designer.ps1`. This runs the
file, edit and desktop tests, builds both hosts and exercises mouse and
keyboard editing in Chrome. It also reports how long drag events take
on a 200-label form. Each browser test prints its own folder under target. The
[Excel checklist](evidence/W012_forms_designer/excel-checks/README.md)
includes a saved pair and the Windows observations.
