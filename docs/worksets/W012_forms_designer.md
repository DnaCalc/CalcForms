# Brief: a Forms Designer for VBA UserForms

For Codex. Written 25 December 2026 against CalcForms `6c3af8df`, CalcVBA `fced0e52` and DnaCalc `c9438e41`. This brief and those three public repositories are all you need.

## Revised direction from the owner

The follow-up instructions supersede the original browser-first and Rust
designer requirements below. The editor is a VBA project. Standalone
open uses the native CalcForms window. An embedded browser supplies a
canvas for the very same editor. Keep new controls in the editor project
and limit changes in CalcForms itself to low-level needs. The original
brief is retained below as the reference for features and acceptance.

## 1. The goal

A person opens a VBA UserForm, moves and changes its controls with the mouse, keyboard and a Properties panel, and saves it. The saved form runs in DNA Calc and in Excel. A form that Excel's own designer saved can be opened, changed and saved without losing anything the designer does not understand.

It should feel familiar to someone who knows the form designer in Excel's VBA editor (the "VBE"). Where a modern habit is plainly better, such as undo over many steps, zoom and live alignment lines, take it.

**The finished job:** open Excel's own `all-controls` form, add a Frame with two option buttons, line up three buttons, set captions, colors and tab order, undo and redo all of it, save, and see the same form running. The work is done when that passes as an automated browser test on Linux, and Excel's checks are ready for someone with Excel to run.

That form is inside `fixtures/workbooks/designer/all-controls.xlsm`, form `Ev`. The test takes its `.frm` and `.frx` out with CalcVBA's `Project::form_files`, then opens those.

### Words used here

| Word | Meaning |
|---|---|
| CalcForms | Our replacement for Microsoft's MSForms library. Its controls are written in VBA and draw themselves. MIT licence |
| CalcVBA | Our VBA compiler and runtime, which runs CalcForms |
| DNA Calc | Our spreadsheet, for Windows, Linux and the browser |
| `.frm` and `.frx` | The two files of an exported form: text with the code, and a binary file with the controls |
| Host | The program that shows the designer: an editor, DNA Calc, or the designer's own small program |

## 2. Where it runs, and how editors open it

**One designer, built on CalcForms throughout and used by every host.** The form being edited, the Toolbox, the Properties panel, the menus and the dialogs are all CalcForms. In the first version it is shown in a web page, which gives it a canvas to draw on and passes on the mouse and keys. A small program, `calcforms-designer`, serves that page on the same computer and reads and writes the files.

| Host | How it opens the designer |
|---|---|
| Any editor, on Windows, Linux or Mac | Runs `calcforms-designer open Form1.frm`. The designer opens in the default browser |
| An editor with a web view, such as VS Code | Runs `calcforms-designer serve Form1.frm --host`, reads the address from its first output line, and shows it in a tab |
| DNA Kode, the VBA editor on Windows | The same `serve` command, shown in a web view inside its own window |
| DNA Calc | Its own page includes the designer page's library directly and passes the form as bytes. No server |

Why: the designer and the running form look the same, there is one designer to maintain, and CalcForms gets a demanding program of its own to prove itself on. The web page is only the first place to show it. CalcForms can also draw in a native window (`calcforms-pal-win`), so keep everything but the thin page layer free of the browser. A native window is not part of this work.

You build the designer, the program, the host interface and one sample host. Other people connect DNA Kode and DNA Calc. **Do not change CalcVBA or DnaCalc**. DNA Kode is developed separately. If you need something from any of them, write it in `docs/handovers/` in CalcForms and carry on with what does not depend on it.

## 3. Scope

**In the first version**

- The UserForm and all 14 MSForms control types: Label, TextBox, ComboBox, ListBox, CheckBox, OptionButton, ToggleButton, Frame, CommandButton, TabStrip, MultiPage, ScrollBar, SpinButton, Image.
- New form, open, save; `.frm` with `.frx`.
- Toolbox, design surface, Properties panel, Tab Order, the VBE's Format menu, copy and paste, undo and redo, zoom.
- Pictures in the formats the file can hold.
- Keyboard use and screen readers.
- A command line that checks a form, applies edits from a JSON file and draws a picture of it. Scripts and AI agents use this too.

**Kept in the file but not editable**

- Controls from outside MSForms, such as RefEdit, ListView or a third-party control. Show a labelled box in their place. They can be moved, but resized only when the format stores the size outside the control's own data. Their own data is never touched.
- MouseIcon, and any property that the format has and our table does not.
- WMF and EMF pictures: keep them, show a placeholder.

**Not part of this**

- A code editor. The host has one.
- ActiveX controls on worksheets, .NET Windows Forms, VB6 forms with nested `Begin` blocks.
- Opening an `.xlsm` for saving. Reading a form out of one for a test or a picture is fine. DNA Calc puts a changed form back into a workbook later.
- `VBComponent.Designer`, the interface VBA code uses to change forms.
- Drawing Windows Common Controls. That is CalcForms workset W011.

## 4. What exists already

All paths are in CalcForms unless another repository is named.

| What | Where | State |
|---|---|---|
| Reader for the binary form | `crates/calcforms-calcvba-adapter/src/designer.rs`, public as `office::read_saved_form` | Reads all 14 types, nested Frames, MultiPages, pictures. **It is lossy**: it is made for running a form |
| Record reader and writer | Same file, private: `Bytes`, `Record`, and the layouts `FORM`, `SITE`, `MORPH`, `LABEL` and others | Good foundation, see below |
| Changing one control's record, everything else byte for byte | Same file: `rewritten`, `new_record` | Used when DNA Calc saves ActiveX controls. Covers a few properties |
| `.frm`/`.frx` to and from a workbook | CalcVBA `crates/calcvba-office/src/storage.rs`: `export_form`, `import_form` | Works. Changing a form's code works. **A new form module is refused**, so leave that to us |
| A saved form running in a browser | `experiments/form-in-browser` | Works, with a Chrome check. **Your starting point for the page** |
| Painting on a canvas | `crates/calcforms-pal-web`: `paint`, `CanvasShaper` | Works |
| Painting to a PNG without a browser | `crates/calcforms-pal-win/src/raster.rs`: `render_scene_to_png` | The crate's name says Windows; its raster part also builds on Linux |
| Building a form from data, changing properties without compiling again | DnaCalc `apps/dna-forms` (`src/runtime.rs`, `vba/Host.bas`) | Works. **Copy its approach**, with attribution in the commit message |
| Every control's role, name, value and rectangle | `FormSession::accessibility()`, parsed by `calcforms-pal::accessibility::AccessibilitySnapshot` | Use it for places inside a MultiPage or Frame |
| The file format as data: 98 properties with types, defaults and which control has them | `docs/evidence/W010_complete_msforms_object_model_parity/beads/oxforms-jbjp.3/ms_oforms_persistence_facts.v1.json` | Large. Query it with a script |
| MSForms' type library as data: members, enum names, events | Same folder, `oxforms-jbjp.2/fm20_typelib_facts.v1.json` | Source for the Properties panel and for event procedures |
| `.frm` text facts from real Excel exports | Same folder, `oxforms-jbjp.43/frm_frx_export_facts.v1.json` | |
| Real forms that Excel saved | `fixtures/workbooks/**`, `fixtures/forms-persistence/**` | Your test files. `fixtures/frm/w009-materialization/*.frx` is not a real one |

**Tried on 25 December, on Linux with Rust and Chrome:**

- `cargo test -p calcforms-calcvba-adapter --lib designer` passes. The first build took 2 minutes on 4 cores.
- `experiments/form-in-browser/build.sh` builds in 2½ minutes, and `node check.cjs` passes: nine steps of input agree with Excel's recorded answers.
- **The main risk was tested.** The `f` stream of a form holds its own record and one record for each control. I read and wrote back every such record in 16 real forms, some of them the same form in two files: all 24 streams and 96 control records came out byte for byte the same. This used today's `Record::write` with the layouts `FORM` and `SITE`. So a lossless editor is possible on the existing code.
- Some `f` streams have 16 to 24 bytes after the control records, which today's reader ignores. The place matches the format's `FormDesignExData`, the design surface's settings such as its grid. **You must keep these bytes.**

## 5. The files

### `.frm`

Text: `VERSION 5.00`, a `Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Name` ... `End` block with the window's properties, then `Attribute` lines, then the code.

- The block holds the title (`Caption`), `ClientWidth` and `ClientHeight` in twips (20 to a point), `StartUpPosition`, `ShowModal`, `Tag`, help properties, and `OleObjectBlob = "Form1.frx":0000`. Keep unknown lines and their order.
- The VBE writes the file in the computer's code page. A CalcVBA project folder has it in UTF-8. Detect which one it is, and write back the same one. If a new character doesn't fit the code page, say so and don't save.
- Keep the line endings.
- **The designer owns the part before the code. The code belongs to the editor.** Every save reads the file again and replaces only that part. The one exception is in section 7.
- A renamed form changes the `Begin` line, `VB_Name` and the name of the `.frx` file. The project file that lists the form belongs to the host, so tell the host.

### `.frx`

24 bytes, then an OLE compound file.

| Bytes | Content |
|---|---|
| 0 to 3 | `4C 42 08 00` |
| 4 to 7 | Length of the compound file, little-endian |
| 8 to 23 | Four numbers in twips that look like the window's rectangle: left, top, right, bottom |

In eight of the nine real `.frx` files that I compared, the rectangle starts at 0, 0 and its size is the whole window's, with title bar and borders. For a new form of 240 by 180 points that is 4800 by 3600, where the `.frm` has a `ClientWidth` of 4560 and a `ClientHeight` of 3015. In all nine files the form's record in the `f` stream has exactly the client size of the `.frm`. So:

- When the form is resized, change the client size in the `.frm` and in `f`, and move right and bottom by the same amount. Otherwise keep these 16 bytes.
- The Width and Height that a person sees are the window's, as in the VBE.
- CalcVBA's `export_form` puts the client size in this rectangle instead. Accept such files, and mention it in your handover.

Inside the compound file, as Microsoft's open specification [MS-OFORMS](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/) describes:

- `f`: the form's record, its picture, font and class table, then one site record for each control: name, ID, position, tab index, tag, tip.
- `o`: the data of the simple controls, one after another in the order of the sites.
- `i12` and similar: a storage for each Frame, MultiPage and Page, with its own `f` and `o`. The number is the site's ID.
- `x`: in a MultiPage, the list and order of its pages.
- `\x01CompObj`: keep it. New containers need one; take its content from the real files.

Rules that are easy to miss:

- Coordinates in the file are in 1/100 mm (HIMETRIC). A point is 2540/72 of them. Compare in file units, so that opening and saving never moves a control by rounding.
- Control IDs are unique in the form, and `NextAvailableID` keeps the largest one.
- `ShapeCookie` counts how often the form's type information changed. Raise it when a control is added, removed or renamed. The exact rule is a question for Excel (section 11).
- A control's site has its position. Its size is in its own record, or in the nested form's record for a container.
- A MultiPage also holds a hidden TabStrip with the tabs' captions. Adding, removing or moving a page changes `x`, the TabStrip, the nested storages and the sites together.

### The promise about files

1. **Open and save without a change gives the same bytes in every stream.**
2. **An edit changes only the records it concerns.** Every other record, unknown block and stream stays as it was.
3. A file the reader does not understand opens read-only, with the reason. It is never saved.
4. Saving is safe: write both new files beside the old ones, then put them in place. After a failure, the old pair must still be there or be recoverable. If a file on disk changed since it was opened, ask before replacing it.

## 6. How it should be built

Four new crates in CalcForms:

| Crate | Holds | Must not use |
|---|---|---|
| `calcforms-formfile` | The lossless form file: bytes in, bytes out. Move `Bytes`, `Record` and the layouts here from `designer.rs`, so there is one of each | VBA runtime, browser, file system |
| `calcforms-designer` | The form being edited, the edit commands, undo, selection, snapping, alignment, tab order, the property table, clipboard content | VBA runtime, browser, file system |
| `calcforms-designer-page` | The thin page layer: canvas, mouse, keys, unseen elements, and the running CalcForms library that draws the form and the panels | Rules that belong in `calcforms-designer` |
| `calcforms-designer-cli` | The program `calcforms-designer`: files, the local server, the command line | |

Keep the adapter's public names working, because DNA Calc uses them: `office::{WorkbookForm, ControlKind, PersistedControl, PersistedPage, SavedForm, read_saved_form}`, `sheet`, `session`, `surface`, `extra`.

**The model holds raw records.** `PersistedControl` cannot be the model, because it has already lost data. The model is a tree of containers and controls in which each part keeps its original bytes and its decoded record. A property is a view on a record, with one table that says for each control type: the name, the type, where it is stored, its default, its choices, and its category. The Properties panel, the checks, the command line and the drawing all use this table.

**Every change is a command** with plain data, such as `move`, `resize`, `set`, `add`, `delete`, `reparent`, `order`, `tab_order`, `add_page`, `move_page`, `rename`. Mouse, keyboard, panel, host and command line send the same commands. One drag is one undo step. After undo of everything, the file equals the original, byte for byte.

**Drawing.** The form is drawn by CalcForms itself, from one compiled library, without the form's own code. Edits set properties on the live controls; they do not compile again. Handles, the grid, the selection rectangle and alignment lines are a layer of the page above the drawing. While dragging, move outlines in that layer and redraw the form when the mouse goes up.

These differ from a running form:

- Mouse and keys go to the designer, never to the control.
- Hidden controls are shown. Disabled ones look disabled.
- No control has the focus or a caret.
- Clicking a MultiPage's tab shows that page for editing. This is a view, not a change to `Value`.

**The designer's own interface is CalcForms too.** Toolbox, Properties, menus and dialogs are CalcForms forms, in a VBA library of their own, `vba/designer`, that uses `MSForms` and `CalcFormsExtra`. Their VBA shows things and reports what the person did. The rules stay in `calcforms-designer`.

- `CalcFormsExtra` (`vba/extra`) already has `MenuList`, `TreeList`, `Gallery`, `ColorPalette`, `RibbonButton` and `SpinEdit`. Use them.
- **A property grid is missing.** Make `PropertyGrid` in `CalcFormsExtra`: rows with a name and a value, headings that open and close, and an editor in the chosen row (text, list, color, or a button for a dialog). It must not know about the designer, so that others can use it. Only its visible rows are drawn.
- If a control lacks something the designer needs, improve the control. Don't replace it with HTML. `vba/calcforms` stays a strict copy of MSForms, so additions go into `vba/extra`.
- The form being edited and the designer's own forms are separate forms in one VBA session, with one compiled library.
- Once step 5 works, make the Tab Order and font dialogs as `.frm` files with the designer itself, and use those.
- HTML is allowed for three things only: the canvas; unseen elements for typing, input methods and screen readers; and the browser's file chooser. DnaCalc `apps/dna-forms/src/view.rs` and `apps/dna-calc-preview/web/own-forms.js` show how.
- The page works under a Content Security Policy without inline scripts or styles, and loads nothing from another server.
- The panels follow the light or dark setting. The form being edited keeps its own colors.

**Never run the form's code.** Opening a form somebody sent you must be safe.

**The local server** listens on 127.0.0.1 only, on a free port, with a random token in the address. It checks the `Host` and `Origin` headers, and it reads and writes only the pair of files it was started for. Pictures come from the page's own file button.

## 7. What the person can do

### Design surface

- Click selects. Shift or Ctrl+click adds or removes. Dragging on empty space selects with a rectangle, also inside a Frame or a Page. Escape selects the parent.
- The last control of a selection is the reference: white handles, the others filled. The Format commands follow it.
- Drag moves; eight handles resize. Shift keeps one direction, and Alt switches snapping off for the drag. The arrow keys move by one grid step, Shift+arrows resize, Ctrl+arrows move by one pixel at 100%.
- Dropping a control on a Frame or Page moves it into that container, with its new position counted from there. A container can't go into itself.
- The grid is 6 points to start with, can be hidden, and can be 2 to 60 points in each direction. Store it as a setting of the designer. Keep the file's own grid data as it was.
- Zoom from 25% to 400%, sharp at every step.
- Tab goes through the controls in tab order.

### Toolbox

- Click a tool, then click or draw on the form. A double click on a tool keeps it for several controls. Dragging from the Toolbox works too.
- New names are the first free one: `CommandButton1`, `CommandButton2`. Names are unique in the form without regard to case, valid in VBA, and not longer than the format or VBA allows.
- A new MultiPage has two pages and a new TabStrip two tabs.

### Properties

- A list of objects at the top, then Alphabetic and Categorized, as in the VBE. With several controls selected, only the common properties show, and a value that differs is empty.
- True and False, choices as `1 - fmTextAlignLeft`, colors with a palette and the Windows system colors, a font dialog, and picture load and clear.
- A wrong value stays in its field with the reason, and the form keeps the old one.
- **Renaming a control does not rename its event procedures**, as in the VBE. Say so when the code has procedures for the old name, with their names.
- `RowSource` and `ControlSource` are plain text. Nothing reads a worksheet.

### Menus

| Menu | Commands |
|---|---|
| Edit | Undo, Redo, Cut, Copy, Paste, Delete, Select All |
| Format | Align (Lefts, Centers, Rights, Tops, Middles, Bottoms, To Grid), Make Same Size (Width, Height, Both), Size to Fit, Size to Grid, Horizontal and Vertical Spacing (Make Equal, Increase, Decrease, Remove), Center in Form, Arrange Buttons (Bottom, Right), Group, Ungroup, Order (four commands) |
| View | Code (F7), Tab Order, Grid, Zoom |
| Page or tab, on its own menu | New, Delete, Rename, Move |

Microsoft describes each Format command [here](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/format-menu), the grid settings [here](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/options-dialog-box) and Tab Order [here](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/tab-order-dialog-box). Keep the shortcuts: Ctrl+J brings to front, Ctrl+K sends to back.

Copy and paste works between two open designers and keeps the records of each control, pictures included. Pasted controls get free names and are moved by one grid step.

### Event procedures

A double click on a control asks for its usual event: `Click` for CommandButton, Label, Image, CheckBox, OptionButton, ToggleButton, ListBox, Frame and the form; `Change` for TextBox, ComboBox, ScrollBar, SpinButton, MultiPage and TabStrip. The event's exact parameters come from the type library facts.

- **With a host:** send `open_code` with the control, event and full declaration. The host's editor adds the procedure and shows it. The designer does not write to the code, because the editor may have unsaved changes.
- **Without a host:** add the empty procedure at the end of the `.frm` if it isn't there, on the next save, and say in which file and line it stands. This is the only time the designer writes code.

## 8. The interface for hosts

JSON messages with `"version": 1`. The same messages go through `window.postMessage` when the page is inside another page, through a WebSocket to `serve --host`, which passes them on as one JSON object for each line of its standard input and output, and through a Rust function when DNA Calc includes the page.

| Direction | Message | Content |
|---|---|---|
| Program to host | `serving` | The address. Always the first line |
| Designer to host | `ready` | The form's name; whether it is read-only and why |
| | `changed` | Whether there are unsaved changes |
| | `saved` | The files, or the bytes when the host owns them |
| | `renamed` | Old and new name of the form or a control |
| | `open_code` | Control, event, full declaration |
| | `selection` | Names of the selected controls |
| Host to designer | `save`, `undo`, `redo`, `close` | `close` answers whether unsaved changes remain |
| | `command` | Any edit command of section 6 |
| | `select` | Control names |
| | `procedures` | Names of the event procedures in the editor's present text |
| | `theme` | `light`, `dark` or `system` |

Accept messages only from the origin the page was started with. Ignore unknown fields. Answer an unknown message with an error. Write the interface down in `docs/specs/FORMS_DESIGNER_HOSTS.md`.

The command line:

```text
calcforms-designer new Form1.frm [--size 240x180]
calcforms-designer open Form1.frm
calcforms-designer serve Form1.frm --host
calcforms-designer check Form1.frm            every problem, as JSON; exit code 1 if there is one
calcforms-designer show Form1.frm             the form's controls and properties, as JSON
calcforms-designer apply Form1.frm edits.json [--out Other.frm]
calcforms-designer draw Form1.frm Form1.png [--scale 2]
```

## 9. How to begin

1. Clone CalcForms. Read `AGENTS.md`, `CHARTER.md`, `OPERATIONS.md`, and `docs/specs/MSFORMS_PERSISTENCE_MODEL.md` sections 1 to 3. Clone CalcVBA and DnaCalc beside it for reading.
2. Work on `master` in small commits: `git pull --no-rebase`, work, commit, push. No branches and no force pushes. Other people change CalcForms at the same time.
3. Add this brief as `docs/worksets/W012_forms_designer.md`, with an entry in `docs/WORKSET_REGISTER.md` and a link from `docs/SPEC.md`. Make one tracker item for each step of section 10 with `br`. If `br` is not installed and can't be, keep the list in the workset document and say so.
4. Run the starting checks:

```sh
cargo fmt --check
cargo test -p calcforms-calcvba-adapter --lib designer
cargo test -p calcforms-calcvba-adapter --test saved_controls
rustup target add wasm32-unknown-unknown      # and wasm-bindgen 0.2.117 on the PATH
cd experiments/form-in-browser && ./build.sh
PLAYWRIGHT=<folder of the playwright module> node check.cjs
```

Things that will trip you up:

- A fresh clone on Linux can show about a dozen changed files under `docs/evidence`. These are line endings. Never commit them.
- All CalcVBA revisions in the CalcForms manifests must be the same one. Don't move them for this work.
- In a browser build use the adapter with `default-features = false` and `files`, as the experiment does.
- A form and its controls hold each other in memory. Close a form with `OxReducer.Dissolve` and `UserForm.Dissolve`.
- `vba/extra` and the new `vba/designer` are compiled when the crate is built. See the adapter's `build.rs` and `src/extra.rs`.
- The number of VBA calls decides the speed. Never walk all controls for one mouse move or one property.
- `ListBox.Height` can snap to whole rows (`IntegralHeight`). The file's value and the drawn height may differ. Edit the file's value.

## 10. Steps and how each one is shown to work

Do them in order. Each ends with passing tests, a commit and a short note in the workset document. After step 3 there is something to look at, so put a picture in the note from then on.

**1. Lossless files.** `calcforms-formfile` reads and writes `.frm` and `.frx`.
- Every real form in `fixtures/` comes back byte for byte, stream by stream, including the extra bytes after the sites, and the `.frm` text exactly.
- A form in code page 1252 and one in UTF-8 with other letters both survive.
- Cut off or damaged files give an error and never a panic: test every length of one small file and 10,000 random changes with a fixed seed.
- The adapter uses the new crate, and all its tests pass unchanged.

**2. Edits and new forms.** `calcforms-designer` with commands and undo, and the command line `new`, `check`, `show`, `apply`.
- For each of the 14 types: add one, set every property in the table to a second value, save, read back, compare.
- Moving one label changes only its site record. A test compares all other bytes.
- Random edits with a fixed seed, on the real files: after each one the file passes `check`, `read_saved_form` reads it and gives the expected values. Undoing all gives the original bytes.
- MultiPage: add, remove, rename and move pages with controls in them, also inside a Frame.
- A control from outside MSForms keeps its data through all of this. `saved_controls.rs` has such a case (`unknown_control`).
- CalcVBA's `Project::from_folder` accepts a project folder with an edited form, and with a new one.

**3. The drawing.** The page and `draw` show a form with the designer's rules.
- Each real form looks the same in the designer and in the running form at 100% and 150%, apart from the focus, the caret and hidden controls. Compare pixels.
- After a change to a property, the live drawing equals the drawing of the saved file opened afresh.
- The form's code never runs: a form whose `UserForm_Initialize` changes its caption opens unchanged.

**4. Mouse and Toolbox.** Select, move, resize, snap, draw new controls, move into and out of containers, undo.
- Browser tests with real mouse and keyboard input, which then compare the saved file.
- A form with 200 controls: outlines follow the mouse within 16 ms, and a drop is drawn within 100 ms. Report the times and the machine.

**5. Properties, Tab Order, pages, pictures.**
- `PropertyGrid` has tests of its own, without the designer: every kind of row, the keyboard, and 200 rows scrolled.
- Set one property of each kind through the panel for one control and for several.
- Wrong values change nothing.
- Tab Order works on the form, in a Frame and in a Page.
- Load, show, save and clear BMP, JPG, GIF and ICO. The format has no PNG: offer to convert one to BMP, and say that it loses transparency.

**6. Format menu, clipboard, keyboard, accessibility.**
- One test for each Format command, with numbers.
- Copy a Frame with controls and a picture from one designer into another.
- Do the finished job of section 1 with the keyboard alone.
- Panels, menus and controls on the surface have names and roles. The surface reports what is selected and where it is.

**7. The program and hosts.**
- `open` and `serve` work on Linux and Windows. Test on Windows if you have it; otherwise compile for it and say it was not run.
- A sample host page in `experiments/designer-host` uses every message of section 8.
- Requests with a wrong token, `Host` or `Origin` are refused.
- A crash simulated between the two file writes loses nothing. A change by another program is noticed.
- A user guide, `docs/FORMS_DESIGNER.md`, with how to call it from VS Code and from any editor.
- The handover in `docs/handovers/` says what DNA Kode, CalcVBA and DNA Calc each have to do. It must cover how a new or changed form gets into the open workbook, and that a `.frx` file is not part of CalcVBA's language service today.

**8. The whole job.** A test shows that the page has no visible HTML controls. The test of section 1 runs from one command. All starting checks and `cargo clippy --workspace --all-targets -- -D warnings` pass, or failures that were there before you began are listed as such.

## 11. Excel

You probably have no Excel. Don't wait for it, and don't guess silently.

- Behaviour comes from Microsoft's published documents, the facts in the repository, or watching Excel from outside. **Never read, trace or decompile Office's files or processes.** That is a fixed rule here.
- Mark each rule you took from general knowledge as `assumed`, in one list with a test beside each. A later answer from Excel then changes one place.
- Make a folder `docs/evidence/W012_forms_designer/excel-checks/`. It holds the forms your tests saved, and a short page of steps for a person with Excel.

Excel should answer these, and we will run them:

1. Does each saved form import without a message, look the same in the VBE and run? Which bytes change when Excel saves it again?
2. The size of each control type when you click with its tool instead of drawing.
3. The grid's starting size and what a new form writes in its extra design data.
4. Which event a double click opens for each control type.
5. Whether dragging a control onto a Frame moves it into the Frame.
6. The exact results of Increase, Decrease, Arrange Buttons and Center in Form.
7. Where pasted controls are put, and what tab index they get.
8. Which controls are in front: later ones in the file, or earlier ones. CalcForms draws in file order.
9. When `ShapeCookie` goes up, and what Excel does with a `.frx` whose window rectangle is the client size.

Until answered, use section 7 and the format's defaults.

## 12. Quality and reporting

- Product code is Rust. JavaScript only where the browser needs it. MIT licence, and no new dependency with a stricter one.
- No faked results: no weakened test, no expected file rewritten to make a test pass. Something not supported is refused with a clear message.
- Text in the interface is short, plain English.
- Add your commands to the table in `AGENTS.md`, and keep the documents in step with the code.
- Decide small things yourself and write down why. Ask Govert only if a decision changes the goal, the scope or the promise about files.
- At the end of each step report: what a person can now do, the tests that show it, and what is still open. Say plainly what was not tried, such as Windows or Excel.

## Implementation notes

### 1. Lossless files (oxforms-lmrk.1)

The adapter now shares its reader, layouts and record writer with
calcforms-formfile. FormFile keeps the original storage, the site runs,
picture/font/class bytes, nested folders and trailing design data. A
record that cannot be reproduced prevents editing. Standalone ASCII uses
Windows-1252 on this installation. Pass project=true for CalcVBA UTF-8.
Excel keeps the component name separate from the export filename. See
[Excel observations](../../crates/calcforms-formfile/templates/README.md).

On Windows the roundtrip suite passed for seven workbook forms, eight
export pairs and two new Excel exports, both encodings, every shorter
length of Blank.frx and 10,000 deterministic bit flips. The three
adapter designer tests and workspace Clippy passed. The saved_controls
worksheet binding case returned VBA error 381. Its baseline comparison
and the full adapter run are tracked separately before closure.

The Chrome experiment passed all nine recorded steps. A separate build
of unmodified 6c3af8d on Windows reproduced the worksheet binding failure
in saved_controls and both binding failures in dna_calc_forms.

### 2. Commands and file CLI (oxforms-lmrk.2, in progress)

Run cargo run -p calcforms-designer-cli -- new Example.frm, then use
show, check or apply. The edits test covers all fourteen types, a move
confined to a label site, rollback on error, a MultiPage in a Frame and
the Ev form with nested option buttons, captions, color, tab order and
undo/redo. Excel 16.0 imported a new CLI-generated form. Its Frame
contained Yes and No option buttons with tab indices 0 and 1.
The full property matrix and project-folder verification remain open.

The full adapter suite on Windows completed with only the same three
failures found at 6c3af8d. The CalcVBA folder test now imports both Ev
with an added label and a new form. A simulated interrupted save retains
both backups. Concurrent edits to code survive, design conflicts stop saving.

### 3. Drawing (in progress)

The designer page and draw command use the same Studio, a fixed VBA image
built against MSForms and CalcFormsExtra. User code is data. The
[150% native preview](../evidence/W012_forms_designer/excel-checks/preview.png)
uses the desktop rasterizer. Full fixture pixel comparisons remain open.

### 4–8. Browser integration (in progress)

The [Chrome test](../../experiments/designer-host/check.cjs) extracts Ev
with Project::form_files and uses real mouse drags, keyboard undo and redo
and host messages. It checks the original bytes after undo and the saved
properties after redo, reloads the form and captures the result. Windows
Chrome and the [Excel import check](../evidence/W012_forms_designer/excel-checks/README.md)
passed. Linux execution and the remaining per-step checks are still open.
The test needs PLAYWRIGHT pointing to an installed module and CHROME
pointing to Chrome. Run pwsh -File tools/Test-Designer.ps1.

![Edited Ev](../evidence/W012_forms_designer/excel-checks/designer.png)

### Native window and shared VBA designer

The standalone open command now starts the desktop PAL. The two hosts
share the [VBA project](../../vba/designer/README.md), including selection,
layout commands, drag behavior, keyboard shortcuts, toolbox, menus,
property grid and tab order. The embedded host forwards events, supplies
browser services and presents the resulting scene. The original screenshot
above is historical. The current native rendering follows.

![Desktop editor](../evidence/W012_forms_designer/native.png)

The Windows CLI test draws a Frame and OptionButton with normalized mouse
input, renames and moves the child, opens the properties chooser, restores
the original pair byte for byte through keyboard undo and verifies the
record tree and saved properties after redo. A new CFB storage receives
a current timestamp. The save test also checks that undo following a
concurrent code edit cannot overwrite the edited VBA. The native window
opened on Ev with the same project. See the [guide](../FORMS_DESIGNER.md)
and [host interface](../specs/FORMS_DESIGNER_HOSTS.md).

### VBA dialogs and pictures

The designer created [FontDialog](../../vba/designer/FontDialog.frm) and
[TabOrderDialog](../../vba/designer/TabOrderDialog.frm) as exported forms.
The editor loads their control records and uses those bounds for mouse
input. The VBA handles the choices and applies the transaction. The
standalone grid test exercises all row types, keyboard navigation, folding
and 200 data rows in a different form, without loading the editor.

![Font dialog](../evidence/W012_forms_designer/font.png)
![Tab order](../evidence/W012_forms_designer/order.png)

The desktop and canvas PALs now decode bitmap pictures. Tests cover
replacing BMP, JPEG, GIF and ICO on a form and seven control kinds,
clearing them, preserving text, copying a Frame containing an Image
and converting PNG to an opaque bitmap. In Excel 16 a separate VBA
inspection of [the generated sample](../evidence/W012_forms_designer/pictures/Example.frm)
reported Image1 Picture 423 x 423 and CommandButton1 Picture 423 x 423.
Re-export kept both 822-byte bitmaps. The picture data came from the
test, and no code from the imported form ran.

![Native image and button](../evidence/W012_forms_designer/pictures/render.png)

The Windows input and save tests passed, as did the Windows Chrome
exercise after replacing the first browser implementation. Excel imported
the resulting Ev with 25 controls, Collect at tab 1, Send by post at tab
0 and Default, Cancel and Apply at Top 324. The standalone process opened
Ev, responded to the close request and exited successfully. Workspace
Clippy with warnings denied passed. See the [sample host](../../experiments/designer-host/README.md).

### Keyboard editing, performance and safe opening

The [embedded test](../../experiments/designer-host/embedded.cjs) uses the
sample host and the same VBA project as the native window. It edits Ev by
keyboard, including the form height, a Frame, two option buttons, colors,
tab order, the third button and the alignment of the three buttons. It
undoes and redoes all 21 edits. Excel 16 on Windows imported the resulting
pair with 25 controls. Collect had ForeColor 255 and TabIndex 1, Send by
post had TabIndex 0. Default, Cancel and Apply each had Top 312. Excel
exported it again. This checked the design without executing Ev's code.

![Keyboard edits in the embedded host](../evidence/W012_forms_designer/keyboard.png)

The [drag test](../../experiments/designer-host/benchmark.cjs) creates
200 labels on a 450 by 400 point form. Alt disables snap so every move
changes the outline. On Windows, Ryzen 7 4800H and Chrome 159.0.8154.113,
48 pointer moves took 1.8 ms median and 2.0 ms maximum. Four drops took
78.1 ms median and 80.6 ms maximum. Times cover input through canvas
drawing calls, excluding display refresh. This measurement is specific to
the embedded host and this test form. The desktop window has its own PAL.

The Windows tests cover the standalone event procedure, exact exported
line number, palette conversion and waiting for save before closing. The
[read-only test](../../experiments/designer-host/readonly.cjs) checks that
a malformed pair shows a reason, rejects a host edit and save, and retains
both original files. Double-click the Windows executable for a file picker.

Remaining verification includes Linux, screen reader behavior, a full
property-by-control checklist and pixel comparisons against every running
fixture at both scales. The [Excel checklist](../evidence/W012_forms_designer/excel-checks/README.md)
records interactions still to verify. The Windows adapter suite had the
same three failures as before W012, in saved_controls and dna_calc_forms
for RowSource and ControlSource.

The fixed-seed Ev test verifies 60 edits with the runtime reader and
checks byte-identical undo. A separate test checks that changes elsewhere
leave a non-MSForms site and its object bytes intact. The native live
preview of the Excel Samples export after editing two controls matched
the saved and reopened preview pixel for pixel at 100% and 150%.
