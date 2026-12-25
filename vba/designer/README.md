# FormsDesigner VBA project

Both the desktop program and the embedded canvas load the same compiled
image. The project references MSForms and CalcFormsExtra. It has no
references to a project being edited.

* Designer.bas owns the editor state. InputEvent accepts mouse and keyboard
  events in points. DrawEditor and DrawPopup build UserForms. Layers describes
  the form position, clipping, grid and selection outlines. FormatSelection
  calculates an entire group of moves in the selected container.
* PropertyGrid.cls implements IOxControl in this project. It gives the grid
  its own keyboard and pointer entry points, headings, draft text and visible
  text runs. Owners choose what to offer when it requests a list or a dialog.
* Host.bas owns the UserForms in the session. The editor, popup and design
  surface have separate lifetimes. No procedure from an opened file is bound.

The build in crates/calcforms-designer-page/build.rs compiles these sources.
The Rust binding in src/editor.rs supplies records, submits transactions to
the lossless file implementation, stores undo snapshots, forwards clipboard
and save requests and composes the PAL scenes. A transaction that fails
validation leaves the live document unchanged. The editor restores its
selection when moving through the snapshot history.

Run cargo test -p calcforms-designer-cli to exercise the VBA project
through its input entry point. The CLI snapshot command renders both the
form and the editor to a PNG using the native renderer.
