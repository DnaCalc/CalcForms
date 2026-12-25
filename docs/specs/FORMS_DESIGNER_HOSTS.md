# Forms Designer host protocol version 1

Run `calcforms-designer serve Form1.frm --host`. Read and write UTF-8
JSON objects, one per line. All objects include a numeric version of 1
and a type. The first output is serving with an address. Treat the entire
URL as private to this editing session. Load that URL as the web view's
top-level page. The page connects to session under the same random path
using a WebSocket. The server binds an ephemeral IPv4 loopback port and
checks the host and origin. A same-origin parent may also use postMessage.
Wait for ready before sending commands.

| Direction | Type | Fields |
|---|---|---|
| Out | serving | address |
| Out | ready | name, read_only, reason (diagnostic if read-only) |
| Out | changed | changed (boolean) |
| Out | saved | files (paths to the pair), revision |
| Out | renamed | old, new |
| Out | selection | names, with the reference last |
| Out | open_code | control, event, declaration |
| Out | error | error (plain text) |
| In | save, undo, redo | none |
| Both | close | reply has changed. The host owns closing the view |
| In | command | command (one edit or an array) |
| In | select | names |
| In | procedures | names of procedures in the editor |
| In | theme | theme (light, dark or system) |

```json
{"version":1,"type":"select","names":["CommandButton1"]}
{"version":1,"type":"command","command":{"op":"move","name":"CommandButton1","left":18,"top":36}}
{"version":1,"type":"save"}
```

Edits include add (kind, optional name and parent, left, top, width, height),
move, resize, set (property and value), rename (new), delete, reparent
(parent), order (direction), tab_order (parent and names), format (names
and action), add_page, delete_page, rename_page and move_page (zero-based
index, caption or to). Empty parent means the root. Unknown fields are
ignored. An unrecognized message returns error.

The open_code declaration is an editor request. Insert only a missing
procedure, using the live editor buffer. The designer does not rewrite
existing procedures on rename. Handle project metadata in the host.

For an in-process host, create a Studio with a text shaper. Pass that
and a Designer loaded from FormFile::open to editor::Editor::new with
hosted set to true. Send viewport dimensions and pointer coordinates in
points. Supply normalized events to input and v1 JSON objects to host.
Use scene to obtain the PAL Scene, then drain events. A write request
asks the owner to persist document.file.encode(). Call saved after
success and error after failure. No HTTP server is involved.

The WebAssembly Page wrapper takes a canvas context, frm and frx byte
arrays, the UTF-8 flag and a hosted flag. Use viewport, input, message,
paint and events. The save_bytes method returns JSON byte arrays frm and
frx. Return a version 1 saved or error message when the write finishes.
The standalone open command runs the same VBA project on the desktop PAL.
