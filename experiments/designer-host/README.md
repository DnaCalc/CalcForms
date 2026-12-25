# Sample embedding host

Run calcforms-designer serve Ev.frm --host on a disposable copy of the Ev
pair. Append host.html to the printed address to open the example. The
iframe fills the page. Only the host keeps the example code buffer in
memory. In the parent console, try the following.

```js
exampleHost.select(['CommandButton1'])
exampleHost.command({op:'set',name:'CommandButton1',property:'Caption',value:'Print'})
exampleHost.undo()
exampleHost.redo()
exampleHost.theme('dark')
exampleHost.close()
exampleHost.state
```

Double-click a button and inspect exampleHost.state.location. Save
explicitly with exampleHost.save(). The address grants access to this one
file pair. Do not publish it. The sample runs only with --host.

The automated check.cjs uses the standard input and output transport on
the same server. The embedded.cjs test loads the iframe, exercises
postMessage and performs the edits with the keyboard. The readonly.cjs test checks an unreadable pair. The benchmark.cjs
script measures four drags on a form with 200 labels. It times browser
event dispatch through the canvas calls, excluding display refresh. See [the guide](../../docs/FORMS_DESIGNER.md).
