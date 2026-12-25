// A sample embedding application. It owns the code buffer and decides when
// to save, close or navigate. The editor itself runs inside the child frame.
const frame = document.querySelector('iframe');
const state = { ready:false, changed:false, selection:[], procedures:[], messages:[] };
function send(type, data={}) {
    frame.contentWindow.postMessage({version:1, type, ...data}, location.origin);
}
window.addEventListener('message', event => {
    if (event.origin !== location.origin || event.source !== frame.contentWindow) return;
    const m = event.data;
    if (m?.version !== 1) return;
    state.messages.push(m);
    switch(m.type) {
        case 'ready':
            state.ready = true;
            state.name = m.name;
            state.readOnly = m.read_only;
            send('procedures', {names:state.procedures});
            send('theme',{theme:'system'});
            break;
        case 'changed': state.changed = m.changed; break;
        case 'selection': state.selection = m.names; break;
        case 'saved': state.files = m.files; break;
        case 'renamed':
            if (m.old === state.name) state.name = m.new;
            break;
        case 'open_code':
            state.location = m;
            if (m.event) {
                const name = m.control + '_' + m.event;
                if (!state.procedures.includes(name)) state.procedures.push(name);
                send('procedures', {names:state.procedures});
            }
            break;
        case 'close': state.canClose = !m.changed; break;
        case 'error': state.error = m.error; break;
    }
    document.title = (state.changed ? '* ' : '') + (state.name || 'Loading') + ' · Example editor host';
});
window.exampleHost = {
    state,
    save:()=>send('save'), close:()=>send('close'),
    undo:()=>send('undo'), redo:()=>send('redo'),
    command:command=>send('command',{command}),
    select:names=>send('select',{names}),
    theme:theme=>send('theme',{theme}),
    procedures:names=>send('procedures',{names})
};
