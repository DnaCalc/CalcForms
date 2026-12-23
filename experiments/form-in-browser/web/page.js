import init, { Workbook } from './pkg/form_in_browser.js';

const get = (selector) => document.querySelector(selector);
const [figure, canvas, dialog, said] = ['figure', 'canvas', 'dialog', '#said'].map(get);
const times = (window.times = {});
const timed = (name, work) => {
  const start = performance.now();
  const result = work();
  (times[name] ??= []).push(performance.now() - start);
  return result;
};
// 96 CSS pixels are 72 points.
const zoom = 96 / 72;
const scale = zoom * devicePixelRatio;
// The buttons of MsgBox by the low bits of its Buttons argument, with the number each one gives.
const buttons = [
  [['OK', 1]],
  [['OK', 1], ['Cancel', 2]],
  [['Abort', 3], ['Retry', 4], ['Ignore', 5]],
  [['Yes', 6], ['No', 7], ['Cancel', 2]],
  [['Yes', 6], ['No', 7]],
  [['Retry', 4], ['Cancel', 2]],
];
let workbook;

const show = (step) => {
  window.step = step = JSON.parse(step);
  if ('form' in step) {
    figure.hidden = false;
    if (canvas.width !== Math.round(step.width * scale) || canvas.height !== Math.round(step.height * scale)) {
      canvas.width = Math.round(step.width * scale);
      canvas.height = Math.round(step.height * scale);
      canvas.style.width = `${step.width * zoom}px`;
      canvas.style.height = `${step.height * zoom}px`;
    }
    get('figcaption span').textContent = step.caption;
    canvas.setAttribute('aria-label', step.caption);
    timed('paint', () => workbook.paint(scale));
    canvas.focus();
  } else if ('returned' in step) {
    figure.hidden = true;
    said.textContent = `The macro returned: ${step.returned}`;
  } else {
    ask(step);
  }
};
// VBA's own MsgBox and InputBox.
const ask = (step) => {
  get('dialog h4').textContent = step.title || 'DNA Calc';
  get('dialog p').textContent = step.message ?? step.ask;
  const form = get('dialog form');
  form.replaceChildren();
  let entry;
  if ('ask' in step) {
    entry = Object.assign(document.createElement('input'), { value: step.default });
    form.append(entry);
  }
  const answer = (value) => {
    dialog.close();
    show(entry ? workbook.answer_text(value ? entry.value : '') : workbook.answer_button(value));
  };
  for (const [label, value] of entry ? [['OK', 1], ['Cancel', 0]] : buttons[step.buttons & 7]) {
    const button = Object.assign(document.createElement('button'), { textContent: label });
    button.onclick = (event) => { event.preventDefault(); answer(value); };
    form.append(button);
  }
  dialog.showModal();
};
dialog.addEventListener('cancel', (event) => event.preventDefault());

const shift = (event) => (event.shiftKey ? 1 : 0) + (event.ctrlKey ? 2 : 0) + (event.altKey ? 4 : 0);
canvas.addEventListener('keydown', (event) => {
  event.preventDefault();
  const step = timed('key', () => workbook.key('keydown', event.keyCode, shift(event)));
  const typed = event.key.length === 1 && !event.ctrlKey && !event.altKey;
  show(typed && 'form' in JSON.parse(step) ? timed('text', () => workbook.text(event.key)) : step);
});
canvas.addEventListener('keyup', (event) => {
  // The key that closed the form comes up when no form is open.
  if (window.step.form) show(workbook.key('keyup', event.keyCode, shift(event)));
});
for (const kind of ['mousedown', 'mouseup']) {
  canvas.addEventListener(kind, (event) => {
    if (event.button !== 0) return;
    // As in Windows, the second press of a double click comes in place of a mousedown.
    const sent = kind === 'mousedown' && event.detail === 2 ? 'dblclick' : kind;
    show(timed(sent, () => workbook.mouse(sent, event.offsetX / zoom, event.offsetY / zoom, 1, shift(event))));
  });
}
get('figcaption button').onclick = () => show(workbook.close());

await init();
// ?file=all-controls.xlsm&form=Ev shows another form, without the workbook's macros.
const query = new URLSearchParams(location.search);
const name = query.get('file') ?? 'order-entry.xlsm';
const form = query.get('form') ?? 'OrderEntryForm';
if (query.has('form')) get('#code').value = `Public Sub TakeOrder()\n    ${form}.Show\nEnd Sub\n`;
const file = new Uint8Array(await (await fetch(`./pkg/${name}`)).arrayBuffer());
get('#run').onclick = () => {
  said.textContent = '';
  figure.hidden = true;
  try {
    workbook = timed('load', () => new Workbook(canvas.getContext('2d'), file, form, !query.has('form'), get('#code').value));
    window.workbook = workbook;
    show(timed('open', () => workbook.run('TakeOrder')));
  } catch (error) {
    said.textContent = `Error: ${error}`;
  }
};
window.ready = true;
