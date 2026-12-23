import init, { Page } from './pkg/dialog_in_browser.js';

const canvas = document.querySelector('canvas');
const said = document.querySelector('#said');
const times = (window.times = {});
const timed = (name, work) => {
  const start = performance.now();
  const result = work();
  (times[name] ??= []).push(performance.now() - start);
  return result;
};

const loading = performance.now();
await init();
times.load = [performance.now() - loading];
const page = timed('compile', () => new Page(canvas.getContext('2d')));
// 96 CSS pixels are 72 points.
const zoom = 96 / 72;
const scale = zoom * devicePixelRatio;

const paint = () => timed('paint', () => page.paint(scale));
const open = () => {
  const [width, height] = timed('open', () => page.open());
  canvas.width = Math.round(width * scale);
  canvas.height = Math.round(height * scale);
  canvas.style.width = `${width * zoom}px`;
  canvas.style.height = `${height * zoom}px`;
  paint();
  canvas.focus();
};
const after = (closed) => {
  paint();
  if (closed) {
    said.textContent = `${closed}\n${page.values()}`;
    open();
  }
};

canvas.addEventListener('keydown', (event) => {
  if (event.ctrlKey && event.key === 'v') return;
  event.preventDefault();
  after(timed('key', () => page.key(event.key, event.keyCode, event.ctrlKey, event.altKey, event.shiftKey, event.metaKey,
    event.getModifierState('AltGraph'), event.isComposing)));
});
canvas.addEventListener('paste', (event) => after(page.paste(event.clipboardData.getData('text'))));
const mouse = (kind) => (event) => {
  if (event.button !== 0) return;
  after(timed('mouse', () => page.mouse(kind, event.offsetX / zoom, event.offsetY / zoom, 0)));
};
canvas.addEventListener('pointerdown', mouse('mousedown'));
canvas.addEventListener('pointerup', mouse('mouseup'));

open();
window.trial = { page, open, times };
