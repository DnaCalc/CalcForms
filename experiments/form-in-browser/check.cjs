// Plays Excel's recorded input to the order entry form in Chrome and compares every answer.
// node check.cjs [picture folder]. CHROME and PLAYWRIGHT name the browser and the module.
const { chromium } = require(process.env.PLAYWRIGHT || 'playwright');
const assert = require('assert'), fs = require('fs'), http = require('http'), path = require('path');
const evidence = '../../docs/evidence/W010_complete_msforms_object_model_parity/beads/oxforms-jbjp.105.1/run9-validation-key-native/observations.json';
const native = JSON.parse(fs.readFileSync(path.join(__dirname, evidence))).cases[0].observations;
// In CSS pixels of the canvas.
const SAVE = { x: 360, y: 447 };
const pictures = process.argv[2];
const types = { '.html': 'text/html', '.js': 'text/javascript', '.wasm': 'application/wasm' };
const server = http.createServer((request, reply) => {
  const name = request.url === '/' ? '/index.html' : request.url;
  const file = path.join(__dirname, 'web', path.normalize(name));
  if (!fs.existsSync(file)) return reply.writeHead(404).end();
  reply.writeHead(200, { 'content-type': types[path.extname(file)] || 'application/octet-stream' });
  reply.end(fs.readFileSync(file));
});
(async () => {
  await new Promise((ready) => server.listen(0, ready));
  const browser = await chromium.launch({ executablePath: process.env.CHROME || '/usr/bin/google-chrome', args: ['--no-sandbox'] });
  const page = await browser.newPage({ viewport: { width: 720, height: 760 }, deviceScaleFactor: 2 });
  const faults = [];
  page.on('pageerror', (error) => faults.push(error.message));
  await page.goto(`http://localhost:${server.address().port}/`);
  await page.waitForFunction(() => window.ready);
  await page.click('#run');
  const step = () => page.evaluate(() => window.step);
  let at = 0;
  const same = async (name) => {
    const row = await page.evaluate(() => ({ state: workbook.call('State'), trace: workbook.call('Trace'), focus: workbook.focus() }));
    assert.deepEqual({ step: name, ...row }, native[at++]);
  };
  assert.equal((await step())?.form, 'OrderEntryForm', await page.textContent('#said'));
  await same('initial');
  if (pictures) await page.screenshot({ path: `${pictures}/form.png` });
  const press = page.keyboard;
  await press.press('x'); await same('type-x');
  await press.press('Backspace'); await same('erase');
  await press.press('Tab'); await same('tab-veto');
  await press.press('A'); await same('type-A');
  await press.press('d'); await same('type-d');
  await press.press('a'); await same('type-a');
  await press.press('Tab'); await same('tab-accept');
  // Escape clicks Cancel, whose handler hides the form. The macro goes on after Show.
  await press.press('Escape');
  assert.equal((await step()).message, 'Keep this order?');
  if (pictures) await page.screenshot({ path: `${pictures}/message.png` });
  await page.click('dialog button:text("Yes")');
  assert.equal((await step()).returned, native[at].state);
  // Again from the start, closed with the window's own button.
  await page.click('#run');
  assert.ok((await step()).form);
  await page.click('figcaption button');
  await page.click('dialog button:text("No")');
  assert.equal((await step()).returned, 'Dropped');
  // The mouse on Save, which is where Tab left the focus above.
  await page.click('#run');
  const rows = await page.evaluate(() => workbook.accessibility());
  assert.match(rows, /role=button;name=SaveButton/);
  const canvas = await page.locator('canvas').boundingBox();
  await page.mouse.click(canvas.x + SAVE.x, canvas.y + SAVE.y);
  assert.match(await page.evaluate(() => workbook.call('State')), /status=Name is required/);
  assert.deepEqual(faults, []);
  const median = (list) => list.slice().sort((a, b) => a - b)[list.length >> 1].toFixed(1);
  const times = await page.evaluate(() => window.times);
  console.log(`Excel's ${native.length - 2} steps and the macro's answers agree.`);
  console.log(Object.entries(times).map(([name, list]) => `${name} ${median(list)} ms (${list.length})`).join(', '));
  await browser.close();
  server.close();
})().catch((error) => { console.error(error); process.exit(1); });
