// A malformed export must open as an explanation and must never be saved.
const { chromium } = require(process.env.PLAYWRIGHT || 'playwright');
const cp = require('node:child_process'), fs = require('node:fs'), path = require('node:path');
const assert = require('node:assert/strict');
process.chdir(path.resolve(__dirname, '../..'));
const exe = path.resolve('target/debug/calcforms-designer' + (process.platform === 'win32' ? '.exe' : ''));
const dir = fs.mkdtempSync(path.resolve('target/readonly-'));
const file = path.join(dir, 'Broken.frm'), blob = path.join(dir, 'Broken.frx');
fs.writeFileSync(file, 'wrong version\r\nBegin Form\r\nEnd\r\n');
fs.writeFileSync(blob, Buffer.from([1, 2, 3]));
const original = [fs.readFileSync(file), fs.readFileSync(blob)];
const server = cp.spawn(exe, ['serve', file, '--host'], {windowsHide:true});
server.stderr.pipe(process.stderr);
const lines = require('node:readline').createInterface({input:server.stdout});
let browser;
async function run() {
  const url = await new Promise(resolve => lines.once('line', l => resolve(JSON.parse(l).address)));
  browser = await chromium.launch({executablePath:process.env.CHROME});
  const p = await browser.newPage();
  await p.goto(url + 'host.html');
  await p.waitForFunction(() => window.exampleHost?.state.ready);
  assert.equal(await p.evaluate(() => exampleHost.state.readOnly), true);
  const frame = p.frames().find(f => f.url() === url);
  const reason = await frame.locator('#accessible button').first().textContent();
  assert.match(reason, /VERSION/);
  await p.evaluate(() => exampleHost.command({op:'add',kind:'Label'}));
  await p.waitForFunction(() => exampleHost.state.error);
  assert.equal(await p.evaluate(() => exampleHost.state.error), reason);
  await p.evaluate(() => exampleHost.save());
  await p.waitForFunction(() => exampleHost.state.messages.filter(m => m.type === 'error').length >= 2);
  assert.equal(await p.evaluate(() => exampleHost.state.changed), false);
  assert.deepEqual([fs.readFileSync(file), fs.readFileSync(blob)],original);
  await p.screenshot({path:path.join(dir,'diagnostic.png')});
  console.log('Read-only diagnostic passed',dir);
}
run().catch(e=>{console.error(e,dir);process.exitCode=1}).finally(async()=>{await browser?.close();server.kill()});
