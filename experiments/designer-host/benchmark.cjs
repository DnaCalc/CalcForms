// Measure input through the end of the synchronous canvas paint, without DevTools round trips.
const { chromium } = require(process.env.PLAYWRIGHT || 'playwright');
const cp = require('node:child_process'), fs = require('node:fs'), os = require('node:os');
const path = require('node:path'), assert = require('node:assert/strict');
process.chdir(path.resolve(__dirname, '../..'));
const exe = path.resolve('target/debug/calcforms-designer' + (process.platform === 'win32' ? '.exe' : ''));
const dir = fs.mkdtempSync(path.resolve('target/many-'));
const file = path.join(dir, 'Many.frm'), commands = path.join(dir, 'commands.json');
const controls = Array.from({length: 200}, (_, i) => ({
  op:'add', kind:'Label', left:6 + i % 10 * 42, top:6 + Math.floor(i / 10) * 18, width:36, height:14
}));
fs.writeFileSync(commands, JSON.stringify([controls]));
cp.execFileSync(exe, ['new', file, '--size', '450x400']);
cp.execFileSync(exe, ['apply', file, commands]);
const server = cp.spawn(exe, ['serve', file, '--host'], {windowsHide:true});
server.stderr.pipe(process.stderr);
const lines = require('node:readline').createInterface({input:server.stdout});
let browser;
async function run() {
  const url = await new Promise(resolve => lines.once('line', l => resolve(JSON.parse(l).address)));
  browser = await chromium.launch({executablePath:process.env.CHROME});
  const p = await browser.newPage({viewport:{width:1300,height:850}});
  const messages = [];
  lines.on('line', l => messages.push(JSON.parse(l)));
  await p.goto(url);
  await p.waitForFunction(() => document.title.startsWith('Many '), null, {timeout:90000});
  await p.evaluate(() => {
    window.timings = { pointermove:[], pointerup:[] };
    for (const event of Object.keys(timings)) {
      let start;
      window.addEventListener(event, () => { start = performance.now() }, true);
      window.addEventListener(event, e => {
        if (e.buttons || event === 'pointerup') timings[event].push(performance.now() - start);
      });
    }
  });
  const mouse = p.mouse;
  await p.keyboard.down('Alt');
  for (let i=0; i<4; ++i) {
    const dx = i % 2 ? 16 : 0;
    await mouse.move(220+dx,135);
    await mouse.down();
    await mouse.move(236-dx,135,{steps:12});
    await mouse.up();
  }
  await p.keyboard.up('Alt');
  const times = await p.evaluate(() => window.timings);
  assert.equal(times.pointerup.length,4);
  assert.ok(messages.some(m=>m.type==='changed' && m.changed), JSON.stringify(messages.slice(-2)));
  console.log(os.cpus()[0].model, os.platform(), browser.version(), dir);
  for (const [type,samples] of Object.entries(times)) {
    samples.sort((a,b)=>a-b);
    console.log(type,'n',samples.length,'median',samples[Math.floor(samples.length/2)].toFixed(1),
      'ms p95',samples[Math.ceil(samples.length*.95)-1].toFixed(1),'ms max', samples.at(-1).toFixed(1),'ms');
  }
}
run().catch(e=>{console.error(e,dir);process.exitCode=1}).finally(async()=>{await browser?.close();server.kill()});
