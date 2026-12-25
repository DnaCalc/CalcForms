// Exercise the sample postMessage host and do the editing with the keyboard.
const {chromium} = require(process.env.PLAYWRIGHT || 'playwright');
const cp=require('node:child_process'),fs=require('node:fs'),path=require('node:path');
const http=require('node:http'),assert=require('node:assert/strict');
process.chdir(path.resolve(__dirname,'../..'));
const exe=path.resolve('target/debug/calcforms-designer'+(process.platform==='win32'?'.exe':''));
const dir=fs.mkdtempSync(path.resolve('target/embedded-'));
const file=path.join(dir,'Ev.frm');
cp.execFileSync('target/debug/examples/export_ev'+(process.platform==='win32'?'.exe':''),[dir]);
const child=cp.spawn(exe,['serve',file,'--host','--utf8'],{windowsHide:true});
child.stderr.pipe(process.stderr);
const rl=require('node:readline').createInterface({input:child.stdout});
let browser;
async function main(){
 const serving=await new Promise(resolve=>rl.once('line',line=>resolve(JSON.parse(line))));
 assert.equal(serving.type,'serving');
 const url=serving.address;
 const badHost=await new Promise((resolve,reject)=>{
  http.get(url,{headers:{Host:'invalid.localhost'}},r=>{r.resume();resolve(r.statusCode)}).on('error',reject)
 });
 assert.equal(badHost,403);
 assert.equal((await fetch(new URL('session',url))).status,403);
 browser=await chromium.launch({executablePath:process.env.CHROME});
 const p=await browser.newPage({viewport:{width:1300,height:850}});
 const faults=[];
 p.on('pageerror',err=>faults.push(String(err)));
 await p.goto(url+'host.html');
 await p.waitForFunction(()=>window.exampleHost?.state.ready);
 const host=async(name,...args)=>p.evaluate(([n,a])=>window.exampleHost[n](...a),[name,args]);
 await host('select',['CommandButton1']);
 await p.waitForFunction(()=>exampleHost.state.selection[0]==='CommandButton1');
 const frame=p.frames().find(f=>f.url()===url);
 await frame.locator('#input').focus();
 const key=k=>p.keyboard.press(k);
 await key('Enter');
 await p.waitForFunction(()=>exampleHost.state.location?.declaration==='Private Sub CommandButton1_Click()');
 await host('procedures',['CommandButton1_Click']);
 await host('command',{op:'rename',name:'CommandButton1',new:'TryName'});
 await p.waitForFunction(()=>exampleHost.state.messages.some(m=>m.type==='renamed'));
 await host('undo');
 await p.waitForFunction(()=>!exampleHost.state.changed);
 await host('redo');
 await p.waitForFunction(()=>exampleHost.state.changed);
 await host('undo');
 await p.waitForFunction(()=>!exampleHost.state.changed);
 await host('theme','dark');await host('theme','light');
 async function choose(shortcut,name,add=false){
  await key(shortcut);
  const items=await frame.locator('#accessible button').allTextContents();
  const index=items.indexOf(name);
  assert.ok(index>=0,'expected '+name+' in '+items.join(', '));
  await key('Home');
  for(let i=0;i<index;i++)await key('ArrowDown');
  await key(add?'Control+Enter':'Enter');
 }
 async function field(k,v){await choose('F4',k);await p.keyboard.insertText(v);await key('Enter')}
 const object=(name,add)=>choose('Alt+b',name,add);
 const tool=name=>choose('Alt+t',name);
 await object('Ev');
 await field('Height','390');
 await tool('Frame');
 await field('Caption','Delivery');
 await field('Left','210');await field('Top','230');await field('Width','140');await field('Height','65');
 await tool('OptionButton');
 await field('Caption','Collect');
 await choose('F4','ForeColor');
 await key('ArrowRight');await key('ArrowRight');await key('Enter');
 await tool('OptionButton');
 await field('Caption','Send by post');await field('Top','38');
 await choose('Alt+v','Tab order');
 await key('Shift+ArrowDown');await key('Enter');
 await object('Ev');
 await tool('CommandButton');
 await field('Caption','Apply');await field('Top','312');await field('Left','186');
 await object('CommandButton1');await field('Left','6');
 await object('CommandButton2');await field('Left','96');
 await object('CommandButton1',true);await object('CommandButton3',true);
 await choose('Alt+o','Tops');
 await host('close');
 await p.waitForFunction(()=>exampleHost.state.canClose===false);
 let n=0;
 while(await p.evaluate(()=>exampleHost.state.changed)){
  if(++n>36)throw Error('undo did not reach the original pair');
  await key('Control+z');
 }
 for(let i=0;i<n;i++)await key('Control+y');
 await key('Control+s');
 await p.waitForFunction(()=>exampleHost.state.files && !exampleHost.state.changed);
 await host('close');await p.waitForFunction(()=>exampleHost.state.canClose);
 const state=await p.evaluate(()=>exampleHost.state);
 assert.equal(state.error,undefined);
 assert.deepEqual(faults,[]);
 const model=JSON.parse(cp.execFileSync(exe,['show',file,'--utf8']));
 const c=Object.fromEntries(model.controls.map(v=>[v.Name,v]));
 assert.ok(c.Frame2.Top > 225 && c.CommandButton3.Top > 305);
 assert.equal(c.Frame2.Caption,'Delivery');
 assert.equal(c.OptionButton3.Caption,'Collect');
 assert.equal(c.OptionButton3.ForeColor,255);
 assert.equal(c.OptionButton3.parent,'Frame2');
 assert.equal(c.OptionButton4.parent,'Frame2');
 assert.equal(c.OptionButton4.Caption,'Send by post');
 assert.equal(c.OptionButton4.TabIndex,0);assert.equal(c.OptionButton3.TabIndex,1);
 assert.equal(c.CommandButton3.Caption,'Apply');
 assert.equal(c.CommandButton1.Top,c.CommandButton3.Top);
 assert.equal(c.CommandButton2.Top,c.CommandButton3.Top);
 await p.screenshot({path:path.join(dir,'keyboard.png')});
 console.log('PostMessage and keyboard passed',n,'transactions',dir);
}
main().catch(err=>{console.error(err,dir);process.exitCode=1}).finally(async()=>{await browser?.close();child.kill()});
