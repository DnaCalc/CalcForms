const {chromium}=require(process.env.PLAYWRIGHT||'playwright');
const cp=require('node:child_process'),fs=require('node:fs'),readline=require('node:readline'),path=require('node:path'),assert=require('node:assert/strict');
const root=path.resolve(__dirname,'../..');
process.chdir(root);
const exe=path.resolve('target/debug/calcforms-designer'+(process.platform==='win32'?'.exe':''));
const dir=fs.mkdtempSync(path.resolve('target/ev-'));
const file=path.join(dir,'Ev.frm'),blob=path.join(dir,'Ev.frx');
cp.execFileSync('target/debug/examples/export_ev'+(process.platform==='win32'?'.exe':''),[dir]);
const original=[fs.readFileSync(file),fs.readFileSync(blob)];
const child=cp.spawn(exe,['serve',file,'--host','--utf8'],{windowsHide:true});
child.stderr.pipe(process.stderr);
let browser;
const rl=readline.createInterface({input:child.stdout});
const messages=[],waiters=[],faults=[];
rl.on('line',l=>{const m=JSON.parse(l); messages.push(m); if(m.type==='error')faults.push(m.error); for(const wake of [...waiters])wake()});
function wait(type,start=0){
 return new Promise((resolve,reject)=>{
  const timeout=setTimeout(()=>reject(Error('Expected '+type+' after '+start+': '+JSON.stringify(messages.slice(-3)))),18000);
  function wake(){const m=messages.slice(start).find(m=>m.type===type||m.type==='error');if(!m)return;
   clearTimeout(timeout);waiters.splice(waiters.indexOf(wake),1);
   if(m.type==='error')reject(Error(m.error));else resolve(m)
  }
  waiters.push(wake);wake()
 })
}
const host=m=>child.stdin.write(JSON.stringify({version:1,...m})+'\n');
(async()=>{
 const url=(await wait('serving')).address;
 assert.equal(messages[0].type,'serving');
 assert.equal((await fetch(url.replace(/\/[^/]+\/$/,'/bad/'))).status,403);
 assert.equal((await fetch(url,{headers:{Origin:'https://untrusted.invalid'}})).status,403);
 browser=await chromium.launch({executablePath:process.env.CHROME});
 const p=await browser.newPage({viewport:{width:1300,height:850}});
 p.on('pageerror',e=>faults.push(e.message));
 await p.goto(url);assert.equal((await wait('ready')).name,'Ev');
 assert.deepEqual(await p.evaluate(()=>[...document.body.children].filter(el=>el.getBoundingClientRect().width>1).map(el=>el.tagName)),['CANVAS']);
 const mouse=p.mouse,keys=p.keyboard;
 async function change(f){const start=messages.length;await f();const m=await wait('changed',start);return m.changed}
 const command=cmd=>change(()=>host({type:'command',command:cmd}));
 const save=async()=>{const start=messages.length;host({type:'save'});await wait('saved',start)};
 const move=(x,y,u,v)=>change(async()=>{await mouse.move(x,y);await mouse.down();await mouse.move(u,v,{steps:6});await mouse.up()});
 let steps=0;
 const draw=async(y,x1,y1,x2,y2)=>{await mouse.click(60,y);await move(x1,y1,x2,y2);steps++};
 await move(440,519,440,615);steps++; await draw(389,442,415,650,511);
 await draw(320,455,435,600,457);
 await draw(320,455,465,600,487);
 await draw(422,466,545,560,577);
 const op=async cmd=>{await command(cmd);steps++};
 await op({op:'set',name:'Frame2',property:'Caption',value:'Delivery'});
 await op({op:'set',name:'OptionButton3',property:'Caption',value:'Collect'});
 await op({op:'set',name:'OptionButton4',property:'Caption',value:'Send by post'});
 await op({op:'set',name:'OptionButton3',property:'ForeColor',value:8388608});
 await op({op:'tab_order',parent:'Frame2',names:['OptionButton4','OptionButton3']});
 await op({op:'move',name:'CommandButton3',left:276,top:324});await op({op:'move',name:'CommandButton1',left:96,top:324});await op({op:'move',name:'CommandButton2',left:186,top:324});
 await op({op:'format',names:['CommandButton3','CommandButton2','CommandButton1'],action:'tops'});
 await op({op:'set',name:'CommandButton3',property:'Caption',value:'Apply'});
 let dirty=true;
 for(let i=0;i<steps;i++)dirty=await change(()=>keys.press('Control+z'));
 assert.equal(dirty,false);
 await save();
 assert.deepEqual(fs.readFileSync(file),original[0]);assert.deepEqual(fs.readFileSync(blob),original[1]);
 for(let i=0;i<steps;i++)await change(()=>keys.press('Control+y'));
 await save();
 const result=JSON.parse(cp.execFileSync(exe,['show',file,'--utf8']));
 const c=Object.fromEntries(result.controls.map(c=>[c.Name,c]));
 assert.equal(c.OptionButton3.parent,'Frame2');assert.equal(c.OptionButton4.parent,'Frame2');
 assert.equal(c.OptionButton3.Caption,'Collect');assert.equal(c.OptionButton3.ForeColor,8388608);
 assert.equal(c.OptionButton4.TabIndex,0);assert.equal(c.OptionButton3.TabIndex,1);
 assert.equal(c.CommandButton3.Caption,'Apply');
 assert.equal(c.CommandButton3.Top,c.CommandButton1.Top);
 assert.equal(c.CommandButton2.Top,c.CommandButton1.Top);
 assert.equal(c.Frame2.Caption,'Delivery');
 assert.equal(fs.readFileSync(file,'utf8').split('Attribute VB_Name')[1],original[0].toString().split('Attribute VB_Name')[1]);
 const ready=messages.length;await p.reload();await wait('ready',ready);
 host({type:'select',names:['OptionButton3']});await wait('selection',ready);
 await p.screenshot({path:path.join(dir,'designer.png')});
 assert.deepEqual(faults,[]);
 console.log('Ev passed',dir);
})().catch(e=>{console.error(e,faults);process.exitCode=1}).finally(async()=>{await browser?.close();child.kill()});
