import init, { Page } from './calcforms_designer_page.js';
const desktop=document.querySelector('#desktop'),ctx=desktop.getContext('2d');
const input=document.querySelector('#input'), live=document.querySelector('#announce'),a11y=document.querySelector('#accessible');
const canvas=()=>document.createElement('canvas'), board=canvas(), chrome=canvas(),popup=canvas();
const tools=['Pointer','Label','TextBox','ComboBox','ListBox','CheckBox','OptionButton','ToggleButton','Frame','CommandButton','TabStrip','MultiPage','ScrollBar','SpinButton','Image'];
const format=['Lefts','Centers','Rights','Tops','Middles','Bottoms','Align grid','Width','Height','Both','Fit','Size grid','Horizontal equal','Horizontal increase','Horizontal decrease','Horizontal remove','Vertical equal','Vertical increase','Vertical decrease','Vertical remove','Center X','Center Y','Arrange bottom','Arrange right'];
const menus={Edit:['Undo','Redo','Cut','Copy','Paste','Delete','Select all'],Format:[...format,'Group','Ungroup','Front','Back','Forward','Backward'],View:['Code','Tab order','Grid','Grid spacing','Zoom in','Zoom out','100%'],Page:['New','Delete page','Rename page','Move left','Move right']};
const handles=[[0,0],[.5,0],[1,0],[1,.5],[1,1],[.5,1],[0,1],[0,.5]];
const saved=JSON.parse(localStorage.getItem('settings')||'{}');
let grid=saved.grid||[6,6],showGrid=saved.showGrid??true,zoom=1,theme='system',scale=1;
let page,model,places=[],revision=0,host=false,history=[],selected=[],tool=0,sticky=false,drag=null,menu=null,editing=null,focusRow=0;
let status='Ready',scroll=0,category=false,pan=[0,0],rows=[],hits=[],props=[],sending=false,groups=[],active={},procedures=[],objectList=false;
let W,H,L,R,X,Y,unit,device;
const sys=matchMedia('(prefers-color-scheme: dark)');
const $=name=>model.controls.find(c=>c.Name===name)||model;
const targets=()=>selected.length?selected.map($):[model];
const ref=()=>targets().at(-1);
const pt=v=>Math.round(v*100)/100;
const label=v=>typeof v==='number'?String(pt(v)):String(v??'');
const inside=(p,r)=>p[0]>=r[0]&&p[1]>=r[1]&&p[0]<=r[0]+r[2]&&p[1]<=r[1]+r[3];
const names=()=>model.controls.map(v=>v.Name);
const preference=()=>localStorage.setItem('settings',JSON.stringify({grid,showGrid}));
const bgr=h=>(h&255)<<16|(h&65280)|(h>>16&255);
const send=m=>{m={version:1,...m};if(ws?.readyState===1)ws.send(JSON.stringify(m));if(parent!==window)parent.postMessage(m,location.origin)};
let ws;
function report(error){status=String(error);live.textContent=status;if(page&&model){try{panels();return}catch{}}ctx.fillStyle='#213650';ctx.font='16px Segoe UI';ctx.fillText(status,24,44)}
function layout(){
 device=devicePixelRatio||1;W=innerWidth;H=innerHeight;L=160;R=W-290;X=L+34+pan[0];Y=118+pan[1];unit=zoom*4/3;
 desktop.width=W*device;desktop.height=H*device;ctx.setTransform(device,0,0,device,0,0);
}
function rect(c){
 if(c===model)return [X,Y,...model.client.map(v=>v*unit)];
 const access=places.find(p=>p.name===c.Name);
 const owner=c.parent?rect($(c.parent)):[X,Y];
 const nested=c.parent&&access&&access.place[2]>0;
 return [nested?X+access.place[0]*unit:owner[0]+c.Left*unit,nested?Y+access.place[1]*unit:owner[1]+c.Top*unit,c.Width*unit,c.Height*unit];
}
function visible(c){
 if(!c.kind)return true;
 if(c.kind==='Page'){
   const parent=$(c.parent),pages=model.controls.filter(n=>n.parent===c.parent);
   return visible(parent)&&pages[active[c.parent]??parent.Value??0]===c;
 }
 return !c.parent||visible($(c.parent));
}
function paintForm(){
 const [w,h]=model.client;
 if(w*h*unit*unit*device*device>60000000)throw Error('Reduce zoom to display this form');
 board.width=Math.ceil(w*unit*device);board.height=Math.ceil(h*unit*device);
 places=JSON.parse(page.paint(unit*device));
}
function draw(){
 ctx.clearRect(0,0,W,H);ctx.drawImage(chrome,0,0,W,H);
 ctx.save();ctx.beginPath();ctx.rect(L,54,R-L,H-83);ctx.clip();
 const [x,y,w,h]=rect(model);ctx.shadowColor='#14233d38';ctx.shadowBlur=15;ctx.shadowOffsetY=5;ctx.fillStyle='#fff';ctx.fillRect(x-1,y-1,w+2,h+2);ctx.shadowBlur=0;ctx.shadowOffsetY=0;
 ctx.drawImage(board,x,y,w,h);
 if(showGrid){ctx.fillStyle='#27426752';for(let i=grid[0]*unit;i<w;i+=grid[0]*unit)for(let j=grid[1]*unit;j<h;j+=grid[1]*unit)ctx.fillRect(x+i,y+j,1,1)}
 for(const c of targets()){
  const [a,b,cw,ch]=rect(c);ctx.strokeStyle='#186bc3';ctx.lineWidth=1;ctx.strokeRect(a-.5,b-.5,cw+1,ch+1);
  for(const [u,v] of handles){if(c===model&&(u===0||v===0))continue;
   ctx.fillStyle=c===ref()?'white':'#186bc3';ctx.fillRect(a+u*cw-3,b+v*ch-3,6,6);ctx.strokeRect(a+u*cw-3.5,b+v*ch-3.5,7,7)}
 }
 if(drag?.preview){ctx.strokeStyle='#1568bc';ctx.setLineDash([4,3]);for(const r of drag.preview)ctx.strokeRect(...r);
 ctx.strokeStyle='#de487c';for(const [a,b,c,d] of drag.guides||[]){ctx.beginPath();ctx.moveTo(a,b);ctx.lineTo(c,d);ctx.stroke()}}
 ctx.restore();
 if(menu)ctx.drawImage(popup,menu.x,menu.y,menu.w,menu.h)
}
function renderPanel(where,width,height,ground,lines){
 where.width=Math.round(width*device);where.height=Math.round(height*device);
 page.panel(where.getContext('2d'),device*4/3,width*.75,height*.75,bgr(ground),JSON.stringify(lines));
}
function row(list,title,x,y,w,h,bg,fg,bold=false,size=10){
 list.push([String(title),x*.75,y*.75,w*.75,h*.75,bgr(bg),bgr(fg),bold,size]);
}
function palette(){
 const dark=theme==='dark'||theme==='system'&&sys.matches;
 return dark?[0x192534,0x243347,0x304258,0xe4edfc,0xadc1d9,0x24578b,0xf0f7ff]:[0xe5ecf4,0xffffff,0xf3f6fa,0x22354b,0x54677d,0xd7e9ff,0x095ea9]
}
function panels(){
 const [ground,panel,shade,text,muted,highlight,accent]=palette();
 rows=[];hits=[];a11y.replaceChildren();
 function box(t,x,y,w,h,bg=panel,fg=text,strong=false,fn=null,size=10){
  row(rows,t,x,y,w,h,bg,fg,strong,size);
  if(fn){hits.push({r:[x,y,w,h],fn,t});accessible(t,fn)}
 }
 const bar=0x162d49;
 box('',0,0,W,53,bar);box('  CalcForms',10,15,125,28,bar,0xffffff,true,null,13);
 let pos=154;
 for(const t of ['Save','Undo','Redo','Edit','Format','View','Page']){
  let x=pos;box('  '+t,x,14,68,28,t==='Save'?0x226fc0:bar,0xffffff,true,()=>menus[t]?listMenu(x,48,menus[t],action):action(t));pos+=73
 }
 box('−',W-153,14,30,28,bar,0xffffff,true,()=>action('Zoom out'),13);
 box(Math.round(zoom*100)+'%',W-117,16,62,25,bar,0xffffff,false,()=>action('100%'));
 box('+',W-55,14,30,28,bar,0xffffff,true,()=>action('Zoom in'),13);
 box('',0,54,L,H-83,panel);box('TOOLBOX',14,72,L-18,26,panel,muted,true,null,9);
 let step=Math.min(34,Math.max(21,(H-143)/tools.length));
 tools.forEach((t,i)=>box('  '+t,7,105+i*step,L-14,step-2,tool===i?highlight:panel,tool===i?accent:text,tool===i,()=>{tool=i;sticky=false;status=i?'Click or draw on the form':'Ready';panels()}));
 box('',R,54,W-R,H-83,panel);
 box('PROPERTIES',R+15,71,250,24,panel,muted,true,null,9);
 box('  '+(selected.length>1?selected.length+' controls':ref().Name+'   ·   '+(ref().kind||'UserForm'))+'   ▾',R+11,100,266,28,shade,text,true,()=>listMenu(R+8,132,[model.Name,...names()],n=>select(n===model.Name?[]:[n])));
 for(const [i,t] of ['Alphabetic','Categorized'].entries())box('  '+t,R+11+i*133,134,131,24,category===!!i?highlight:shade,category===!!i?accent:muted,false,()=>{category=!!i;scroll=0;panels()},9);
 const exclude=['parent','kind','controls','tabs','client','changed','procedures'];
 const common=Object.keys(ref()).filter(k=>!exclude.includes(k)&&targets().every(c=>k in c)&&!(selected.length>1&&k==='Name'));
 const group=k=>/Left|Top|Width|Height/.test(k)?'Position':/Color|Caption|Font|Effect|Style|Picture/.test(k)?'Appearance':/Value|Source|Column|List/.test(k)?'Data':'Behavior';
 props=common.sort((a,b)=>category?group(a).localeCompare(group(b))||a.localeCompare(b):a.localeCompare(b));
 const lines=[];let last='';
 for(const k of props){if(category&&group(k)!==last){last=group(k);lines.push({title:last})}lines.push({k})}
 const count=Math.max(1,Math.floor((H-208)/25));scroll=Math.max(0,Math.min(scroll,lines.length-count));
 lines.slice(scroll,scroll+count).forEach(({k,title},i)=>{
   const y=170+i*25;
   if(title){box('  '+title,R+10,y,267,24,shade,muted,true);return}
   let v=targets().every(c=>c[k]===ref()[k])?label(ref()[k]):'';
   if(k.endsWith('Color')&&v)v='&H'+Number(v).toString(16).padStart(8,'0').toUpperCase();
   const bg=editing?.k===k?highlight:i%2?shade:panel;
   box(' '+k,R+9,y,118,24,bg,muted,false,()=>begin(k),9);
   box(' '+(editing?.k===k?input.value+'│':v),R+127,y,151,24,bg,text,false,()=>begin(k),9)
 });
 box('  '+model.Caption+(model.changed?'  *':''),X,Y-28,Math.max(10,Math.min(model.client[0]*unit,R-X)),28,0x35547b,0xffffff,true);
 box('',0,H-28,W,28,bar);
 box('   '+status,0,H-24,W-322,24,bar,0xffffff,false,null,9);
 box('Grid '+grid.join(' × ')+' pt     '+model.Name,W-302,H-24,300,24,bar,0xd8e8fa,false,null,9);
 renderPanel(chrome,W,H,ground,rows);
 for(const c of model.controls.filter(visible))accessible(c.Name+', '+c.kind+', '+pt(c.Left)+', '+pt(c.Top),()=>select([c.Name]),selected.includes(c.Name));
 draw()
}
function accessible(t,fn,pressed){
 const node=document.createElement('button');node.tabIndex=-1;node.textContent=t;node.onclick=fn;
 if(pressed!==undefined)node.setAttribute('aria-pressed',pressed);a11y.append(node)
}
function select(list,refresh=true){
 selected=[...new Set(list.filter(n=>names().includes(n)))];scroll=0;
 const c=ref();status=c.Name+(c.kind?'    '+pt(c.Left)+', '+pt(c.Top)+' pt    '+pt(c.Width)+' × '+pt(c.Height)+' pt':'');
 live.textContent=status;send({type:'selection',names:selected});if(refresh)panels()
}
function edit(cmd,next){
 if(sending)throw Error('Save in progress');
 const old=names();page.command(JSON.stringify(cmd));history.push(cmd);model=JSON.parse(page.model());
 if(cmd.op==='add')next=[cmd.name||names().find(n=>!old.includes(n))];
 if(cmd.op==='rename'){next=selected.length?[cmd.new]:[];send({type:'renamed',old:cmd.name,new:cmd.new})}
 select(next||selected,false);
 if(cmd.op==='rename'){const events=procedures.concat(model.procedures).filter(n=>n.toLowerCase().startsWith(cmd.name.toLowerCase()+'_'));if(events.length)status='Procedures unchanged: '+[...new Set(events)].join(', ')}
 paintForm();panels();send({type:'changed',changed:model.changed});
}

function listMenu(x,y,items,choose,at=0){
 menu={x,y,items,choose,at};showMenu()
}
function showMenu(){
 const [ground,panel,shade,text,muted,highlight,accent]=palette(),lines=[];
 const count=Math.floor((H-40)/26),m=menu;
 m.w=Math.min(W-10,Math.ceil(m.items.length/count)*205);m.h=8+Math.min(m.items.length,count)*26;
 m.x=Math.max(0,Math.min(m.x,W-m.w-6));m.y=Math.max(0,Math.min(m.y,H-m.h-6));
 m.items.forEach((n,i)=>row(lines,'  '+n,4+205*Math.floor(i/count),4+(i%count)*26,197,25,m.at===i?highlight:panel,text,false,10));
 m.count=count;renderPanel(popup,m.w,m.h,panel,lines);draw()
}
function choose(i){
 const m=menu;menu=null;draw();
 if(i>=0&&i<m.items.length)m.choose(m.items[i],i)
}
function begin(k){
 const v=ref()[k];
 if(typeof v==='boolean'){listMenu(R,150,['True','False'],t=>set(k,t==='True'));return}
 if(k.endsWith('Color')){
   const colors={Black:0,White:0xffffff,Red:0xff,Green:0x008000,Blue:0xff0000,Yellow:0xffff,'Button face':0x8000000f,'Window':0x80000005,'Window text':0x80000008,'Button text':0x80000012};
   listMenu(R,150,[...Object.keys(colors),'Custom…'],t=>t==='Custom…'?field(k,label(v),x=>set(k,parseNumber(x))):set(k,colors[t]));return
 }
 field(k,label(v),x=>set(k,typeof v==='number'?parseNumber(x):x))
}
function parseNumber(t){if(!t.trim()||!Number.isFinite(Number(t.replace(/^&H/i,'0x'))))throw Error('Enter a number');return Number(t.replace(/^&H/i,'0x'))}
function field(k,v,accept){
 editing={k,accept};input.value=v;input.setAttribute('aria-label',k);input.focus();input.select();
 status=k==='Font'?'Font size, effects, weight and family. Enter to apply':k+'    Enter to apply    Esc to cancel';panels()
}
function end(apply){
 const e=editing;editing=null;
 try{if(apply)e.accept(input.value);else{status='Cancelled';panels()}}
 catch(err){editing=e;input.focus();report(err);return false}
 desktop.focus();return true
}
function set(k,v){
 edit(k==='Name'?{op:'rename',name:ref().Name,new:v}:targets().map(c=>({op:'set',name:c.Name,property:k,value:v})))
}
input.oninput=()=>{if(editing){if(!props.includes(editing.k))status=editing.k+'    '+input.value+'│';panels()}};
input.onkeydown=e=>{e.stopPropagation();if(e.isComposing)return;if(['Enter','Escape','Tab'].includes(e.key)){e.preventDefault();let k=editing.k;if(end(e.key!=='Escape')&&e.key==='Tab')begin(props[(props.indexOf(k)+1)%props.length])}};
function container(c){return c.kind==='Frame'||c.kind==='Page'}
function tabOrder(){
 const parent=container(ref())?ref().Name:ref().parent||'';
 const order=model.controls.filter(c=>c.parent===parent).sort((a,b)=>a.TabIndex-b.TabIndex).map(c=>c.Name);
 if(!order.length)return report('No controls in this container');
 const show=i=>listMenu((W-210)/2,110,[...order.map((n,i)=>(i+1)+'   '+n),'Move up','Move down','Apply tab order'],(_,j)=>{
 if(j===order.length+2)return edit({op:'tab_order',parent,names:order});
 if(j<order.length)return show(j);
 const dest=Math.min(order.length-1,Math.max(0,i+(j===order.length?-1:1)));
 order.splice(dest,0,order.splice(i,1)[0]);show(dest)
 },i);
 show(0)
}
function action(t){
 const c=ref(),name=c.Name,index=active[name]??c.Value??0;
 if(format.includes(t))return edit({op:'format',action:t.toLowerCase().replaceAll(' ','_'),names:selected,grid});
 if(['Front','Back','Forward','Backward'].includes(t))return edit(selected.map(name=>({op:'order',name,direction:t.toLowerCase()})));
 if(t==='Undo'||t==='Redo')return edit({op:t.toLowerCase()});
 if(t==='Save'){if(!sending){sending=true;send({type:'write',commands:history,revision})}return}
 if(t==='Code')return code(false);
 if(t==='Delete'&&selected.length)return edit(selected.map(name=>({op:'delete',name})),[]);
 if(t==='Select all')return select(model.controls.filter(n=>n.parent===(c.parent||'')).map(n=>n.Name));
 if(t==='Tab order')return tabOrder();
 if(t==='Grid'){showGrid=!showGrid;preference();draw();return}
 if(t==='Grid spacing')return field('Horizontal, vertical spacing',grid.join(','),s=>{const a=s.split(',').map(Number);if(a.length!==2||!a.every(v=>v>=2&&v<=60))throw Error('Use two spacings from 2 to 60');grid=a;preference();panels()});
 if(t==='Zoom in'||t==='Zoom out'||t==='100%'){zoom=t==='100%'?1:Math.max(.25,Math.min(4,zoom+(t==='Zoom in'?.25:-.25)));layout();paintForm();panels();return}
 if(t==='Group'){if(selected.length<2)throw Error('Select two or more controls');groups.push([...selected]);status='Grouped';panels();return}
 if(t==='Ungroup'){groups=groups.filter(g=>!g.some(n=>selected.includes(n)));status='Ungrouped';panels();return}
 if(['Copy','Cut','Paste'].includes(t))return clipboard(t);
 if(menus.Page.includes(t)){
 if(!['MultiPage','TabStrip'].includes(c.kind))throw Error('Select a MultiPage or TabStrip');
 if(t==='New')return edit({op:'add_page',name});
 if(t==='Delete page'){active[name]=0;return edit({op:'delete_page',name,index})}
 if(t==='Rename page')return field('Tab caption',c.tabs?.[index]||'',caption=>edit({op:'rename_page',name,index,caption}));
 return edit({op:'move_page',name,index,to:index+(t==='Move left'?-1:1)})
 }
}
function code(event=true){
 const c=ref(),control=c.kind?c.Name:'UserForm',change=['TextBox','ComboBox','ScrollBar','SpinButton','MultiPage','TabStrip'].includes(c.kind);
 const name=event?(change?'Change':'Click'):'',declaration=event?'Private Sub '+control+'_'+name+'()':'';
 if(host){send({type:'open_code',control,event:name,declaration});return}
 if(!event)return report('Open the .frm file in your code editor');
 edit({op:'event',name:c.Name});report(declaration+'   ·   Save to write the procedure')
}
async function clipboard(t){
 try{
 if(t==='Paste'){
 const data=JSON.parse(await navigator.clipboard.readText());
 const parent=container(ref())?ref().Name:ref().parent||'';
 edit({op:'paste',source:data.source,parent,grid});return
 }
 if(!selected.length)return;
 await navigator.clipboard.writeText(JSON.stringify({source:JSON.parse(page.copy(JSON.stringify(selected)))}));
 if(t==='Cut')action('Delete');else report('Copied '+selected.join(', '))
 }catch(e){report(e)}
}
function hit(p){return model.controls.filter(c=>visible(c)&&inside(p,rect(c))).reverse().sort((a,b)=>depth(b)-depth(a))[0]}
function depth(c){return c.parent?1+depth($(c.parent)):0}
function target(p,skip=[]){
 let c=hit(p);while(c&&(!container(c)||skip.includes(c.Name)))c=c.parent?$(c.parent):null;
 return c?.Name||''
}
function handle(p){
 const [x,y,w,h]=rect(ref());
 return handles.find(([u,v])=>(selected.length||u&&v)&&Math.abs(p[0]-x-u*w)<=6&&Math.abs(p[1]-y-v*h)<=6)
}
function pointer(e){return [e.clientX,e.clientY]}
desktop.onpointerdown=e=>{
 if(editing&&!end(true))return;
 desktop.focus();const p=pointer(e),[x,y]=p;
 if(menu){choose(inside(p,[menu.x,menu.y,menu.w,menu.h])?Math.floor((x-menu.x)/205)*menu.count+Math.floor((y-menu.y-4)/26):-1);return}
 const button=hits.find(h=>inside(p,h.r));
 if(button){
   button.fn();
   if(x<L&&y>95&&tool){drag={tool,start:p,fromPalette:true};desktop.setPointerCapture(e.pointerId)}
   return
 }
 const size=handle(p);
 if(!size&&!inside(p,rect(model)))return;
 desktop.setPointerCapture(e.pointerId);
 if(tool){drag={tool,start:p,parent:target(p)};return}
 if(size){drag={start:p,size,original:targets().map(rect)};return}
 let c=hit(p);
 if(c&&['MultiPage','TabStrip'].includes(c.kind)&&y-rect(c)[1]<22*unit){
  const n=Math.min((c.tabs||[]).length-1,Math.floor((x-rect(c)[0])/(55*unit)));
  if(n>=0){active[c.Name]=n;page.select_page(c.Name,n);paintForm()}
 }
 if(!c||container(c)&&y-rect(c)[1]>16*unit){
   select(c?[c.Name]:[]);drag={start:p,box:true,parent:c?.Name||''};return
 }
 const n=c.Name;
 if(e.shiftKey||e.ctrlKey){select(selected.includes(n)?selected.filter(x=>x!==n):[...selected,n]);return}
 if(!selected.includes(n))select(groups.find(g=>g.includes(n))||[n]);
 drag={start:p,original:targets().map(rect)}
};
function snap(x,a,e){return e.altKey?x:Math.round(x/grid[a])*grid[a]}
desktop.onpointermove=e=>{
 if(!drag)return;
 const p=pointer(e),[x,y]=drag.start;
 let dx=p[0]-x,dy=p[1]-y;
 if(!drag.preview&&Math.abs(dx)+Math.abs(dy)<4)return;
 if(e.shiftKey){if(Math.abs(dx)>Math.abs(dy))dy=0;else dx=0}
 if(drag.tool||drag.box){drag.preview=[[Math.min(x,p[0]),Math.min(y,p[1]),Math.abs(dx),Math.abs(dy)]]}
 else{
   const [a,b]=drag.size||[1,1];
   dx=snap(dx/unit,0,e)*unit;dy=snap(dy/unit,1,e)*unit;
   drag.preview=drag.original.map(([l,t,w,h])=>drag.size?[l+(a===0?dx:0),t+(b===0?dy:0),Math.max(2,w+dx*(a*2-1)),Math.max(2,h+dy*(b*2-1))]:[l+dx,t+dy,w,h]);
   drag.guides=[];const r=drag.preview.at(-1);
   for(const c of model.controls){if(selected.includes(c.Name)||!visible(c))continue;
    const q=rect(c);
    if(Math.abs(q[0]-r[0])<1)drag.guides.push([r[0],Y,r[0],H]);
    if(Math.abs(q[1]-r[1])<1)drag.guides.push([X,r[1],R,r[1]])
   }
 }
 draw()
};
desktop.onpointerup=e=>{
 if(!drag)return;
 const d=drag,p=pointer(e);drag=null;draw();
 if(d.tool){
   if(!inside(p,rect(model)))return;
   const parent=d.fromPalette?target(p):d.parent;
   const [x,y]=rect($(parent)),r=d.fromPalette?p:d.preview?.[0]||d.start;
   const cmd={op:'add',kind:tools[d.tool],parent,left:snap((r[0]-x)/unit,0,e),top:snap((r[1]-y)/unit,1,e)};
   if(r[2]>6&&r[3]>6){cmd.width=Math.max(1,snap(r[2]/unit,0,e));cmd.height=Math.max(1,snap(r[3]/unit,1,e))}
   if(!sticky)tool=0;
   edit(cmd);return
 }
 if(!d.preview)return;
 if(d.box){
   const r=d.preview[0];select(model.controls.filter(c=>c.parent===d.parent&&inside(rect(c),r)).map(c=>c.Name));return
 }
 const parent=target(p,selected);
 edit(targets().map((c,i)=>{
   const [l,t,w,h]=d.preview[i],name=c.Name;
   if(!c.kind)return {op:'resize',name,width:c.Width+(w-d.original[i][2])/unit,height:c.Height+(h-d.original[i][3])/unit};
   if(d.size)return {op:'resize',name,left:c.Left+(l-d.original[i][0])/unit,top:c.Top+(t-d.original[i][1])/unit,width:w/unit,height:h/unit};
   const [x,y]=rect($(parent));
   return {op:c.parent===parent?'move':'reparent',name,parent,left:(l-x)/unit,top:(t-y)/unit}
 }))
};
desktop.ondblclick=e=>{if(e.clientX<L&&tool){sticky=true;status=tools[tool]+'   ·   Esc to finish';panels()}else if(inside(pointer(e),rect(model)))code()};
desktop.oncontextmenu=e=>{e.preventDefault();listMenu(e.clientX,e.clientY,menus.Edit,action)};
desktop.onwheel=e=>{e.preventDefault();if(e.ctrlKey)action(e.deltaY<0?'Zoom in':'Zoom out');else if(e.clientX>=R){scroll+=Math.sign(e.deltaY)*3;panels()}else{pan[+!e.shiftKey]-=e.deltaY;layout();panels()}};

desktop.onkeydown=e=>{
 const k=e.key,ctrl=e.ctrlKey||e.metaKey;
 if(menu){
  e.preventDefault();
  if(k==='Escape'){menu=null;draw();return}
  if(k==='Enter'){choose(menu.at);return}
  const n=menu.items.length;menu.at=(menu.at+({ArrowDown:1,ArrowUp:-1,ArrowRight:menu.count,ArrowLeft:-menu.count}[k]||0)+n)%n;
  live.textContent=menu.items[menu.at];showMenu();return
 }
 const shortcut=ctrl?({z:e.shiftKey?'Redo':'Undo',y:'Redo',s:'Save',a:'Select all',j:'Front',k:'Back',c:'Copy',x:'Cut',v:'Paste'}[k.toLowerCase()]):({Delete:'Delete',F7:'Code'}[k]);
 if(shortcut){e.preventDefault();action(shortcut);return}
 if(e.altKey){
  e.preventDefault();
  const n={e:'Edit',o:'Format',v:'View',p:'Page'}[k.toLowerCase()];
  if(n)listMenu(250,50,menus[n],action);
  if(k.toLowerCase()==='t')listMenu(12,90,tools.slice(1),kind=>edit({op:'add',kind,parent:container(ref())?ref().Name:ref().parent||'',left:grid[0],top:3*grid[1]}));
  return
 }
 if(k==='F4'){e.preventDefault();listMenu(R,130,props,begin);return}
 if(k==='F2'){e.preventDefault();begin('Name');return}
 if(k==='Escape'){sticky=false;tool=0;drag=null;select(ref().parent?[ref().parent]:[]);return}
 if(k==='Enter'){code();return}
 if(k==='Tab'){
  e.preventDefault();
  const items=model.controls.filter(visible).sort((a,b)=>a.TabIndex-b.TabIndex);
  if(items.length){const c=items[(items.indexOf(ref())+(e.shiftKey?-1:1)+items.length)%items.length];select(ctrl?[...selected,c.Name]:[c.Name])}
  return
 }
 if(k.startsWith('Arrow')){
   e.preventDefault();
   const a=+(k==='ArrowDown'||k==='ArrowUp'),step=(ctrl?.75:grid[a])*(k==='ArrowDown'||k==='ArrowRight'?1:-1);
   const key=(e.shiftKey?['Width','Height']:['Left','Top'])[a];
   if(!selected.length&&!e.shiftKey)return;
   edit(targets().map(c=>({op:e.shiftKey?'resize':'move',name:c.Name,[key.toLowerCase()]:c[key]+step})))
 }
};
function resize(){
 if(!page)return;
 layout();paintForm();panels()
}
function receive(m){
 if(m.version!==1)return;
 try{
 switch(m.type){
 case 'loaded':
  revision=m.revision;host=m.host;page=new Page(board.getContext('2d'),new Uint8Array(m.frm),new Uint8Array(m.frx),m.project);
  model=JSON.parse(page.model());document.title=model.Name+' · CalcForms Designer';
  resize();desktop.focus();send({type:'ready',name:model.Name,read_only:false});break;
 case 'saved':
  sending=false;revision=m.revision;history=[];page.saved();model=JSON.parse(page.model());status='Saved '+model.Name;panels();send({type:'changed',changed:false});break;
 case 'error':sending=false;report(m.error);break;
 case 'save':case 'undo':case 'redo':action(m.type[0].toUpperCase()+m.type.slice(1));break;
 case 'command':edit(m.command);break;
 case 'select':select(m.names);break;
 case 'procedures':procedures=m.names;break;
 case 'theme':theme=m.theme;panels();break;
 case 'close':send({type:'close',changed:model.changed});break;
 default:throw Error('Unknown message '+m.type)
 }
 }catch(e){report(e);send({type:'error',error:String(e)})}
}
window.addEventListener('message',e=>{if(e.source===parent&&parent!==window&&e.origin===location.origin)receive(e.data)});
window.addEventListener('error',e=>report(e.error||e.message));
window.addEventListener('unhandledrejection',e=>report(e.reason));
window.addEventListener('beforeunload',e=>{if(model?.changed){e.preventDefault();e.returnValue=''}});
window.onresize=resize;sys.onchange=resize;
layout();ctx.fillStyle='#203854';ctx.font='16px Segoe UI';ctx.fillText('Opening CalcForms Designer…',28,44);
await init();
ws=new WebSocket(new URL('session',location.href.replace('http:','ws:')));
ws.onopen=()=>send({type:'load'});
ws.onmessage=e=>receive(JSON.parse(e.data));
ws.onclose=()=>report('Disconnected. Changes have not been saved.');
