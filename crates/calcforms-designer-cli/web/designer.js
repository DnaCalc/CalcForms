// Browser services only. The VBA project also runs in the desktop host.
import init, {Page} from './calcforms_designer_page.js';
const canvas=document.querySelector('#desktop'), ctx=canvas.getContext('2d');
const live=document.querySelector('#announce'),access=document.querySelector('#accessible');
const input=document.querySelector('#input'),picture=document.querySelector('#picture');
const scheme=matchMedia('(prefers-color-scheme: dark)');
let page,revision,scale,ws,system=true;
function send(message){
 const m={version:1,...message};
 if(ws?.readyState===1)ws.send(JSON.stringify(m));
 if(parent!==window && !['load','write'].includes(m.type))parent.postMessage(m,location.origin);
}
function report(error){
 live.textContent=String(error);
 if(page){page.error(String(error));drain();page.paint(scale,false)}
 else send({type:'error',error:String(error)});
}
function drain(){
 for(const m of JSON.parse(page.events())){
  switch(m.type){
   case 'write':send({...m,revision});break;
   case 'copy':navigator.clipboard.writeText(m.text).catch(report);break;
   case 'paste':navigator.clipboard.readText().then(t=>dispatch('paste',null,t)).catch(report);break;
   case 'picture':picture.click();break;
   case 'selection':live.textContent=m.names.join(', ');send(m);break;
   default:send(m)
  }
 }
}
function paint(update='all'){
 drain();
 if(!update)return;
 page.paint(scale,update==='overlay');
 if(update==='overlay')return;
 access.replaceChildren();
 for(const n of JSON.parse(page.accessibility())){
  const node=document.createElement('button');
  node.tabIndex=-1;node.textContent=n.label;
  if(n.selected!==undefined)node.setAttribute('aria-pressed',n.selected);
  node.onclick=()=>dispatch('access',null,n.action);
  access.append(node);
 }
}
function resize(){
 if(!page)return;
 const ratio=devicePixelRatio||1;
 canvas.width=innerWidth*ratio;canvas.height=innerHeight*ratio;
 const w=Math.max(520,innerWidth*.75),h=Math.max(270,innerHeight*.75);
 scale=Math.min(canvas.width/w,canvas.height/h);
 page.viewport(w,h);paint();
}
function dispatch(kind,e,text=''){
 if(!page)return;
 const mods=(e?.shiftKey?1:0)|(e?.ctrlKey||e?.metaKey?2:0)|(e?.altKey?4:0);
 const unit=devicePixelRatio/scale;
 try{paint(page.input(kind,(e?.clientX||0)*unit,(e?.clientY||0)*unit,mods,text))}
 catch(err){report(err)}
}
canvas.onpointerdown=e=>{
 canvas.setPointerCapture(e.pointerId);input.focus({preventScroll:true});
 dispatch(e.button===2?'context':'down',e)
};
canvas.onpointermove=e=>{if(e.buttons&1)dispatch('move',e)};
canvas.onpointerup=e=>dispatch('up',e);
canvas.ondblclick=e=>dispatch('double',e);
canvas.oncontextmenu=e=>e.preventDefault();
canvas.onwheel=e=>{e.preventDefault();dispatch('wheel',e,String(e.deltaY*.75))};
window.onkeydown=e=>{
 if(e.isComposing)return;
 if(e.key.length!==1||e.altKey||e.ctrlKey||e.metaKey)e.preventDefault();
 dispatch('key',e,e.key);
};
input.oninput=e=>{if(!e.isComposing){dispatch('text',e,input.value);input.value=''}};
input.oncompositionend=e=>{dispatch('text',e,e.data);input.value=''};
picture.onchange=async()=>{
 const f=picture.files[0];if(!f)return;
 try{if(f.size>16000000)throw Error('Picture exceeds 16 MB');
 page.picture(new Uint8Array(await f.arrayBuffer()));paint()}
 catch(e){report(e)}finally{picture.value=''}
};
function receive(m,server=false){
 if(m?.version!==1)return;
 try{
  if(server && m.type==='loaded'){
   revision=m.revision;
   page=new Page(ctx,new Uint8Array(m.frm),new Uint8Array(m.frx),m.project,m.host);
   if(m.reason)page.read_only(m.reason);
   const name=JSON.parse(page.model()).Name;
   document.title=name+' · CalcForms Designer';
   page.message(JSON.stringify({version:1,type:'theme',theme:scheme.matches?'dark':'light'}));
   resize();input.focus();send({type:'ready',name,read_only:!!m.reason,reason:m.reason});return;
  }
  if(server&&m.type==='saved')revision=m.revision;
  if(m.type==='theme'){system=m.theme==='system';if(system)m={...m,theme:scheme.matches?'dark':'light'}}
  page.message(JSON.stringify(m));paint();
  if(server&&m.type==='saved')send(m);
 }catch(err){report(err)}
}
window.addEventListener('message',e=>{
 if(e.source===parent&&parent!==window&&e.origin===location.origin&&!['loaded','saved','error'].includes(e.data?.type))receive(e.data)
});
window.addEventListener('beforeunload',e=>{if(page?.changed()){e.preventDefault();e.returnValue=''}});
window.onresize=resize;
scheme.onchange=()=>{if(system)receive({version:1,type:'theme',theme:'system'})};
await init();
ws=new WebSocket(new URL('session',location.href.replace('http:','ws:')));
ws.onopen=()=>send({type:'load'});
ws.onmessage=e=>receive(JSON.parse(e.data),true);
ws.onclose=()=>report('Disconnected. Changes have not been saved.');
