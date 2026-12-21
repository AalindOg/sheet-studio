import './pane.css';
import {WorkbookPlan,renderStream} from './plan.js';
import {samples,replay} from './samples.js';
import {ExcelSurface} from './excel.js';

const $=id=>document.getElementById(id);
let config={mode:'disabled',enabled:false}, current=null, run=null;
const names={heading:'Section',note:'Note',number:'Numeric input',slider:'Range control',input:'Text input',dropdown:'Dropdown',metric:'Formula',table:'Excel table',chart:'Excel chart',action:'Reset action'};
function status(msg,error=false){$('status').textContent=msg;$('status').dataset.level=error?'error':'info';}
function busy(active){
 $('stop').hidden=!active;$('stop').disabled=false;$('send').disabled=active||!config.enabled;$('render').disabled=active;$('focus').disabled=active;
 for(const b of document.querySelectorAll('[data-sample],#controls input,#controls button'))b.disabled=active;
}
function activity(op){const row=document.createElement('li'),k=document.createElement('span'),v=document.createElement('b');k.textContent=names[op.kind];v.textContent=op.label;row.append(k,v);$('events').append(row);row.parentNode.scrollTop=row.parentNode.scrollHeight;}
function initControls(ops,session){
 const area=$('controls'); const sliders=new Map();
 for(const op of ops.values())if(op.kind==='slider'){
   const lab=document.createElement('label'), n=document.createElement('output'), slider=document.createElement('input');lab.textContent=`${op.label} · `;n.value=display(op.value,op.format);lab.append(n);
   slider.type='range';slider.min=op.min;slider.max=op.max;slider.step=op.step;slider.value=op.value;slider.id='slider-'+op.id;lab.htmlFor=slider.id;area.append(lab,slider);sliders.set(op.id,{slider,n,op});
   slider.addEventListener('input',()=>n.value=display(Number(slider.value),op.format));
   slider.addEventListener('change',()=>{if(current!==session||run)return;session.surface.set(op.id,Number(slider.value)).catch(()=>status('Excel could not confirm that value. Check the current value in the worksheet.',true));});
 }
 if([...ops.values()].some(op=>op.kind==='action')){const b=document.createElement('button');b.type='button';b.textContent='Reset generated inputs';b.addEventListener('click',async()=>{if(run||current!==session)return;b.disabled=true;try{await session.surface.reset();update();}catch{status('Could not reset the generated sheet.',true);}finally{b.disabled=!!run;}});area.append(b);}
 function display(v,f){return f==='percent'?new Intl.NumberFormat('en',{style:'percent',maximumFractionDigits:2}).format(v):String(v);}
 function update(change){for(const [id,{slider,n,op}] of sliders){const v=change?.id===id?change.value:change===undefined?op.value:null;if(typeof v==='number'){slider.value=v;n.value=display(v,op.format);}}}
 if(session.surface.watch)Promise.resolve(session.surface.watch(update)).catch(()=>status('Dashboard built. Live sheet-to-pane feedback is unavailable on this host.',true));
}
async function* fetchModel(prompt,signal){
 const key=$('access').value;
 const res=await fetch('/api/generate',{method:'POST',headers:{'Content-Type':'application/json','x-studio-key':key},body:JSON.stringify({prompt}),signal,cache:'no-store'});
 if(!res.ok)throw Error(res.status===401||res.status===403?'Check the Studio access key.':res.status===429?'A build is already running.':res.status===503?'No model is configured for this add-in.':'The configured model could not start.');
 if(!res.body)throw Error('No model stream received.');
 const reader=res.body.getReader(),decoder=new TextDecoder();try{for(;;){const {done,value}=await reader.read();if(done)break;const chunk=decoder.decode(value,{stream:true});if(chunk)yield chunk;}const tail=decoder.decode();if(tail)yield tail;}finally{await reader.cancel().catch(()=>{});reader.releaseLock();}
}
async function build(kind,value){
 if(run)return;
 if(kind==='paste'){try{const p=new WorkbookPlan();p.push(value);p.end();}catch(e){status(e.message,true);return;}}
 const session={surface:new ExcelSurface(),cancel:new AbortController(),count:0};run=session;busy(true);
 try{
  if(current?.surface.close)await current.surface.close().catch(()=>{});current=session;
  $('events').replaceChildren();$('controls').replaceChildren();$('output').textContent='';$('inspect').hidden=false;$('focus').hidden=true;
  status(kind==='live'?'Waiting for the first model statement…':'Rendering into a new worksheet…');
  const from=kind==='live'?fetchModel(value,session.cancel.signal):replay(value,session.cancel.signal,kind==='sample'?205:0);
  const plan=await renderStream(from,session.surface,{signal:session.cancel.signal,onText:s=>{$('output').textContent+=s;},onOp:op=>{activity(op);session.count++;status(`${session.count} ${session.count===1?'component':'components'} written. Build in progress…`);}});
  status(`${plan.title}: ${plan.ops.size} components written. Edit the inputs on your new sheet.`);$('focus').hidden=false;initControls(plan.ops,session);
 }catch(e){
  const cause=session.cancel.signal.aborted?'Build stopped.':(e.message||'Excel write failed.');
  status(cause+(session.count?' Completed writes remain on the new worksheet.':''),true);$('focus').hidden=!session.count;
 }finally{run=null;busy(false);}
}
for(const b of document.querySelectorAll('[data-sample]'))b.addEventListener('click',()=>void build('sample',samples[b.dataset.sample]));
$('render').addEventListener('click',()=>void build('paste',$('lang').value));
$('stop').addEventListener('click',()=>{if(run){run.cancel.abort();$('stop').disabled=true;status('Stopping after any in-flight Excel write…');}});
$('focus').addEventListener('click',()=>current?.surface.focus().catch(()=>status('This worksheet could not be located.',true)));
$('generate').addEventListener('submit',e=>{e.preventDefault();const s=$('prompt').value.trim();if(s.length<8){status('Describe what you want the worksheet to do.',true);return;}if(!$('access').value){status('Enter your Studio access key.',true);return;}void build('live',s);});
async function boot(){
 const showInstall=()=>{$('install').hidden=false;$('host').textContent='INSTALL INSIDE EXCEL';};
 if(!globalThis.Office?.onReady){showInstall();return;}
 const timer=setTimeout(showInstall,4000);
 let info;
 try{info=await Office.onReady();}catch{showInstall();return;}finally{clearTimeout(timer);}
 const inExcel=String(info?.host).toLowerCase()==='excel';
 if(!inExcel){showInstall();return;}
 if(!globalThis.Excel||!Office.context?.requirements?.isSetSupported('ExcelApi','1.8')){
   $('install').hidden=true;$('host').textContent='EXCEL API 1.8 OR NEWER REQUIRED';return;
 }
 $('install').hidden=true;$('workspace').hidden=false;$('host').textContent='CONNECTED TO EXCEL';
 try{const res=await fetch('/api/status',{cache:'no-store'});if(res.ok){const a=await res.json();config={mode:a.provider??a.mode??'disabled',enabled:a.enabled===true||a.generation===true||a.live===true};}}catch{}
 $('provider').textContent=config.enabled?String(config.mode).toUpperCase():'EXAMPLES AVAILABLE';
 $('key-field').hidden=!config.enabled;
 if(!config.enabled)$('provider-note').textContent='Live generation isn’t connected here. Try a sample or paste your own OpenUI Lang.';
 busy(false);
}
void boot();
