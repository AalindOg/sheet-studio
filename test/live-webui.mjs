import {loadEnvFile} from 'node:process';
import {mkdir, writeFile} from 'node:fs/promises';
import {renderStream} from '../src/plan.js';
import assert from 'node:assert/strict';
loadEnvFile(process.argv[2]);
const origin=process.argv[3]??'http://127.0.0.1:18879';
const prompt='Build a monthly ad budget for a fictional bakery. Budget 1200, actual spend 420, and calculate remaining. Make exactly four components: a Note, two NumberInput controls and a Metric. Put the root first and list all four IDs in written order. Use decimal points only where necessary.';
const started=performance.now();
const r=await fetch(origin+'/api/generate',{method:'POST',headers:{'content-type':'application/json','x-studio-key':process.env.STUDIO_KEY},body:JSON.stringify({prompt}),signal:AbortSignal.timeout(124000)});
assert.equal(r.status,200,await (!r.ok?r.text():''));
let content='',chunks=0,createdAt,firstWriteAt,eof;
const ops=[];const dec=new TextDecoder();
async function* read(){for await(const b of r.body){const text=dec.decode(b,{stream:true});content+=text;chunks++;yield text;}eof=performance.now();const tail=dec.decode();if(tail)yield tail;}
const surface={open:async()=>{createdAt=performance.now();},write:async o=>{firstWriteAt??=performance.now();ops.push(o);},finish:async()=>{}};
try{
 const result=await renderStream(read(),surface);
 assert.ok(chunks>1&&firstWriteAt<eof);
 assert.ok(ops.some(o=>o.kind==='metric')&&ops.some(o=>o.kind==='number'));
 console.log(JSON.stringify({provider:'real isolated Open WebUI with local Ollama',sheetHost:'contract recorder only',title:result.title,chunks,firstWriteMs:Math.round(firstWriteAt-started),firstHeaderMs:Math.round(createdAt-started),eofMs:Math.round(eof-started),kinds:ops.map(o=>o.kind)},null,2));
}finally{await mkdir('artifacts',{recursive:true});await writeFile('artifacts/live-owui.openui',content);console.log(content.slice(0,1600));}
