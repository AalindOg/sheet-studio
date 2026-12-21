import {parse} from '@openuidev/lang-core';

export const components = Object.freeze({
  Dashboard:['title','blocks'], Heading:['text'], Note:['text'],
  NumberInput:['label','value','min','max','format'], Slider:['label','value','min','max','step','format'],
  Dropdown:['label','options','value'], TextInput:['label','value'], Metric:['label','expression','format'],
  Table:['label','headers','rows'], Chart:['label','source','type'], Button:['label','action']
});
const catalog = new Map(Object.entries(components).map(([name,params])=>[name,{params:params.map(name=>({name,required:true}))}]));
const check=(condition,message)=>{if(!condition)throw Error(message);};
const text=(v,n=120)=>typeof v==='string'&&v.trim().length>0&&v.length<=n&&!/[\u0000-\u001f\u007f-\u009f]/u.test(v);
const num=v=>typeof v==='number'&&Number.isFinite(v)&&Math.abs(v)<=1e12;
const fmt=v=>['money','percent','number','text'].includes(v);
const forbidden=new Set(['root','constructor','prototype','__proto__','toString','valueOf']);
const idOK=x=>typeof x==='string'&&/^[a-z][a-z0-9_]{0,30}$/.test(x)&&!forbidden.has(x);
const idPattern='[a-z][a-z0-9_]{0,30}';
const literalString='"(?:[^"\\\\\n]|\\\\.)*"';
const rootRE=new RegExp(`^root\\s*=\\s*Dashboard\\(\\s*(${literalString})\\s*,\\s*\\[\\s*(${idPattern}(?:\\s*,\\s*${idPattern})*)\\s*\\]\\s*\\)$`);
const lineRE=new RegExp(`^(${idPattern})\\s*=\\s*([A-Z][A-Za-z]{0,20})\\((.*)\\)$`);
const funcs=new Map(Object.entries({ABS:[1,1],ROUND:[2,2],IF:[3,3],AND:[2,12],OR:[2,12],SUM:[1,12],MIN:[1,12],MAX:[1,12],AVERAGE:[1,12]}));

// Excel formula strings are generated from this tiny arithmetic grammar, not accepted from the model.
export function formula(source,lookup,row=0,index=0){
 check(text(source,240),'Invalid formula text.');
 const token=/\s*(@[a-z][a-z0-9_]*|#[1-8]|\d+(?:\.\d+)?|"[A-Za-z0-9 ._%/-]{0,48}"|[A-Z]+|<=|>=|<>|[=<>+*/^(),-])/y;
 let p=0;const ts=[];const src=source.trim();while(p<src.length){token.lastIndex=p;const m=token.exec(src);check(m,'Unknown formula token.');ts.push(m[1]);p=token.lastIndex;}
 check(ts.length<=120,'Formula is too complex.');let i=0;
 const use=s=>ts[i]===s?(i++,true):false;
 const eat=s=>check(use(s),`Expected “${s}” in formula.`);
 function atom(depth){
  check(depth<=14,'Formula nesting is too deep.');const t=ts[i++];check(t,'Incomplete formula.');
  if(t==='('){const v=expr(depth+1);eat(')');return `(${v})`;}
  if(t==='-'||t==='+')return t+atom(depth+1);
  if(t.startsWith('@')){const ref=lookup.get(t.slice(1));check(ref&&['number','slider','dropdown','metric'].includes(ref.kind),`Unknown or unsupported reference ${t}.`);return `$C$${ref.row}`;}
  if(t.startsWith('#')){const col=+t.slice(1);check(row&&col<=index,'Table formulas can only read earlier columns on this row.');return `${String.fromCharCode(65+col)}${row}`;}
  if(/^\d/.test(t)){check(num(Number(t)),'Formula number is out of bounds.');return String(Number(t));}
  if(t.startsWith('"'))return t;
  const bounds=funcs.get(t);check(bounds,`Function ${t} is not supported.`);eat('(');const args=[expr(depth+1)];while(use(','))args.push(expr(depth+1));eat(')');check(args.length>=bounds[0]&&args.length<=bounds[1],`Incorrect arguments to ${t}.`);return `${t}(${args.join(',')})`;
 }
 const group=(f,ops)=>(d)=>{let v=f(d);while(ops.includes(ts[i])){const op=ts[i++];v+=op+f(d);}return v;};
 const powers=group(atom,['^']),mul=group(powers,['*','/']),add=group(mul,['+','-']),expr=group(add,['=','<>','>','<','>=','<=']);
 const value=expr(0);check(i===ts.length,'Unexpected trailing formula tokens.');return `=${value}`;
}

export class WorkbookPlan {
 title=null; ids=[]; ops=new Map(); row=5; buffer=''; size=0; lines=[]; ended=false;
 push(chunk){check(!this.ended&&typeof chunk==='string','Stream is closed.');this.size+=chunk.length;check(this.size<=36_000,'Program exceeds the 36 KB limit.');this.buffer+=chunk;const parts=this.buffer.split('\n');this.buffer=parts.pop();return parts.flatMap(line=>this.statement(line));}
 statement(source){
  const line=source.trim();if(!line)return [];check(line.length<=14_000,'Statement too long.');
  if(!this.title){const m=line.match(rootRE);check(m,'Start with root = Dashboard("Title", [id1,id2]).');const title=JSON.parse(m[1]),ids=m[2].split(',').map(x=>x.trim());check(text(title,70)&&ids.length<=20&&ids.every(idOK)&&new Set(ids).size===ids.length,'Invalid title or dashboard identifiers.');const result=parse(line,catalog,'Dashboard');check(result.root?.typeName==='Dashboard'&&result.root.props.title===title,'Invalid OpenUI dashboard root.');this.title=title;this.ids=ids;this.lines.push(line);return [];}
  const m=line.match(lineRE);check(m,'Use one complete OpenUI component per line.');const [,id,name,args]=m;
  check(id===this.ids[this.ops.size]&&idOK(id),'Components must appear once and in dashboard order.');
  check(Object.hasOwn(components,name)&&name!=='Dashboard','Unknown worksheet component.');
  let literals;try{literals=JSON.parse(`[${args}]`);}catch{throw Error('Use JSON literals as component arguments.');}
  check(literals.length===components[name].length,'Wrong number of component arguments.');
  // Parse the component with the upstream engine. Its positional props, not regex captures,
  // are the data used by the worksheet renderer.
  const parsed=parse(`root = ${name}(${args})`,catalog,name);
  check(parsed.root?.typeName===name&&!parsed.meta.incomplete&&!parsed.meta.errors.length&&!parsed.meta.unresolved.length&&!parsed.root.partial,'OpenUI parser could not accept this component.');
  const op=this.make(name,id,parsed.root.props);this.ops.set(id,op);this.lines.push(line);return [op];
 }
 make(name,id,p){
  let op={id,row:this.row,label:p.label??p.text},n=1;
  check(text(op.label,name==='Note'?320:100),'A component label is missing or too long.');
  switch(name){
   case 'Heading': case 'Note': op={...op,kind:name.toLowerCase(),text:p.text};break;
   case 'NumberInput': case 'Slider': {
    const {value,min,max,format}=p,step=name==='Slider'?p.step:undefined;
    check([value,min,max].every(num)&&min<max&&value>=min&&value<=max&&fmt(format),'Number input bounds or format are invalid.');
    if(step!==undefined)check(num(step)&&step>0&&step<=max-min&&Math.abs((value-min)/step-Math.round((value-min)/step))<1e-7,'Slider value must align with its step.');
    op={...op,kind:name==='Slider'?'slider':'number',value,min,max,step,format};break;
   }
   case 'TextInput': check(p.value===''||text(p.value,120),'Invalid text input.');op={...op,kind:'input',value:p.value};break;
   case 'Dropdown': {
    check(Array.isArray(p.options)&&p.options.length>=2&&p.options.length<=12&&new Set(p.options).size===p.options.length&&p.options.every(v=>text(v,36)&&!/[,;\u2028\u2029]/.test(v)&&!/^\s*[-=+@]/.test(v))&&p.options.join(',').length<245&&p.options.includes(p.value),'Invalid dropdown values.');
    op={...op,kind:'dropdown',options:p.options,value:p.value};break;
   }
   case 'Metric': check(fmt(p.format),'Invalid metric format.');op={...op,kind:'metric',format:p.format,formula:formula(p.expression,this.ops)};break;
   case 'Table': {
    const {headers,rows}=p;check(Array.isArray(headers)&&headers.length>=2&&headers.length<=7&&headers.every(v=>text(v,42))&&new Set(headers.map(s=>s.trim().toLowerCase())).size===headers.length,'Invalid table headers.');
    check(Array.isArray(rows)&&rows.length>0&&rows.length<=100&&rows.every(r=>Array.isArray(r)&&r.length===headers.length),'Invalid table shape.');
    const values=rows.map((r,i)=>r.map((v,j)=>{if(v===null||v===''||text(v,160)||num(v)||typeof v==='boolean')return v;if(v&&Object.keys(v).length===1&&Object.hasOwn(v,'formula'))return {formula:formula(v.formula,this.ops,this.row+2+i,j)};throw Error('Unsupported table cell.');}));
    op={...op,kind:'table',headers,rows:values};n=3+values.length;break;
   }
   case 'Chart': {
    const source=this.ops.get(p.source);check(source?.kind==='table'&&['line','column','bar'].includes(p.type),'Charts need an earlier table and a supported chart style.');
    check(source.rows.every(r=>typeof r[0]==='string'&&r.slice(1).some(v=>num(v)||v?.formula)),'Chart needs text categories and numeric series.');op={...op,kind:'chart',source,type:p.type};n=15;break;
   }
   case 'Button': check(p.action==='reset','Only Reset Inputs is supported.');op={...op,kind:'action',action:'reset'};break;
  }
  check(this.row+n<2300,'Dashboard is too large.');this.row+=n;return op;
 }
 end(){check(!this.ended,'Stream is closed.');this.ended=true;const delta=this.statement(this.buffer);check(this.title&&this.ops.size===this.ids.length,'Stream ended with missing components.');const n=parse(this.lines.join('\n'),catalog,'Dashboard');check(n.root?.props.blocks?.length===this.ids.length&&!n.meta.incomplete&&!n.meta.errors.length&&!n.meta.unresolved.length&&!n.root.partial,'OpenUI tree did not resolve.');return delta;}
}

export async function renderStream(source,surface,{signal,onOp,onText}={}){
 const plan=new WorkbookPlan();let opened=false;
 const flush=async ops=>{if(plan.title&&!opened){signal?.throwIfAborted();await surface.open(plan.title);opened=true;}for(const op of ops){signal?.throwIfAborted();await surface.write(op);onOp?.(op);}};
 for await(const chunk of source){signal?.throwIfAborted();onText?.(chunk);for(const part of chunk.match(/[^\n]*\n|[^\n]+$/g)??[]){signal?.throwIfAborted();await flush(plan.push(part));}}
 signal?.throwIfAborted();await flush(plan.end());signal?.throwIfAborted();await surface.finish();return plan;
}
