// Offline example exporter; NOT the Office.js add-in or a native-host test.
import {spawnSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {WorkbookPlan} from '../src/plan.js';
import {samples} from '../src/samples.js';
const [name='forecast',file='Sheet-Studio-Example.xlsx']=process.argv.slice(2);
if(!Object.hasOwn(samples,name))throw Error('Use forecast, inventory or budget.');
const p=new WorkbookPlan();p.push(samples[name]);p.end();
const r=spawnSync(process.env.PYTHON??'python3',[fileURLToPath(new URL('sample.py',import.meta.url)),file],{input:JSON.stringify({title:p.title,ops:[...p.ops.values()]}),stdio:['pipe','inherit','inherit']});
if(r.status!==0)throw r.error??Error(`Sample exporter exited ${r.status}`);
