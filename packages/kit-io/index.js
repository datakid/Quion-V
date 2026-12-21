const enc=new TextEncoder,dec=new TextDecoder('utf-8',{fatal:true,ignoreBOM:true})
const requireValid=(ok,msg='Invalid or unsupported project')=>{if(!ok)throw Error(msg)}
const cap=8*1024*1024
export function crc(data){let x=-1;for(const b of data){x^=b;for(let j=0;j<8;j++)x=(x>>>1)^((x&1)?0xedb88320:0)}return (~x)>>>0}
function header(...values){const bytes=new Uint8Array(values.flatMap(v=>Array.isArray(v)?[v[0]&255,v[0]>>>8]:[v&255,v>>>8,v>>>16,v>>>24]));return bytes}
export function pack(project){
 validate(project)
 const files=new Map
 const queries=project.queries.map(({code,data,...q})=>{const path='queries/'+q.id+(data?'.json':'.m');files.set(path,data?JSON.stringify(data):code);return {...q,path}})
 files.set('manifest.json',JSON.stringify({...project,queries,format:'quion-preview',app:'m',schemaVersion:1,engineVersion:'0.1'},null,2))
 return zipFiles(files)
}
export function zipFiles(files,limit=cap){
 const body=[],directory=[];let offset=0,size=0
 for(const [name,text] of files){const n=enc.encode(name),b=text instanceof Uint8Array?text:enc.encode(text),base=[[20],[0],[0],[0],[33],crc(b),b.length,b.length,[n.length],[0]],local=header(0x04034b50,...base),central=header(0x02014b50,[20],...base,[0],[0],[0],0,offset);body.push(local,n,b);directory.push(central,n);offset+=local.length+n.length+b.length;size+=central.length+n.length}
 const zip=new Blob([...body,...directory,header(0x06054b50,[0],[0],[files.size],[files.size],size,offset,[0])],{type:'application/zip'});requireValid(zip.size<=limit,limit===cap?'Project exceeds 8 MiB':'Source bundle too large');return zip
}
export async function entries(file){
 requireValid(file.size<=cap,'File exceeds 8 MiB');const b=new Uint8Array(await file.arrayBuffer()),v=new DataView(b.buffer),short=i=>v.getUint16(i,true),long=i=>v.getUint32(i,true),end=b.length-22
 requireValid(end>0&&long(end)===0x06054b50,'Only Quion M preview archives can be opened here')
 const files=new Map;let p=0,d=long(end+16)
 requireValid(long(end+4)===0&&short(end+8)===short(end+10)&&short(end+20)===0&&d+long(end+12)===end)
 for(let i=0;i<short(end+10);i++){
  requireValid(i<=100&&long(p)===0x04034b50&&long(d)===0x02014b50&&long(d+42)===p&&long(p+6)===0&&short(p+28)===0)
  const len=short(p+26),name=dec.decode(b.slice(p+30,p+30+len)),start=p+30+len,bytes=b.subarray(start,start+long(p+18))
  requireValid(/^(?:[A-Za-z0-9_-]+\/)*[A-Za-z0-9_-]+\.[A-Za-z0-9]+$/.test(name)&&long(d+8)===0&&long(d+30)===0&&long(d+20)===bytes.length&&long(d+24)===bytes.length&&!files.has(name)&&name===dec.decode(b.slice(d+46,d+46+len))&&short(d+28)===len&&bytes.length===long(p+22)&&long(p+18)===bytes.length&&crc(bytes)===long(p+14)&&long(d+16)===long(p+14))
  files.set(name,dec.decode(bytes));p=start+bytes.length;d+=46+len
 }
 requireValid(p===long(end+16)&&d===end)
 return files
}
export async function unpack(file){
 const files=await entries(file)
 const m=JSON.parse(files.get('manifest.json'));requireValid(m.format==='quion-preview'&&m.schemaVersion===1&&m.app==='m'&&m.engineVersion==='0.1'&&m.queries.length+1===files.size)
 m.queries=m.queries.map(({path,...q})=>{requireValid(files.has(path)&&['.m','.json'].some(ext=>path==='queries/'+q.id+ext));return path.endsWith('.m')?{...q,code:files.get(path)}:{...q,data:JSON.parse(files.get(path))}})
 validate(m);return m
}
export function validate(p){const ids=new Set,names=new Set;requireValid(typeof p.name==='string'&&typeof p.id==='string'&&Array.isArray(p.queries)&&p.queries.length<=100)
 for(const q of p.queries){requireValid(typeof q.id==='string'&&/^[a-z0-9-]+$/i.test(q.id)&&!ids.has(q.id)&&typeof q.name==='string'&&q.name.trim()&&!names.has(q.name)&&['Queries','Sources','Parameters'].includes(q.group));ids.add(q.id);names.add(q.name);if(q.data){requireValid(q.code===undefined);validateTable(q.data)}else requireValid(typeof q.code==='string')}
 requireValid(ids.has(p.active))
}
function validateTable({columns,rows}){requireValid(Array.isArray(columns)&&columns.length>0&&columns.length<=100&&columns.every(c=>typeof c==='string'&&c.trim())&&new Set(columns).size===columns.length&&Array.isArray(rows)&&rows.length<=50000&&rows.every(r=>Array.isArray(r)&&r.length===columns.length&&r.every(x=>x===null||['string','boolean','number'].includes(typeof x))),'Expected unique headers and rectangular scalar rows (max 50,000 × 100)')}
export function delimited(s,sep=','){
 const rows=[];let row=[],x='',quoted=false,closed=false
 for(let i=0;i<s.length;i++){const c=s[i];if(quoted){if(c==='"'){if(s[i+1]==='"'){x+=c;i++}else{quoted=false;closed=true}}else x+=c;continue}
 if(c===sep||c==='\n'||c==='\r'){row.push(x);x='';closed=false;if(c!==sep){rows.push(row);row=[];if(c==='\r'&&s[i+1]==='\n')i++}}
 else if(c==='"'&&!x&&!closed)quoted=true;else{requireValid(!closed&&c!=='"','Malformed quoted field');x+=c}}
 requireValid(!quoted,'Unclosed quote');if(row.length||x||closed)rows.push([...row,x]);const data={columns:rows.shift(),rows};validateTable(data);return data
}
export async function readSource(file){requireValid(file.size<=cap,'File exceeds 8 MiB');const s=dec.decode(await file.arrayBuffer()).replace(/^\uFEFF/,'');if(/\.(pq|m)$/i.test(file.name))return {code:s};if(/\.json$/i.test(file.name)){const a=JSON.parse(s);requireValid(Array.isArray(a)&&a.length&&a.every(x=>x&&typeof x==='object'&&!Array.isArray(x)),'Expected an array of records');const columns=[...new Set(a.flatMap(Object.keys))],data={columns,rows:a.map(r=>columns.map(c=>Object.hasOwn(r,c)?r[c]:null))};validateTable(data);return {data}}
 requireValid(/\.(csv|tsv)$/i.test(file.name),'Unsupported format');return {data:delimited(s,/\.tsv$/i.test(file.name)?'\t':',')}}
export function download(name,data){const a=document.createElement('a');a.href=URL.createObjectURL(data instanceof Blob?data:new Blob([data]));a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)}
