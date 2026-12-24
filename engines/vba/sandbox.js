import {analyze} from './analyze.js'
import {empty,normalize,address,VirtualBook} from './workbook.js'
const val=(type,value)=>({type,value}),num=n=>val('Double',n),str=s=>val('String',s)
const defaults=new Map([['variant',empty],['long',val('Long',0)],['integer',val('Integer',0)],['double',num(0)],['boolean',val('Boolean',false)],['string',str('')]])
const fault=number=>{throw Object.assign(Error('VBA error '+number),{number})}
function cast(kind,v){
 if(kind==='variant'||kind===v.type.toLowerCase())return v
 if(!['double','integer','long'].includes(kind)||typeof v.value!=='number'||v.type==='Error')fault(13)
 if(kind!=='double'&&!Number.isInteger(v.value))throw Error('Unsupported fractional conversion')
 const max=kind==='integer'?32768:kind==='long'?2147483648:Infinity
 if(v.value>=max||v.value< -max)fault(6)
 return val(defaults.get(kind).type,v.value)
}
function compile(modules,id,a=analyze(modules)){
 const p=a.procs.find(d=>d.id===id)
 if(!p)throw Error('Select a procedure')
 const m=modules[p.mi],rows=a.rows[p.mi],code=[],slots=new Map,stack=[];let units=0
 const bad=(r,x)=>{throw Error(`Unsupported ${x?.text||m.visible[r.line].trim()||'syntax'} at ${modules[r.mi].name}:${r.line+1}:${(x?.col||0)+1}–${(x?.col||0)+(x?.text.length||m.visible[r.line].length)}`)}
 if(m.kind!=='Standard'||!p.end||!/^\s*(public |private )?sub\s+\w+\s*\(\s*\)\s*$/i.test(m.visible[p.line]))bad(rows[p.line])
 if(rows[p.end].t.map(x=>x.k).join(' ')!=='end sub')bad(rows[p.end])
 for(const r of rows)if(r.t[0]?.k==='#'||r.t.some(x=>x.k==='declare')||r.t[0]?.k==='option'&&r.t[1]?.k!=='explicit')bad(r)
 function fieldsFor(type,r){
  const matches=modules.map((m,i)=>m.kind==='Class'&&m.name.toLowerCase()===type.k?i:-1).filter(i=>i>=0)
  if(matches.length!==1)bad(r,type)
  const fields=new Map
  for(const row of a.rows[matches[0]]){
   const t=row.t;if(!t.length||t.map(x=>x.k).join(' ')==='option explicit')continue
   if(t.length!==4||t[0].k!=='public'||t[1].type!=='id'||t[2].k!=='as'||!defaults.has(t[3].k)||fields.has(t[1].k)||++units>8192)bad(row,t[0])
   fields.set(t[1].k,{kind:t[3].k,values:[defaults.get(t[3].k)]})
  }
  return fields
 }
 for(const r of rows.slice(p.line+1,p.end)){
  const t=r.t;if(!t.length)continue
  let i=0;const peek=()=>t[i]?.k,take=k=>peek()===k?(i++,true):false,need=k=>{if(!take(k))bad(r,t[i])},next=()=>t[i++]||bad(r),literal=()=>{const x=next();if(x.type!=='string')bad(r,x);return x.text.slice(1,-1).replaceAll('""','"')}
  const span={mi:p.mi,line:r.line+1,col:t[0].col+1,end:t.at(-1).col+t.at(-1).text.length},emit=(op,data={})=>code.push({op,span,...data})
  function location(){
   const x=next(),slot=slots.get(x.k);if(!slot||slot.id!==x.def)bad(r,x)
   let index;if(slot.array){need('(');index=expr();need(')')}
   let field;if(slot.fields){need('.');const f=next();if(!slot.fields.has(f.k))bad(r,f);field=f.k}
   return {op:'local',name:x.k,index,field}
  }
  function cell(){let sheet,ref,row,col
   if(take('worksheets')){need('(');sheet=literal();need(')');need('.')}
   if(take('range')){need('(');const arg=t[i];try{ref=normalize(literal())}catch{bad(r,arg)}}else{need('cells');need('(');row=expr();need(',');col=expr()}
   need(')');need('.');need('value');return {op:'cell',sheet,row,col,ref}
  }
  const isCell=()=>['worksheets','range','cells'].includes(peek())
  function atom(){const x=t[i];if(!x)bad(r)
   if(take('(')){const e=expr();need(')');return e}
   if(x.type==='string')return str(literal())
   if(x.type==='number'){i++;if(!Number.isFinite(+x.k))bad(r,x);return num(+x.k)}
   if(take('true')||take('false'))return val('Boolean',x.k==='true')
   if(take('null'))return val('Null',null)
   if(take('empty'))return empty
   if(take('cverr')){need('(');const n=next();if(!/^\d{1,5}$/.test(n.k))bad(r,n);need(')');return val('Error',+n.k)}
   if(take('err')){need('.');need('number');return {op:'err'}}
   if(isCell())return cell()
   const e=location();if(slots.get(e.name).collection){need('.');need('count');e.op='count'}return e
  }
  function expr(min=1){let left=atom();while(true){const prec=['*','/'].includes(peek())?4:['+','-'].includes(peek())?3:peek()==='&'?2:['=','<>','<','>','<=','>='].includes(peek())?1:0;if(prec<min)return left;left={op:next().k,left,right:expr(prec+1)}}}
  if(take('dim')){
   const x=next();if(x.type!=='id'||slots.has(x.k)||x.def==null||['range','cells','worksheets','err','debug','cverr'].includes(x.k))bad(r,x)
   let array=false,lo=0,hi=0,kind='variant',collection=false,fields
   if(take('(')){array=true;hi=+next().k;if(take('to')){lo=hi;hi=+next().k}need(')');if(!Number.isInteger(lo)||!Number.isInteger(hi)||lo>hi||hi>4096)bad(r,x)}
   if(take('as')){if(take('new')){if(array)bad(r,x);if(take('collection'))collection=true;else fields=fieldsFor(next(),r)}else kind=next().k}
   if(!defaults.has(kind)||(units+=hi-lo+1)>8192)bad(r,x)
   slots.set(x.k,{id:x.def,kind,array,lo,collection,fields,values:collection?[]:Array(hi-lo+1).fill(defaults.get(kind))});emit('dim')
  }else if(take('debug')){need('.');need('print');emit('print',{value:expr()})}
  else if(take('on')){need('error');const resume=take('resume');if(resume)need('next');else{need('goto');need('0')}emit('handler',{resume})}
  else if(take('for')){const dest=location();if(dest.index||!['integer','long'].includes(slots.get(dest.name).kind))bad(r);need('=');const start=expr();need('to');const limit=expr();stack.push(code.length);emit('for',{dest,start,limit})}
  else if(take('next')){const begin=stack.pop();if(typeof begin!=='number')bad(r);if(peek())need(code[begin].dest.name);code[begin].end=code.length;emit('next',{begin})}
  else if(take('if')){const value=expr();need('then');emit('if',{value});stack.push({test:code.length-1,exits:[]})}
  else if(peek()==='elseif'||peek()==='else'){const block=stack.at(-1),word=next().k;if(typeof block!=='object'||block.test==null)bad(r,t[0]);emit('jump');block.exits.push(code.length-1);code[block.test].else=code.length;if(word==='else')block.test=null;else{const value=expr();need('then');emit('if',{value});block.test=code.length-1}}
  else if(peek()==='end'&&t[1]?.k==='if'){i+=2;const block=stack.pop();if(typeof block!=='object')bad(r,t[0]);if(block.test!=null)code[block.test].else=code.length;for(const j of block.exits)code[j].to=code.length}
  else if(slots.get(peek())?.collection){const dest=location();need('.');need('add');emit('add',{dest,value:expr()})}
  else{const dest=isCell()?cell():location();need('=');emit('assign',{dest,value:expr()})}
  if(i!==t.length)bad(r,t[i])
 }
 if(stack.length)bad(rows[p.end]);return {code,slots,p}
}
export function preflight({modules,id}){
 const a=analyze(modules),p=a.procs.find(d=>d.id===id)
 if(!p)throw Error('Select a procedure')
 const signatures=new Map([['worksheets','Literal sheet name'],['range','Single literal A1 address'],['cells','One-based row and column'],['value','Single cell, no recalculation'],['print','Debug output only'],['count','Collection size'],['add','Append one value'],['number','Current error number']])
 let refusal=null
 try{compile(modules,id,a)}catch(e){refusal=e.message}
 const members=[]
 for(const r of a.rows[p.mi].slice(p.line+1,p.end??p.line+1)){
  r.t.forEach((x,i)=>{
   if(r.t[i-1]?.k!=='.'&&!['worksheets','range','cells','rows','columns','activeworkbook','activesheet','thisworkbook','worksheetfunction'].includes(x.k))return
   members.push({mi:p.mi,line:r.line,col:x.col,label:x.text,signature:signatures.get(x.k)??(refusal?'Unverified':'Local field'),source:modules[p.mi].visible[r.line].trim()})
  })
 }
 return {entry:modules[p.mi].name+'.'+p.label,members,refusal}
}
export function simulate({modules,id,snapshot,pauseAt}){
 const {code,slots,p}=compile(modules,id),book=new VirtualBook(snapshot),output=[]
 let pc=0,steps=0,used=0,err=0,resume=false
 function account(v){used+=32+(typeof v.value==='string'?v.value.length*2:0);if(used>1048576)throw Error('Memory budget');return v}
 function local(e,v){const slot=slots.get(e.name),s=e.field?slot.fields.get(e.field):slot,index=e.index?read(e.index).value:0;if(!Number.isInteger(index))fault(13);const j=e.index?index-s.lo:0;if(!Number.isInteger(j)||j<0||j>=s.values.length)fault(9);if(v)s.values[j]=cast(s.kind,v);return s.values[j]}
 function cell(e,v){return book.cell(e.sheet,e.ref??address(read(e.row).value,read(e.col).value),v,code[pc].span)}
 function truth(v){if(v.type==='Null'||v.type==='Empty')return false;if(typeof v.value!=='number'&&typeof v.value!=='boolean'||v.type==='Error')fault(13);return !!v.value}
 function compare(op,a,b){const blank=(v,o)=>v.type==='Empty'?typeof o.value==='string'?'':typeof o.value==='boolean'?false:0:v.value,x=blank(a,b),y=blank(b,a);if(typeof x!==typeof y||typeof x!=='number'&&op!=='='&&op!=='<>')throw Error('Unsupported comparison');return val('Boolean',op==='='?x===y:op==='<>'?x!==y:op==='<'?x<y:op==='>'?x>y:op==='<='?x<=y:x>=y)}
 function read(e){
  if(e.type)return e
  if(e.op==='err')return num(err)
  if(e.op==='local')return local(e)
  if(e.op==='cell')return cell(e)
  if(e.op==='count')return num(slots.get(e.name).values.length)
  const a=read(e.left),b=read(e.right);if(a.type==='Null'||b.type==='Null')return val('Null',null)
  if(a.type==='Error'||b.type==='Error')fault(13)
  if(['=','<>','<','>','<=','>='].includes(e.op))return compare(e.op,a,b)
  const x=a.value,y=b.value;if(e.op==='&')return account(str(String(x??'')+String(y??'')))
  if(typeof x!=='number'||typeof y!=='number')fault(13)
  if(e.op==='/'&&!y)fault(11)
  const n=e.op==='+'?x+y:e.op==='-'?x-y:e.op==='*'?x*y:x/y;if(!Number.isFinite(n))fault(6);return num(n)
 }
 while(pc<code.length){const c=code[pc];if(steps===pauseAt)return {status:'Paused',span:c.span,frame:p.label,steps,locals:Object.fromEntries([...slots].map(([k,s])=>[k,s.fields?Object.fromEntries(s.fields):s])),err,output}
  try{
   if(++steps>10000)throw Error('Step budget')
   if(c.op==='handler'){resume=c.resume;err=0}
   if(c.op==='assign')(c.dest.op==='cell'?cell:local)(c.dest,account(read(c.value)))
   if(c.op==='if'&&!truth(read(c.value)))pc=c.else-1
   if(c.op==='jump')pc=c.to-1
   if(c.op==='add')slots.get(c.dest.name).values.push(account(read(c.value)))
   if(c.op==='print')output.push(account(read(c.value)))
   if(c.op==='for'){const start=read(c.start);c.max=read(c.limit).value;if(!Number.isInteger(c.max))throw Error('Unsupported For limit');if(local(c.dest,start).value>c.max)pc=c.end}
   if(c.op==='next'){const f=code[c.begin];if(local(f.dest,num(local(f.dest).value+1)).value<=f.max)pc=c.begin}
  }catch(e){if(resume&&e.number&&!['for','next','if'].includes(c.op))err=e.number;else throw Error(`${e.message} at ${p.label}:${c.span.line}:${c.span.col}–${c.span.end}`)}
  pc++
 }
 return {status:'Complete',steps,output,err,diff:book.diff(),history:book.history}
}
