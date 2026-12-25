import {analyze} from './analyze.js'
import {empty,normalize,address,VirtualBook} from './workbook.js'
const val=(type,value)=>({type,value}),num=n=>val('Double',n),str=s=>val('String',s)
const defaults=new Map([['variant',empty],['long',val('Long',0)],['integer',val('Integer',0)],['double',num(0)],['boolean',val('Boolean',false)],['string',str('')]])
const fault=number=>{throw Object.assign(Error('VBA error '+number),{number})}
function text(v){
 if(v.type==='Date'||v.type==='Error')throw Error('Unsupported '+v.type+' to text')
 if(v.value==null)return ''
 if(typeof v.value==='boolean')return v.value?'True':'False'
 if(typeof v.value!=='number')return String(v.value)
 const size=Math.abs(v.value);if(size&&(size>=1e15||size<1e-4))throw Error('Unsupported number formatting')
 return String(Number(v.value.toPrecision(15)))
}
function cast(kind,v){
 if(kind==='variant'||kind===v.type.toLowerCase())return v
 if(v.type==='Null')fault(94)
 if(v.type==='Error')fault(13)
 if(v.type==='Date')throw Error('Unsupported Date conversion')
 if(kind==='string')return str(text(v))
 if(kind==='boolean'){if(v.type==='Empty')return val('Boolean',false);if(typeof v.value==='number')return val('Boolean',v.value!==0);throw Error('Unsupported Boolean conversion')}
 let n=v.type==='Empty'?0:typeof v.value==='boolean'?v.value?-1:0:v.value
 if(typeof n==='string'){if(/^-?\d+$/.test(n))n=Number(n);else if(n.trim()&&!Number.isNaN(Number(n.replaceAll(',',''))))throw Error('Unsupported numeric string conversion');else fault(13)}
 if(kind!=='double'){n=bank(n)||0;const max=kind==='integer'?32768:2147483648;if(n>=max||n< -max)fault(6)}
 return val(defaults.get(kind).type,n)
}
const functions={len:[1,1],ucase:[1,1],lcase:[1,1],trim:[1,1],left:[2,2],right:[2,2],mid:[2,3],cstr:[1,1],clng:[1,1],cint:[1,1],cdbl:[1,1],round:[1,1],sqr:[1,1],iif:[3,3],isempty:[1,1],isnumeric:[1,1],instr:[2,3],replace:[3,3],val:[1,1],strcomp:[2,2],format:[2,2],chr:[1,1],asc:[1,1],space:[1,1],strreverse:[1,1],abs:[1,1],int:[1,1],fix:[1,1]}
const constants={vbcrlf:'\r\n',vbnewline:'\r\n',vblf:'\n',vbtab:'\t',vbnullstring:''}
const numbers=v=>v.filter(x=>typeof x.value==='number').map(x=>x.value)
const aggregates={sum:v=>numbers(v).reduce((a,b)=>a+b,0),min:v=>numbers(v).length?Math.min(...numbers(v)):0,max:v=>numbers(v).length?Math.max(...numbers(v)):0,count:v=>numbers(v).length,average:v=>{const n=numbers(v);if(!n.length)throw Error('Unsupported Average of no numbers');return n.reduce((a,b)=>a+b,0)/n.length},counta:v=>v.filter(x=>x.type!=='Empty').length}
const bank=x=>x%1&&Math.abs(x%1)===.5?2*Math.round(x/2):Math.round(x)
const numeric={round:bank,cdbl:x=>x,cint:x=>{const n=bank(x);if(n<-32768||n>32767)throw Error('Unsupported CInt range');return n},sqr:x=>{if(x<0)throw Error('Unsupported Sqr of negative');return Math.sqrt(x)},abs:Math.abs,int:Math.floor,fix:Math.trunc,clng:x=>{const n=x%1&&Math.abs(x%1)===.5?2*Math.round(x/2):Math.round(x);if(Math.abs(n)>2147483647)throw Error('Unsupported CLng range');return n}}
function block(text){
 const [from,to=from,extra]=String(text).split(':').map(normalize);if(extra)throw Error('Invalid Range '+text)
 const at=a=>{const [,c,n]=/([A-Z]+)(\d+)/.exec(a);return [+n,[...c].reduce((v,x)=>26*v+x.charCodeAt(0)-64,0)]},[y1,x1]=at(from),[y2,x2]=at(to),h=Math.abs(y2-y1)+1,w=Math.abs(x2-x1)+1
 if(h*w>10000)throw Error('Range over 10000 cells')
 return h*w>1?{ref:from,shape:h+'x'+w,refs:Array.from({length:h*w},(_,k)=>address(Math.min(y1,y2)+Math.floor(k/w),Math.min(x1,x2)+k%w))}:{ref:from}
}
function declarations(t){
 const out=[[]];let depth=0
 for(const x of t.slice(1)){if(x.k==='(')depth++;if(x.k===')')depth--;if(x.k===','&&!depth)out.push([]);else out.at(-1).push(x)}
 return out.map(part=>[{...t[0],k:'dim',text:'Dim'},...part])
}
function compile(modules,id,a=analyze(modules),graph=new Map){
 if(graph.has(id))return graph.get(id)
 const p=a.procs.find(d=>d.id===id)
 if(!p)throw Error('Select a procedure')
 const m=modules[p.mi],rows=a.rows[p.mi],code=[],slots=new Map,stack=[];let units=0
 const bad=(r,x)=>{throw Error(`Unsupported ${x?.text||m.visible[r.line].trim()||'syntax'} at ${modules[r.mi].name}:${r.line+1}:${(x?.col||0)+1}–${(x?.col||0)+(x?.text.length||m.visible[r.line].length)}`)}
 const h=rows[p.line].t,params=[];let j=['public','private'].includes(h[0]?.k)?1:0,ret='variant'
 const eat=k=>h[j]?.k===k&&!!++j,want=k=>{if(!eat(k))bad(rows[p.line])},type=()=>{const k=h[j++]?.k;if(!defaults.has(k))bad(rows[p.line]);return k}
 if(m.kind!=='Standard'||!p.end||!['sub','function'].includes(p.kind))bad(rows[p.line])
 want(p.kind);j++
 if(eat('('))if(!eat(')')){do{const optional=eat('optional'),byRef=!eat('byval');if(byRef)eat('byref');const x=h[j++];if(x?.type!=='id'||x.def==null||slots.has(x.k))bad(rows[p.line]);const array=eat('(');if(array){want(')');if(!byRef||optional)bad(rows[p.line])}let kind='variant';if(eat('as')){const object={worksheet:'sheet',range:'range'}[h[j]?.k];if(object){if(array||optional)bad(rows[p.line]);kind=object;j++}else kind=type()}let fallback=null;if(optional){if(eat('=')){const d=h[j++];fallback=d?.k==='true'||d?.k==='false'?val('Boolean',d.k==='true'):/^\d+(\.\d+)?$/.test(d?.text)?num(+d.text):d?.text?.startsWith('"')?str(d.text.slice(1,-1).replaceAll('""','"')):bad(rows[p.line])}else if(kind!=='variant')fallback=defaults.get(kind);else bad(rows[p.line])}params.push({name:x.k,byRef,kind,fallback,array});slots.set(x.k,{id:x.def,kind,array,dynamic:array,lo:0,values:array?[]:[defaults.get(kind)]})}while(eat(','));want(')')}
 if(p.kind==='function'){if(eat('as'))ret=type();if(slots.has(p.k))bad(rows[p.line]);slots.set(p.k,{id:p.id,kind:ret,lo:0,values:[defaults.get(ret)]})}
 if(j!==h.length||!graph.size&&(p.kind!=='sub'||params.length))bad(rows[p.line])
 if(rows[p.end].t.map(x=>x.k).join(' ')!=='end '+p.kind)bad(rows[p.end])
 const unit={p,code,slots,params};graph.set(id,unit)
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
 const statements=[];let joined=[],first=null
 for(const r of rows.slice(p.line+1,p.end)){
  const tail=/(^|\s)_\s*$/.test(m.visible[r.line]),cont=tail&&r.t.at(-1)?.k==='_'
  if(tail&&r.tokens.at(-1)?.type==='comment'||!r.t.length&&joined.length)bad(r)
  if(!r.t.length)continue
  first??=r;joined.push(...r.t.slice(0,cont?-1:r.t.length).map(x=>({...x,line:r.line})))
  if(cont)continue
  let part=[],n=0
  for(const x of [...joined,null]){
   if(x&&(x.k!==':'||joined[joined.indexOf(x)+1]?.k==='=')){part.push(x);continue}
   if(x&&part.at(-1)?.k==='then')bad(first,x)
   if(x&&!n&&part.length===1&&part[0].type==='id'){statements.push({mi:p.mi,line:part[0].line,t:[{...part[0],k:'label',name:part[0].k}]});n++;part=[];continue}
   if(!part.length)continue
   if(n++&&part[0].k==='dim')bad(first,part[0])
   const then=part.findIndex(y=>y.k==='then'),add=t=>statements.push({mi:p.mi,line:t[0].line,t})
   if(part[0].k==='if'&&then>0&&then<part.length-1){const rest=part.slice(then+1),e=rest.findIndex(y=>y.k==='else'),yes=e<0?rest:rest.slice(0,e),no=e<0?null:rest.slice(e+1),mark=(...k)=>k.map(v=>({...part[0],k:v,text:v}));if(x||n>1||rest.some(y=>y.k==='if')||!yes.length||no&&!no.length)bad(first,part[0]);add(part.slice(0,then+1));add(yes);if(no){add(mark('else'));add(no)}add(mark('end','if'))}else if(part[0].k==='dim'||part[0].k==='static')declarations(part).forEach(d=>statements.push({mi:p.mi,line:d[0].line,t:d,global:part[0].k==='static'}));else add(part)
   part=[]
  }
  joined=[];first=null
 }
 if(joined.length)bad(first)
 const withs=[],host=['worksheets','sheets','activesheet','thisworkbook','range','cells','font','interior']
 const spans=a.procs.filter(x=>x.mi===p.mi),used=new Set(statements.flatMap(x=>x.t.map(y=>y.k)))
 for(const r of [...rows].reverse()){const at=r.t.findIndex(x=>x.k==='const');if(at<0||at>1||spans.some(x=>r.line>=x.line&&r.line<=(x.end??x.line))||!r.t.some((x,j)=>r.t[j+1]?.k!=='.'&&x.type==='id'&&used.has(x.k)))continue;statements.unshift({mi:p.mi,line:r.line,t:r.t.slice(at).map(x=>({...x,line:r.line}))})}
 for(const r of [...rows].reverse()){if(!['dim','private','public'].includes(r.t[0]?.k)||r.t[1]?.type!=='id'||spans.some(x=>r.line>=x.line&&r.line<=(x.end??x.line)))continue;statements.unshift(...declarations(r.t.map(x=>({...x,line:r.line}))).filter(t=>used.has(t[1]?.k)).map(t=>({mi:p.mi,line:r.line,t,global:true})))}
 let member=null
 for(const r of rows){const k=r.t.map(x=>x.k),at=k[0]==='public'||k[0]==='private'?1:0
  if(k[at]==='enum'){member=-1;continue}if(member===null||!k.length)continue;if(k[0]==='end'&&k[1]==='enum'){member=null;continue}
  member=k[1]==='='?Number(r.t.slice(2).map(x=>x.text).join('')):member+1;if(!Number.isInteger(member))bad(r);if(used.has(k[0])&&!slots.has(k[0]))slots.set(k[0],{id:r.t[0].def,kind:'long',lo:0,values:[val('Long',member)],const:true})}
 const labels=new Map
 for(const r of statements){
  if(r.t[0].k==='label'){if(stack.length||labels.has(r.t[0].name))bad(r,r.t[0]);labels.set(r.t[0].name,code.length);continue}
  const t=r.t.flatMap((x,j)=>{const y=r.t[j-1];return x.k==='.'&&(!y||y.line!==x.line||y.col+y.text.length<x.col||y.k==='(')?[...(withs.at(-1)??bad(r,x)).map(z=>({...z,col:x.col,line:x.line})),x]:[x]});let multi=0
  if(t[0].k==='application'&&t[1]?.k==='.'&&['screenupdating','enableevents','displayalerts','calculation','statusbar','cutcopymode'].includes(t[2]?.k)&&t[3]?.k==='='&&t.length===5&&(['true','false'].includes(t[4].k)||/^xl[a-z]+$/.test(t[4].k)||t[4].text.startsWith('"')))continue
  if(t.length===1&&t[0].k==='doevents')continue
  if(t[0].k==='with'){const prefix=t.slice(1);if(!host.includes(prefix[0]?.k)&&slots.get(prefix[0]?.k)?.kind!=='sheet'||prefix.some(z=>z.type==='id'&&!host.includes(z.k)&&slots.get(z.k)?.kind!=='sheet'))bad(r,t[0]);withs.push(prefix);continue}
  if(t[0].k==='end'&&t[1]?.k==='with'&&t.length===2){if(!withs.pop())bad(r,t[0]);continue}
  let i=0;const peek=()=>t[i]?.k,take=k=>peek()===k?(i++,true):false,need=k=>{if(!take(k))bad(r,t[i])},next=()=>t[i++]||bad(r),literal=()=>{const x=next();if(x.type!=='string')bad(r,x);return x.text.slice(1,-1).replaceAll('""','"')}
  const span={mi:p.mi,line:r.line+1,col:t[0].col+1,end:t.findLast(x=>x.line===r.line).col+t.findLast(x=>x.line===r.line).text.length},emit=(op,data={})=>code.push({op,span,...data})
  const proc=x=>{const d=x?.type==='id'&&a.defs[x.def];return d&&['sub','function'].includes(d.kind)?d:null}
  const qualified=()=>{if(t[i+1]?.k!=='.'||slots.has(peek()))return null;const d=a.procs.find(x=>modules[x.mi].name.toLowerCase()===peek()&&x.label.toLowerCase()===t[i+2]?.k&&['sub','function'].includes(x.kind));if(d&&d.mi!==p.mi&&a.rows[d.mi][d.line].t[0].k==='private')bad(r,t[i+2]);return d}
  function sheetSource(){let sheet=null;const book=take('thisworkbook');if(book)need('.');if(take('worksheets')||take('sheets')){need('(');sheet=literal();need(')')}else if(book||!take('activesheet'))bad(r,t[0]);return sheet}
  function call(d,bare){
   const u=compile(modules,d.id,a,graph),args=[]
   const one=()=>{const forced=peek()==='(',param=u.params[args.length];if(!param)bad(r,t[i]);if(param.kind==='sheet'||param.kind==='range'){if(slots.get(peek())?.kind===param.kind&&(!t[i+1]||[',',')'].includes(t[i+1].k))){args.push({...param,object:next().k,ref:param.byRef&&!forced});return}if(forced)bad(r,t[0]);if(param.kind==='sheet')args.push({...param,sheetName:sheetSource()});else{if(!isCell())bad(r,t[i]);args.push({...param,range:cell(true)})}return}if(param.array){const x=next(),s=slots.get(x?.k);if(forced||!s?.array||s.kind!==param.kind)bad(r,t[0]);args.push({...param,array:x.k,name:param.name});return}const e=expr(),ref=param.byRef&&!forced&&e.op==='local'&&!slots.get(e.name).const;if(ref&&(e.field||slots.get(e.name).kind!==param.kind))bad(r,t[i-1]);args.push({e,ref,...param})}
   if(bare){if(peek())do one();while(take(','))}else if(take('('))if(!take(')')){do one();while(take(','));need(')')}
   while(args.length<u.params.length&&u.params[args.length].fallback)args.push({...u.params[args.length],e:u.params[args.length].fallback,ref:false})
   if(args.length!==u.params.length)bad(r,t[0])
   return {op:'call',u,args}
  }
  const shift=()=>{if(peek()!=='.'||t[i+1]?.k!=='offset')return null;i+=2;need('(');const down=expr();need(',');const across=expr();need(')');return [down,across]}
  const isDict=()=>slots.get(peek())?.kind==='dict'
  function entry(){const name=next().k;if(take('('))return keyed(name);need('.');const word=next()?.k;if(word==='count')return {op:'dictcount',name};if(word!=='item'&&word!=='exists')bad(r,t[i-1]);need('(');const node=keyed(name);return word==='exists'?{...node,op:'exists'}:node}
  function keyed(name){const key=expr();need(')');return {op:'entry',name,key}}
  const isMember=()=>slots.get(peek())?.kind==='range'
  function member(){const name=next().k,offset=shift();need('.');if(['row','column','address'].includes(peek()))return {op:'meta',name,offset,what:next().k};need('value');return {op:'member',name,offset}}
  function location(){
   const x=next(),slot=slots.get(x.k);if(!slot||slot.id!==x.def)bad(r,x)
   let index;if(slot.array){need('(');index=expr();need(')')}
   let field;if(slot.fields){need('.');const f=next();if(!slot.fields.has(f.k))bad(r,f);field=f.k}
   return {op:'local',name:x.k,index,field}
  }
  function cell(bare){let sheet,ref,row,col
   let sheetVar;const book=take('thisworkbook');if(book)need('.')
   if(take('worksheets')||take('sheets')){need('(');sheet=literal();need(')');need('.')}else if(book)bad(r,t[0]);else if(take('activesheet'))need('.');else if(slots.get(peek())?.kind==='sheet'){sheetVar=next().k;need('.')}
   let refs,shape,dyn;if(take('range')){need('(');const save=i,pair=()=>{need('(');const down=expr();need(',');const across=expr();need(')');return [down,across]};if(take('cells')){const from=pair();if(take(',')){need('cells');dyn={op:'corners',from,to:pair()}}else i=save}if(!dyn){const arg=t[i],e=expr();if(e.type==='String'){try{({ref,refs,shape}=block(e.value))}catch{bad(r,arg)}}else dyn=e}}else{need('cells');need('(');row=expr();need(',');col=expr()}
   need(')')
   let end,resize
   if(peek()==='.'&&t[i+1]?.k==='end'){i+=2;need('(');end=next()?.k;if(!['xlup','xldown','xltoleft','xltoright'].includes(end))bad(r,t[0]);need(')')}
   const offset=shift()
   if(peek()==='.'&&t[i+1]?.k==='resize'){i+=2;need('(');const h=expr();need(',');const w=expr();need(')');resize=[h,w]}
   const moved=end||offset||resize;if(moved&&refs)bad(r,t[0])
   const node={sheet,sheetVar,row,col,ref,dyn,end,offset,resize,refs,shape}
   if(bare){if(!ref&&!dyn&&!row)bad(r,t[0]);return {...node,refs:dyn||moved||!ref?null:refs??[ref]}}
   if(peek()==='.'&&['row','column','address'].includes(t[i+1]?.k)){i++;return {op:'prop',what:next().k,range:node}}
   if(peek()==='.'&&['count','rows','columns'].includes(t[i+1]?.k)){i++;const what=next().k;if(what!=='count'){need('.');need('count')}return {op:'extent',what,range:node}}
   const dotted=take('.'),clear=dotted&&take('clearcontents');if(dotted&&!clear&&!take('value2'))need('value');if(refs)multi++;return {op:'cell',end,resize,sheet,sheetVar,row,col,ref,refs,shape,clear,offset,dyn}
  }
  const isCell=()=>['worksheets','sheets','activesheet','thisworkbook','range','cells'].includes(peek())||slots.get(peek())?.kind==='sheet'
  function atom(){const x=t[i];if(!x)bad(r)
   if(take('(')){const e=expr();need(')');return e}
   if(Object.hasOwn(functions,peek())&&t[i+1]?.k==='('&&t[i].def==null&&!slots.has(peek())){const name=next().k,args=[];need('(');do args.push(expr());while(take(','));need(')');const [min,max]=functions[name];if(args.length<min||args.length>max)bad(r,t[0]);return {op:'fn',name,args}}
   if(take('-'))return {op:'-',left:num(0),right:expr(10)}
   if(take('not'))return {op:'not',value:expr(3)}
   if(x.type==='string')return str(literal())
   if(x.type==='number'){i++;if(!Number.isFinite(+x.k))bad(r,x);return num(+x.k)}
   if(take('true')||take('false'))return val('Boolean',x.k==='true')
   if(take('null'))return val('Null',null)
   if(take('empty'))return empty
   if(take('cverr')){need('(');const n=next();if(!/^\d{1,5}$/.test(n.k))bad(r,n);need(')');return val('Error',+n.k)}
   if(take('err')){need('.');need('number');return {op:'err'}}
   if(slots.get(peek())?.kind==='sheet'&&t[i+2]?.k==='name'){const sheet=next().k;i+=2;return {op:'sheetname',sheet}}
   if(peek()==='activesheet'&&t[i+2]?.k==='name'){i+=3;return {op:'sheetname'}}
   if((peek()==='worksheets'||peek()==='sheets')&&t[i+2]?.k==='count'){i+=3;return {op:'sheetcount'}}
   if(peek()==='join'&&t[i+1]?.k==='('&&t[i].def==null){i+=2;const name=next()?.k;if(!slots.get(name)?.array)bad(r,t[0]);const sep=take(',')?expr():str(' ');need(')');return {op:'join',name,sep}}
   const lead=slots.get(peek())?.kind==='sheet'||peek()==='activesheet'?2:(peek()==='worksheets'||peek()==='sheets')&&t[i+3]?.k===')'?5:0,axis=t[i+lead]?.k
   if((axis==='rows'||axis==='columns')&&t[i+lead+1]?.k==='.'&&t[i+lead+2]?.k==='count'){i+=lead+3;return num(axis==='rows'?1048576:16384)}
   if(isDict())return entry()
   if(isCell())return cell()
   if(isMember())return member()
   if((peek()==='ubound'||peek()==='lbound')&&t[i+1]?.k==='('&&t[i].def==null){const upper=next().k==='ubound';need('(');const name=next()?.k;if(!slots.get(name)?.array)bad(r,t[0]);need(')');return {op:'bound',name,upper}}
   if(Object.hasOwn(constants,peek())&&t[i].def==null&&!slots.has(peek()))return str(constants[next().k])
   const skip=peek()==='application'&&t[i+1]?.k==='.'?2:0
   const direct=skip===2&&Object.hasOwn(aggregates,t[i+2]?.k)
   if(direct||t[i+skip]?.k==='worksheetfunction'){i+=direct?2:skip+1;if(!direct)need('.');const name=next().k
    if(['match','vlookup','countif','sumif'].includes(name)){
     const area=()=>{if(!isCell())bad(r,t[i]);return cell(true)},exact=()=>{need(',');const mode=next()?.k;if(mode!=='0'&&mode!=='false')bad(r,t[0])},node={op:'lookup',name};need('(')
     if(name==='match'||name==='vlookup'){node.key=expr();need(',');node.range=area();if(name==='vlookup'){need(',');node.column=expr()}exact()}
     else{node.range=area();need(',');node.key=expr();if(name==='sumif'&&take(','))node.sum=area()}
     need(')');return node
    }
    if(!Object.hasOwn(aggregates,name))bad(r,t[i-1]);need('(');if(!isCell())bad(r,t[i]);const range=cell(true);need(')');return {op:'aggregate',name,range}}
   const other=qualified();if(other){if(other.kind!=='function')bad(r,x);i+=3;return call(other)}
   const d=proc(x);if(d?.kind==='function'&&!(d.id===p.id&&t[i+1]?.k!=='(')){i++;return call(d)}
   const e=location();if(slots.get(e.name).collection){need('.');need('count');e.op='count'}return e
  }
  function expr(min=1){let left=atom();while(true){const prec=({or:1,and:2,'=':4,'<>':4,'<':4,'>':4,'<=':4,'>=':4,like:4,'&':5,'+':6,'-':6,mod:7,'\\':8,'*':9,'/':9,'^':11})[peek()]??0;if(prec<min)return left;left={op:next().k,left,right:expr(prec+1)}}}
  function literalToken(x){return /^\d/.test(x.k)||x.text.startsWith('"')||['true','false','rgb','(',')',',','-','+'].includes(x.k)||/^(vb|xl)[a-z]+$/.test(x.k)}
  function formatting(){
   if(![...host,'columns','rows'].includes(t[0].k)&&slots.get(t[0].k)?.kind!=='range')return false
   let depth=0,equals=-1,property=false
   for(const [j,x] of t.entries()){if(x.k==='(')depth++;else if(x.k===')')depth--;else if(!depth&&x.k==='='&&equals<0)equals=j;else if(!depth&&x.k==='.'&&equals<0&&['font','interior','borders','numberformat','columnwidth','rowheight','horizontalalignment','verticalalignment','wraptext'].includes(t[j+1]?.k))property=true}
   const target=equals<0?t:t.slice(0,equals);if(target.some(x=>['sub','function'].includes(a.defs[x.def]?.kind)))return false
   if(equals>=0)return property&&equals+1<t.length&&t.slice(equals+1).every(literalToken)
   return t.at(-2)?.k==='.'&&['autofit','clearformats'].includes(t.at(-1).k)
  }
  const method=(()=>{let depth=0;for(const [j,x] of t.entries()){if(x.k==='(')depth++;else if(x.k===')')depth--;else if(!depth&&x.k==='.'&&['copy','delete'].includes(t[j+1]?.k))return t[j+1].k}return null})()
  if(formatting()){i=t.length;emit('skip',{})}
  else if(method==='copy'){if(!isCell())bad(r,t[0]);const source=cell(true);need('.');need('copy');if(take('destination')){need(':');need('=')}if(!isCell())bad(r,t[0]);emit('copy',{source,target:cell(true)})}
  else if(method==='delete'){
   const at=t.findIndex((x,j)=>x.k==='rows'&&t[j+1]?.k==='(')
   if(at>=0&&at<=2){const sheetVar=at===2&&slots.get(t[0].k)?.kind==='sheet'?t[0].k:undefined;if(at&&!sheetVar)bad(r,t[0]);i=at+1;need('(');const row=expr();need(')');need('.');need('delete');emit('rowdelete',{sheetVar,row})}
   else{if(!isCell())bad(r,t[0]);const range=cell(true);need('.');need('entirerow');need('.');need('delete');emit('rowdelete',{range})}
  }
  else if(peek()==='dim'&&t[2]?.k==='as'&&['range','worksheet','object'].includes(t[3]?.k)&&t.length===4){if(slots.has(t[1].k))bad(r,t[1]);slots.set(t[1].k,{id:t[1].def,global:r.global,kind:{range:'range',worksheet:'sheet',object:'dict'}[t[3].k],lo:0,values:[null]});i=4}
  else if(peek()==='for'&&t[1]?.k==='each'){i+=2;const name=next().k,slot=slots.get(name);need('in');let source
   if(slot?.kind==='sheet'&&['worksheets','sheets'].includes(peek())&&i+1===t.length){i++;source={all:true}}
   else if(slot?.kind==='range'&&isCell())source={range:cell(true)}
   else if(slots.get(peek())?.kind==='dict'&&t[i+2]?.k==='keys'){if(slot?.kind!=='variant'||slot.array)bad(r,t[0]);source={dict:next().k};i+=2}
   else{const array=next()?.k;if(slot?.kind!=='variant'||slot.array||!slots.get(array)?.array)bad(r,t[0]);source={array}}
   stack.push(code.length);emit('each',{dest:{op:'local',name},...source})}
  else if(take('set')){const x=next(),slot=slots.get(x?.k);if(withs.length||!slot||slot.id!==x.def||!['range','sheet','dict'].includes(slot.kind))bad(r,t[0]);need('=')
   if(slot.kind==='dict'){need('createobject');need('(');if(literal().toLowerCase()!=='scripting.dictionary')bad(r,t[0]);need(')');emit('newdict',{name:x.k})}
   else if(slot.kind==='range'){if(!isCell())bad(r,t[i]);emit('setrange',{name:x.k,range:cell(true)})}
   else emit('setsheet',{name:x.k,sheet:sheetSource()})}
  else if(slots.get(peek())?.dynamic&&t[i+1]?.k==='='&&t[i+2]?.k==='split'){const x=next();i+=2;if(!['string','variant'].includes(slots.get(x.k).kind))bad(r,x);need('(');const text=expr();need(',');const sep=expr();need(')');emit('split',{name:x.k,text,sep})}
  else if(qualified()){const d=qualified();i+=3;emit('call',{value:call(d,true)})}
  else if(isDict()&&t[1]?.k==='.'&&['add','remove','removeall'].includes(t[2]?.k)){const name=next().k;i++;const what=next().k;let key,value;if(what!=='removeall')key=expr();if(what==='add'){need(',');value=expr()}emit('dictop',{name,what,key,value})}
  else if(take('call')){let d=qualified();if(d)i+=3;else d=proc(next());if(!d)bad(r,t[1]);emit('call',{value:call(d)})}
  else if(proc(t[0])&&t[1]?.k!=='='){const d=proc(next());emit('call',{value:call(d,true)})}
  else if(take('exit')){const word=peek();if(word==='for'||word==='do'){i++;const loop=stack.findLast(x=>word==='for'?typeof x==='number':x.loop==='do');if(loop==null)bad(r,t[0]);emit('jump');(word==='for'?code[loop].exits??=[]:loop.exits).push(code.length-1)}else{need(p.kind);emit('exit')}}
  else if(peek()==='do'||peek()==='while'){const word=next().k,block={loop:word,start:code.length,test:null,exits:[]};const mode=word==='while'?'while':take('while')?'while':take('until')?'until':null;if(mode){emit('if',{value:expr(),until:mode==='until'});block.test=code.length-1}stack.push(block)}
  else if(peek()==='loop'||peek()==='wend'){const word=next().k,block=stack.pop();if(block?.loop!==(word==='wend'?'while':'do'))bad(r,t[0]);const mode=word==='loop'?take('while')?'while':take('until')?'until':null:null;if(mode){if(block.test!=null)bad(r,t[0]);emit('if',{value:expr(),until:mode==='while',else:block.start})}else emit('jump',{to:block.start});if(block.test!=null)code[block.test].else=code.length;for(const j of block.exits)code[j].to=code.length}
  else if(take('dim')){
   const x=next();if(x.type!=='id'||slots.has(x.k)||x.def==null||['range','cells','worksheets','err','debug','cverr'].includes(x.k))bad(r,x)
   let dynamic=false,array=false,lo=0,hi=0,kind='variant',collection=false,fields
   if(take('(')){array=true;if(take(')')){dynamic=true;hi=-1}else{hi=+next().k;if(take('to')){lo=hi;hi=+next().k}need(')');if(!Number.isInteger(lo)||!Number.isInteger(hi)||lo>hi||hi>4096)bad(r,x)}}
   if(take('as')){if(take('new')){if(array)bad(r,x);if(take('collection'))collection=true;else fields=fieldsFor(next(),r)}else kind=next().k}
   if(!defaults.has(kind)||(units+=hi-lo+1)>8192)bad(r,x)
   slots.set(x.k,{id:x.def,global:r.global,kind,array,dynamic,lo,collection,fields,values:collection?[]:Array(hi-lo+1).fill(defaults.get(kind))});emit('dim')
  }else if(take('debug')){need('.');need('print');const items=[expr()],seps=[];while(peek()===';'||peek()===','){seps.push(next().k);if(!peek())bad(r,t[0]);items.push(expr())}emit('print',{value:seps.length?{op:'printline',items,seps}:items[0]})}
  else if(take('on')){need('error');const resume=take('resume');let label;if(resume)need('next');else{need('goto');if(!take('0'))label=next()?.k??bad(r,t[0])}emit('handler',{resume,label})}
  else if(take('goto'))emit('jump',{label:next()?.k??bad(r,t[0])})
  else if(take('resume')){const word=peek()?next().k:null;emit('resume',{next:word==='next',label:word==='next'?undefined:word??undefined})}
  else if(take('redim')){const preserve=take('preserve'),x=next(),slot=slots.get(x?.k);if(!slot?.dynamic||slot.id!==x.def)bad(r,t[0]);need('(');let lo=num(0),hi=expr();if(take('to')){lo=hi;hi=expr()}need(')');emit('redim',{name:x.k,lo,hi,preserve})}
  else if(take('for')){const dest=location();if(dest.index||!['integer','long'].includes(slots.get(dest.name).kind))bad(r);need('=');const start=expr();if(slots.get(dest.name)?.const||['range','sheet'].includes(slots.get(dest.name)?.kind))bad(r,t[0]);need('to');const limit=expr(),step=take('step')?expr():num(1);stack.push(code.length);emit('for',{dest,start,limit,step})}
  else if(take('next')){const begin=stack.pop();if(typeof begin!=='number')bad(r);if(peek())need(code[begin].dest.name);code[begin].end=code.length;emit('next',{begin});for(const j of code[begin].exits??[])code[j].to=code.length}
  else if(take('select')){need('case');const value=expr();emit('select',{value});stack.push({loop:'select',at:code.length-1,test:null,exits:[],seen:false})}
  else if(take('case')){const block=stack.at(-1);if(block?.loop!=='select'||block.other)bad(r,t[0]);if(block.seen){emit('jump');block.exits.push(code.length-1);code[block.test].else=code.length}block.seen=true
   if(take('else')){block.other=true;block.test=null}else{const sel={op:'selected',at:block.at},test=(op,right)=>({op,left:sel,right});let value=null;do{let one;if(take('is')){const op=next().k;if(!['=','<>','<','>','<=','>='].includes(op))bad(r,t[i-1]);one=test(op,expr())}else{const low=expr();one=take('to')?{op:'and',left:test('>=',low),right:test('<=',expr())}:test('=',low)}value=value?{op:'or',left:value,right:one}:one}while(take(','));emit('if',{value});block.test=code.length-1}}
  else if(peek()==='end'&&t[1]?.k==='select'){i+=2;const block=stack.pop();if(block?.loop!=='select')bad(r,t[0]);if(block.test!=null)code[block.test].else=code.length;for(const j of block.exits)code[j].to=code.length}
  else if(take('const')){do{const name=next();if(name?.type!=='id'||slots.has(name.k))bad(r,name);const kind=take('as')?next().k:'variant';if(!defaults.has(kind))bad(r,name);need('=');const value=expr();if(!value.type)bad(r,name);slots.set(name.k,{id:name.def,kind,lo:0,values:[defaults.get(kind)],const:true});emit('assign',{dest:{op:'local',name:name.k},value})}while(take(','))}
  else if(peek()==='msgbox'&&t[0].def==null&&!slots.has('msgbox')){i++;emit('print',{value:expr()});if(take(','))while(i<t.length&&literalToken(t[i]))i++}
  else if(take('if')){const value=expr();need('then');emit('if',{value});stack.push({test:code.length-1,exits:[]})}
  else if(peek()==='elseif'||peek()==='else'){const block=stack.at(-1),word=next().k;if(typeof block!=='object'||block.loop||block.test==null)bad(r,t[0]);emit('jump');block.exits.push(code.length-1);code[block.test].else=code.length;if(word==='else')block.test=null;else{const value=expr();need('then');emit('if',{value});block.test=code.length-1}}
  else if(peek()==='end'&&t[1]?.k==='if'){i+=2;const block=stack.pop();if(typeof block!=='object'||block.loop)bad(r,t[0]);if(block.test!=null)code[block.test].else=code.length;for(const j of block.exits)code[j].to=code.length}
  else if(slots.get(peek())?.collection){const dest=location();need('.');need('add');emit('add',{dest,value:expr()})}
  else{const dest=isDict()?entry():isCell()?cell():isMember()?member():location()
   if(dest.clear){if(multi!==(dest.refs?1:0))bad(r);emit('clear',{dest})}
   else{if(slots.get(dest.name)?.const||dest.op==='lastrow'||dest.op==='meta'||dest.op==='extent'||dest.op==='exists'||dest.op==='dictcount')bad(r,t[0]);need('=');const value=expr();if(multi!==(dest.refs?1:0)+(dest.refs&&value.refs?1:0)||value.clear||value.refs&&value.shape!==dest.shape)bad(r,t[0]);emit('assign',{dest,value})}}
  if(i!==t.length)bad(r,t[i])
  if(stack.at(-1)?.loop==='select'&&!stack.at(-1).seen&&t[0].k!=='select')bad(r,t[0])
  if(multi&&!['assign','clear'].includes(code.at(-1)?.op))bad(r,t[0])
 }
 if(stack.length||withs.length)bad(rows[p.end]);for(const c of code)if(c.label!=null){if(!labels.has(c.label))bad(rows[p.end]);c.to=labels.get(c.label)};return unit
}
export function preflight({modules,id}){
 const a=analyze(modules),p=a.procs.find(d=>d.id===id)
 if(!p)throw Error('Select a procedure')
 const signatures=new Map([['worksheets','Literal sheet name'],['range','A1 address or block, up to 10000 cells'],['clearcontents','Clears values and formulas'],['cells','One-based row and column'],['value','Cell or same-shape block, no recalculation'],['print','Debug output only'],['count','Collection size'],['add','Append one value'],['number','Current error number']])
 let refusal=null
 const units=new Map
 try{compile(modules,id,a,units)}catch(e){refusal=e.message}
 const members=[]
 for(const d of units.size?[...units.values()].map(u=>u.p):[p])for(const r of a.rows[d.mi].slice(d.line+1,d.end??d.line+1)){
  r.t.forEach((x,i)=>{
   if(r.t[i-1]?.k!=='.'&&!['worksheets','range','cells','rows','columns','activeworkbook','activesheet','thisworkbook','worksheetfunction'].includes(x.k))return
   members.push({mi:d.mi,line:r.line,col:x.col,label:x.text,signature:signatures.get(x.k)??(refusal?'Unverified':'Local field'),source:modules[d.mi].visible[r.line].trim()})
  })
 }
 return {entry:modules[p.mi].name+'.'+p.label,members,refusal}
}
export function simulate({modules,id,snapshot,pauseAt}){
 const root=compile(modules,id),book=new VirtualBook(snapshot),output=[]
 let steps=0,used=0,err=0,current
 const skipped=[]
 const globals=new Map
 function account(v){used+=32+(typeof v.value==='string'?v.value.length*2:0);if(used>16777216)throw Error('Memory budget');return v}
 function truth(v){if(v.type==='Null'||v.type==='Empty')return false;if(typeof v.value!=='number'&&typeof v.value!=='boolean'||v.type==='Error')fault(13);return !!v.value}
 function compare(op,a,b){const blank=(v,o)=>v.type==='Empty'?typeof o.value==='string'?'':typeof o.value==='boolean'?false:0:v.value,x=blank(a,b),y=blank(b,a);if(typeof x!==typeof y||typeof x==='boolean'&&op!=='='&&op!=='<>')throw Error('Unsupported comparison');return val('Boolean',op==='='?x===y:op==='<>'?x!==y:op==='<'?x<y:op==='>'?x>y:op==='<='?x<=y:x>=y)}
 function like(a,b){
  if(![a,b].every(x=>x.type==='String'||x.type==='Empty'))throw Error('Unsupported Like operand')
  const p=String(b.value??'');if(p.length>256||p.split('*').length>9)throw Error('Unsupported Like pattern')
  const source=p.replace(/\[(!?)([^\]]*)\]|\[|\*+|\?|#|[^*?#\[]/g,(m,not,set)=>{if(m==='[')fault(93);if(set!==undefined)return set?'['+(not?'^':'')+set.replace(/[\\^]/g,'\\$&')+']':not?'!':'';return m[0]==='*'?'[\\s\\S]*':m==='?'?'[\\s\\S]':m==='#'?'[0-9]':m.replace(/[.+^${}()|\]\\]/g,'\\$&')})
  return new RegExp('^(?:'+source+')$').test(String(a.value??''))
 }
 function number(v){
  if(v.type==='Empty')return 0
  if(typeof v.value==='boolean')return v.value?-1:0
  if(typeof v.value==='number')return v.value
  if(v.type==='String'&&v.value.trim()&&!Number.isNaN(Number(v.value.replaceAll(',',''))))throw Error('Unsupported arithmetic on a numeric string')
  fault(13)
 }
 const copy=s=>({...s,values:s.values?.slice(),fields:s.fields&&new Map([...s.fields].map(([k,f])=>[k,copy(f)]))})
 function invoke({p,code,slots},bound,depth){
  if(depth>64)throw Error('Stack limit')
  const frame=new Map([...slots].map(([k,s])=>{if(!s.global)return [k,copy(s)];if(!globals.has(s.id))globals.set(s.id,copy(s));return [k,globals.get(s.id)]})),limits=[];for(const [k,s] of bound)frame.set(k,s)
  let pc=0,resume=false,handler=null,active=false,failed=0
  function at(e){const slot=frame.get(e.name),s=e.field?slot.fields.get(e.field):slot,index=e.index?read(e.index).value:0;if(!Number.isInteger(index))fault(13);const j=e.index?index-s.lo:s.base??0;if(!Number.isInteger(j)||j<0||j>=s.values.length)fault(9);return [s,j]}
  function local(e,v){const [s,j]=at(e);if(v)s.values[j]=cast(s.kind,v);return s.values[j]}
  function sheetNamed(sheet){const name=sheet??book.active;if(!book.sheets.has(name))fault(9);return name}
  function single(source){const range=resolve(source),refs=range.refs??[range.ref];if(refs.length>1)throw Error('Unsupported multi-cell Range variable');return {sheet:range.sheet??book.active,ref:refs[0]??address(read(range.row).value,read(range.col).value)}}
  const columnOf=v=>typeof v.value==='string'?[...v.value.toUpperCase()].reduce((a,x)=>26*a+x.charCodeAt(0)-64,0):v.value
  const split=ref=>{const [,c,n]=/([A-Z]+)(\d+)/.exec(ref);return [+n,columnOf(str(c))]}
  function jump(sheet,ref,dir){
   const cells=book.sheets.get(sheet);if(!cells)throw Error('Unknown sheet '+sheet)
   let [row,column]=split(ref);const across=dir==='xltoleft'||dir==='xltoright',step=dir==='xlup'||dir==='xltoleft'?-1:1
   const along=[...cells].filter(([,v])=>v.type!=='Empty'||v.formula!=null).map(([k])=>split(k)).filter(([y,x])=>across?y===row:x===column).map(([y,x])=>across?x:y),filled=new Set(along)
   let at=across?column:row
   if(filled.has(at)&&filled.has(at+step))while(filled.has(at+step))at+=step
   else{const ahead=along.filter(x=>(x-at)*step>0);at=ahead.length?ahead.reduce((a,b)=>step>0?Math.min(a,b):Math.max(a,b)):step>0?across?16384:1048576:1}
   return across?address(row,at):address(at,column)
  }
  function resolve(e){
   if(!(e.row||e.end||e.offset||e.resize||e.dyn||e.sheetVar))return e
   const found=locate(e);if(!(found.row||found.end||found.offset||found.resize))return found
   let ref=found.ref??address(read(found.row).value,columnOf(read(found.col)))
   if(found.end)ref=jump(found.sheet??book.active,ref,found.end)
   let [top,left]=split(ref);if(found.offset){const [down,across]=found.offset.map(x=>read(x).value);top+=down;left+=across}
   ref=address(top,left)
   let box={ref}
   if(found.resize){const [h,w]=found.resize.map(x=>read(x).value);if(!Number.isInteger(h)||!Number.isInteger(w)||h<1||w<1)fault(5);box=block(ref+':'+address(top+h-1,left+w-1))}
   return {...found,row:null,col:null,end:null,offset:null,resize:null,refs:undefined,shape:undefined,...box}
  }
  function locate(e){
   if(e.sheetVar){const sheet=frame.get(e.sheetVar).values[0];if(sheet==null)throw Error('Unsupported unset worksheet');e={...e,sheet,sheetVar:null}}
   if(!e.dyn)return e
   const corner=x=>address(read(x[0]).value,columnOf(read(x[1]))),v=e.dyn.op==='corners'?str(corner(e.dyn.from)+':'+corner(e.dyn.to)):read(e.dyn);if(v.type!=='String')throw Error('Unsupported Range address')
   const found=block(v.value);if(found.refs&&e.offset)throw Error('Unsupported block Offset')
   return {...e,dyn:null,...found}
  }
  function cell(e,v){
   e=resolve(e);if(e.refs)throw Error('Unsupported multi-cell value')
   return book.cell(e.sheet,e.ref,v,current)
  }
  function call({u,args}){
   const passed=args.map(a=>{if(a.array)return [a.name,frame.get(a.array)];if(a.object){const s=frame.get(a.object);return [a.name,a.ref?s:{...s,values:s.values.slice()}]}if(a.range)return [a.name,{kind:'range',values:[single(a.range)]}];if(a.kind==='sheet')return [a.name,{kind:'sheet',values:[sheetNamed(a.sheetName)]}];if(a.ref){const [s,base]=at(a.e);return [a.name,{kind:a.kind,values:s.values,base,lo:0}]}return [a.name,{kind:a.kind,values:[cast(a.kind,account(read(a.e)))],lo:0}]}),here=current
   const result=invoke(u,passed,depth+1);current=here;return result
  }
  function apply(name,[v,...rest]){
   if(name==='chr'){if(!Number.isInteger(v.value)||v.value<0||v.value>127)throw Error('Unsupported Chr code');return str(String.fromCharCode(v.value))}
   if(name==='space'){if(!Number.isInteger(v.value)||v.value<0)fault(5);if(v.value>100000)throw Error('Memory budget');return account(str(' '.repeat(v.value)))}
   if(name==='asc'){if(v.type!=='String'||!v.value)fault(5);const code=v.value.charCodeAt(0);if(code>127)throw Error('Unsupported Asc character');return num(code)}
   if(name==='strreverse'){if(v.type!=='String')throw Error('Unsupported argument to strreverse');return account(str([...v.value].reverse().join('')))}
   if(name==='strcomp'){const [a,b]=[v,rest[0]].map(x=>{if(x.type!=='String'&&x.type!=='Empty')throw Error('Unsupported argument to strcomp');return String(x.value??'')});return num(a<b?-1:a>b?1:0)}
   if(name==='format'){const digits={'0':0,'0.00':2,'#,##0':0,'#,##0.00':2},mask=rest[0].value;if(typeof v.value!=='number'||!Object.hasOwn(digits,mask))throw Error('Unsupported Format');return account(str(new Intl.NumberFormat('en-US',{minimumFractionDigits:digits[mask],maximumFractionDigits:digits[mask],useGrouping:mask.startsWith('#')}).format(v.value).replace(/^-(?=[0.,]+$)/,'')))}
   if(name==='val'){if(v.type!=='String'&&v.type!=='Empty')throw Error('Unsupported argument to val');const source=String(v.value??'').replace(/[ \t\n]/g,'');if(/^&[ho]/i.test(source))throw Error('Unsupported Val radix');return num(Number((/^[+-]?(\d+(\.\d*)?|\.\d+)([ed][+-]?\d+)?/i.exec(source)?.[0]??'0').replace(/d/i,'e')))}
   if(name==='iif')return truth(v)?rest[0]:rest[1]
   if(name==='isempty')return val('Boolean',v.type==='Empty')
   if(name==='isnumeric'){if(v.type==='String'||v.type==='Error'||v.type==='Date')throw Error('Unsupported argument to '+name);return val('Boolean',v.type!=='Null')}
   if(name==='instr'||name==='replace'){
    const all=[v,...rest],start=name==='instr'&&all.length===3?all.shift().value:1
    const [s,find,to]=all.map(x=>{if(x.type!=='String'&&x.type!=='Empty')throw Error('Unsupported argument to '+name);return String(x.value??'')})
    if(!Number.isInteger(start))throw Error('Unsupported argument to '+name)
    if(start<1)fault(5)
    if(name==='replace')return account(str(find?s.split(find).join(to):s))
    return num(start>s.length?0:s.indexOf(find,start-1)+1)
   }
   if(v.type==='Null')return v
   if(v.type==='Error')fault(13)
   if(Object.hasOwn(numeric,name)){if(typeof v.value!=='number')throw Error('Unsupported argument to '+name);return num(numeric[name](v.value))}
   if(v.type!=='String'&&v.type!=='Empty'&&(name==='len'||!['number','boolean'].includes(typeof v.value)))throw Error('Unsupported argument to '+name)
   const s=text(v),[a,b]=rest.map(x=>{if(!Number.isInteger(x.value))throw Error('Unsupported argument to '+name);return x.value})
   if(name==='len')return num(s.length)
   if(name==='mid'&&(a<1||b<0)||(name==='left'||name==='right')&&a<0)fault(5)
   const out=name==='cstr'?s:name==='ucase'?s.toUpperCase():name==='lcase'?s.toLowerCase():name==='trim'?s.replace(/^ +| +$/g,''):name==='left'?s.slice(0,a):name==='right'?s.slice(Math.max(0,s.length-a)):s.slice(a-1,b===undefined?undefined:a-1+b)
   if((name==='ucase'||name==='lcase')&&out.length!==s.length)throw Error('Unsupported case conversion')
   return account(str(out))
  }
  const set=(c,item)=>frame.get(c.dest.name).values[0]=c.array?cast('variant',item):item
  function member(e,v){const at=frame.get(e.name).values[0];if(!at)throw Error('Unsupported unset range');return cell({...at,offset:e.offset},v)}
  function lookup(e){
   const load=source=>{const found=resolve(source),[h,w]=found.shape?.split('x').map(Number)??[1,1],refs=found.refs??[found.ref];return {h,w,all:()=>refs.map(ref=>book.cell(found.sheet,ref,undefined,current)),get:k=>book.cell(found.sheet,refs[k],undefined,current)}}
   const key=read(e.key),area=load(e.range),text=typeof key.value==='string'
   if(text&&/[*?~]/.test(key.value))throw Error('Unsupported wildcard lookup')
   const same=v=>v.type!=='Empty'&&typeof v.value===typeof key.value&&(text?v.value.toLowerCase()===key.value.toLowerCase():v.value===key.value)
   if(e.name==='match'){if(area.h>1&&area.w>1)fault(1004);const at=area.all().findIndex(same);if(at<0)fault(1004);return num(at+1)}
   if(e.name==='vlookup'){const column=read(e.column).value;if(!Number.isInteger(column)||column<1||column>area.w)fault(1004);for(let row=0;row<area.h;row++)if(same(area.get(row*area.w)))return area.get(row*area.w+column-1);fault(1004)}
   const values=area.all()
   if(text&&(/^[<>=]/.test(key.value)||!Number.isNaN(Number(key.value))))throw Error('Unsupported criteria')
   if(!text&&values.some(v=>typeof v.value==='string'&&Number(v.value)===key.value))throw Error('Unsupported numeric text in criteria range')
   const hits=values.map(same);if(e.name==='countif')return num(hits.filter(Boolean).length)
   const sum=e.sum?load(e.sum):area;if(sum.h!==area.h||sum.w!==area.w)throw Error('Unsupported SumIf shape')
   return num(numbers(sum.all().filter((_,k)=>hits[k])).reduce((a,b)=>a+b,0))
  }
  function table(name){const map=frame.get(name).values[0];if(!map)fault(91);return map}
  function keyOf(v){if(!['string','number','boolean'].includes(typeof v.value)&&v.type!=='Empty'||v.type==='Date'||v.type==='Error')throw Error('Unsupported Dictionary key');return typeof v.value+':'+v.value}
  function entryAccess(e,v){const map=table(e.name),key=account(read(e.key)),id=keyOf(key);if(v||!map.has(id)){if(map.size>10000)throw Error('Memory budget');map.set(id,{key,value:v??empty})}return map.get(id).value}
  function deleteRows(c){
   let name,row,count=1
   if(c.range){const found=resolve(c.range);name=found.sheet??book.active;row=split(found.ref)[0];count=found.shape?+found.shape.split('x')[0]:1}
   else{name=c.sheetVar?frame.get(c.sheetVar).values[0]:book.active;row=read(c.row).value}
   const cells=book.sheets.get(name);if(!cells||!Number.isInteger(row)||row<1)fault(1004)
   if([...cells.values()].some(v=>v.formula!=null))throw Error('Unsupported row delete on a sheet with formulas')
   const used=[...cells].filter(([,v])=>v.type!=='Empty').map(([ref])=>split(ref)).filter(([y])=>y>=row);if(!used.length)return
   const last=Math.max(...used.map(([y])=>y)),columns=[...new Set(used.map(([,x])=>x))]
   for(let y=row;y<=last;y++)for(const x of columns){const next=cells.get(address(y+count,x))??empty,now=cells.get(address(y,x))??empty;if(next.type!=='Empty'||now.type!=='Empty')book.cell(name,address(y,x),account({...next}),current)}
  }
  function read(e){
   if(e.op==='entry')return entryAccess(e)
   if(e.op==='exists')return val('Boolean',table(e.name).has(keyOf(read(e.key))))
   if(e.op==='dictcount')return num(table(e.name).size)
   if(e.op==='lookup')return lookup(e)
   if(e.op==='aggregate'){const range=resolve(e.range),values=(range.refs??[range.ref]).map(ref=>book.cell(range.sheet,ref,undefined,current));if(values.some(x=>x.type==='Error'))throw Error('Unsupported error value in '+e.name);return num(aggregates[e.name](values))}
   if(e.op==='member')return member(e)
   if(e.op==='prop'){const at=resolve(e.range),[y,x]=split(at.ref);if(e.what==='row')return num(y);if(e.what==='column')return num(x);if(at.refs)throw Error('Unsupported block Address');return str('$'+address(1,x).slice(0,-1)+'$'+y)}
   if(e.op==='printline'){let line='';e.items.forEach((x,k)=>{if(k&&e.seps[k-1]===',')line+=' '.repeat(14-line.length%14);const v=read(x);line+=v.type==='Null'?'Null':typeof v.value==='number'?(v.value<0?'':' ')+text(v)+' ':text(v)});return account(str(line))}
   if(e.op==='extent'){const [h,w]=resolve(e.range).shape?.split('x').map(Number)??[1,1];return num(e.what==='rows'?h:e.what==='columns'?w:h*w)}
   if(e.op==='meta'){const at=frame.get(e.name).values[0];if(!at||e.offset)throw Error('Unsupported range property');const [,c,n]=/([A-Z]+)(\d+)/.exec(at.ref);return e.what==='address'?str('$'+c+'$'+n):num(e.what==='row'?+n:[...c].reduce((a,x)=>26*a+x.charCodeAt(0)-64,0))}
   if(e.op==='sheetname'){const name=e.sheet?frame.get(e.sheet).values[0]:book.active;if(name==null)throw Error('Unsupported unset worksheet');return str(name)}
   if(e.op==='sheetcount')return num(book.sheets.size)
   if(e.op==='join'){const sep=read(e.sep);return account(str(frame.get(e.name).values.map(text).join(String(sep.value??''))))}
   if(e.op==='bound'){const s=frame.get(e.name);if(!s.values.length)fault(9);return num(e.upper?s.lo+s.values.length-1:s.lo)}
   if(e.op==='fn')return apply(e.name,e.args.map(read))
   if(e.op==='selected')return limits[e.at]
   if(e.type)return e
   if(e.op==='call')return call(e)
   if(e.op==='err')return num(err)
   if(e.op==='local')return local(e)
   if(e.op==='cell'){if(e.clear||e.refs)throw Error('Unsupported multi-cell value');return cell(e)}
   if(e.op==='count')return num(frame.get(e.name).values.length)
   const bool=v=>{if(v.type!=='Boolean')throw Error('Unsupported logical operand');return v.value}
   if(e.op==='not')return val('Boolean',!bool(read(e.value)))
   const a=read(e.left),b=read(e.right);if(e.op==='and'||e.op==='or'){const l=bool(a),r=bool(b);return val('Boolean',e.op==='and'?l&&r:l||r)}
   if((a.type==='Null'||b.type==='Null')&&(e.op!=='&'||a.type===b.type))return val('Null',null)
   if(a.type==='Error'||b.type==='Error')fault(13)
   if(['=','<>','<','>','<=','>='].includes(e.op))return compare(e.op,a,b)
   if(e.op==='like')return val('Boolean',like(a,b))
   if(e.op==='&')return account(str(text(a)+text(b)))
   if(e.op==='+'&&[a,b].some(v=>v.type==='String')&&[a,b].every(v=>v.type==='String'||v.type==='Empty'))return account(str(text(a)+text(b)))
   let x=number(a),y=number(b)
   if(e.op==='/'&&!y)fault(11)
   const whole=e.op==='mod'||e.op==='\\'
   if(whole){x=bank(x);y=bank(y);if(!y)fault(11)}
   if(e.op==='^'&&(x<0&&!Number.isInteger(y)||!x&&y<0))fault(5)
   const n=e.op==='+'?x+y:e.op==='-'?x-y:e.op==='*'?x*y:e.op==='^'?x**y:e.op==='mod'?x%y||0:whole?Math.trunc(x/y)||0:x/y;if(!Number.isFinite(n))fault(6);return num(n)
  }
  while(pc<code.length){const c=code[pc];current=c.span
   if(steps===pauseAt)throw {pause:{status:'Paused',span:c.span,frame:p.label,steps,locals:Object.fromEntries([...frame].map(([k,s])=>[k,s.fields?Object.fromEntries(s.fields):s])),err,output}}
   try{
    if(++steps>100000)throw Error('Step budget')
    if(c.op==='exit'){err=0;break}
    if(c.op==='call')call(c.value)
    if(c.op==='split'){const text=read(c.text),sep=read(c.sep);if(text.type!=='String'||sep.type!=='String'||!text.value)throw Error('Unsupported Split argument');const s=frame.get(c.name),parts=sep.value?text.value.split(sep.value):[text.value];if(parts.length>4097)throw Error('Memory budget');s.values=parts.map(x=>account(str(x)));s.lo=0}
    if(c.op==='newdict')frame.get(c.name).values[0]=new Map
    if(c.op==='dictop'){const map=table(c.name);if(c.what==='removeall')map.clear();else{const key=account(read(c.key)),id=keyOf(key);if(c.what==='add'){if(map.has(id))fault(457);if(map.size>10000)throw Error('Memory budget');map.set(id,{key,value:account(read(c.value))})}else if(!map.delete(id))fault(32811)}}
    if(c.op==='copy'){
     const source=resolve(c.source),target=resolve(c.target),from=source.refs??[source.ref],[h,w]=source.shape?.split('x').map(Number)??[1,1]
     if(target.refs?.length>1&&target.shape!==source.shape)throw Error('Unsupported Copy shape')
     const fromSheet=source.sheet??book.active,[top,left]=split(target.ref)
     if(from.some(ref=>book.sheets.get(fromSheet)?.get(ref)?.formula!=null))throw Error('Unsupported Copy of formulas')
     const values=from.map(ref=>account({...book.cell(fromSheet,ref,undefined,current)}))
     values.forEach((v,k)=>book.cell(target.sheet??book.active,address(top+Math.floor(k/w),left+k%w),v,current))
    }
    if(c.op==='rowdelete')deleteRows(c)
    if(c.op==='skip')skipped.push(c.span)
    if(c.op==='setsheet')frame.get(c.name).values[0]=sheetNamed(c.sheet)
    if(c.op==='setrange')frame.get(c.name).values[0]=single(c.range)
    if(c.op==='handler'){resume=c.resume;handler=c.to??null;active=false;err=0}
    if(c.op==='resume'){if(!active)throw Error('Unsupported Resume without an error');active=false;err=0;if(c.to!=null)pc=c.to-1;else{if(['for','next','if','select'].includes(code[failed].op))throw Error('Unsupported Resume into a block test');pc=c.next?failed:failed-1}}
    if(c.op==='redim'){const s=frame.get(c.name);if(!s.dynamic)throw Error('Unsupported ReDim of a fixed array');const lo=read(c.lo).value,hi=read(c.hi).value,size=hi-lo+1;if(!Number.isInteger(lo)||!Number.isInteger(hi)||size<1||size>4097)fault(9);if(c.preserve&&s.values.length&&lo!==s.lo)fault(9);used+=32*size;if(used>16777216)throw Error('Memory budget');s.values=Array.from({length:size},(_,k)=>(c.preserve&&s.values[k])||defaults.get(s.kind));s.lo=lo}
    if(c.op==='clear'){const dest=resolve(c.dest);for(const ref of dest.refs??[dest.ref])cell({...dest,ref,refs:null},account({...empty}))}
    if(c.op==='assign'){const dest=resolve(c.dest),value=resolve(c.value),refs=dest.refs;if(value.refs&&(!refs||value.shape!==dest.shape))throw Error('Unsupported range shape');if(refs){const all=value.refs?value.refs.map(ref=>account(cell({...value,ref,refs:null}))):null,one=all?null:account(read(value));refs.forEach((ref,k)=>cell({...dest,ref,refs:null},all?all[k]:account({...one})))}else{const v=account(read(value));({cell,member,entry:entryAccess}[dest.op]??local)(dest,v)}}
    if(c.op==='if'&&truth(read(c.value))===!!c.until)pc=c.else-1
    if(c.op==='jump')pc=c.to-1
    if(c.op==='add')frame.get(c.dest.name).values.push(account(read(c.value)))
    if(c.op==='print')output.push(account(read(c.value)))
    if(c.op==='for'){const start=read(c.start),max=read(c.limit).value;if(!Number.isInteger(max))throw Error('Unsupported For limit');const step=read(c.step).value;if(!Number.isInteger(step))throw Error('Unsupported For step');limits[pc]={max,step};const v=local(c.dest,start).value;if(step<0?v<max:v>max)pc=c.end}
    if(c.op==='select')limits[pc]=account(read(c.value))
    if(c.op==='each'){let items;if(c.all)items=[...book.sheets.keys()];else if(c.dict)items=[...table(c.dict).values()].map(x=>x.key);else if(c.array)items=frame.get(c.array).values.slice();else{const range=resolve(c.range);items=(range.refs??[range.ref]).map(ref=>({sheet:range.sheet,ref}))}limits[pc]={k:0,items};if(items.length)set(c,items[0]);else pc=c.end}
    if(c.op==='next'&&code[c.begin].op==='each'){const f=code[c.begin],state=limits[c.begin],k=++state.k;if(k<state.items.length){set(f,state.items[k]);pc=c.begin}}
    else if(c.op==='next'){const f=code[c.begin];const {max,step}=limits[c.begin],v=local(f.dest,num(local(f.dest).value+step)).value;if(step<0?v>=max:v<=max)pc=c.begin}
   }catch(e){
    if(e.pause)throw e
    if(handler!=null&&!active&&e.number){err=e.number;active=true;failed=pc;pc=handler;continue}
    const control=['for','next','if','select'].includes(c.op)
    if(resume&&e.number&&!control)err=e.number
    else{if(!e.at){e.message+=` at ${p.label}:${c.span.line}:${c.span.col}–${c.span.end}`;e.at=true}if(resume&&control)e.number=undefined;throw e}
   }
   pc++
  }
  return p.kind==='function'?frame.get(p.k).values[0]:empty
 }
 try{invoke(root,[],0)}catch(e){if(e.pause)return e.pause;throw e}
 return {status:'Complete',skipped,steps,output,err,diff:book.diff(),history:book.history}
}
