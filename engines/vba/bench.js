export async function hash(modules){
 const data=new TextEncoder().encode(JSON.stringify(modules.map(m=>[m.name,m.kind,m.visible])))
 return [...new Uint8Array(await crypto.subtle.digest('SHA-256',data))].map(b=>b.toString(16).padStart(2,'0')).join('')
}
const typed=v=>[v.type,v.value??null,v.formula??null]
export const observe=run=>run.error?{error:run.error.split(' at ')[0]}:{output:run.result.output.map(typed),cells:run.result.diff.map(x=>[x.name+'!'+x.ref,typed(x.after)]).sort((a,b)=>a[0].localeCompare(b[0],'en')),err:run.result.err}
export async function makeTest(modules,module,procedure,book,run){
 return {format:'quion-v-test@1',module,procedure,source:await hash(modules),book:{active:book.active,sheets:[...book.sheets].map(([name,cells])=>[name,[...cells]])},expected:observe(run)}
}
export function readTest(text){
 if(text.length>1048576)throw Error('Test file is over 1 MiB')
 try{
  const f=JSON.parse(text),str=v=>typeof v==='string'
  if(f.format!=='quion-v-test@1'||![f.module,f.procedure,f.source,f.book.active].every(str)||!f.expected||typeof f.expected!=='object')throw 0
  const sheets=new Map(f.book.sheets.map(([name,cells])=>{if(!str(name))throw 0;return [name,new Map(cells.map(([ref,v])=>{if(!str(ref)||!str(v.type))throw 0;return [ref,v]}))]}))
  return {...f,book:{active:f.book.active,sheets}}
 }catch{throw Error('Not a valid Quion V test file')}
}
export function mismatches(expected,actual){
 return ['error','err','output','cells'].filter(k=>JSON.stringify(expected[k])!==JSON.stringify(actual[k])).map(k=>`${k}: expected ${JSON.stringify(expected[k]??null)} · got ${JSON.stringify(actual[k]??null)}`)
}
