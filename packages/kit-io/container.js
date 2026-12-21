import {crc} from './index.js'
export async function traverse(file,signal){
 const require=ok=>{if(!ok)throw Error('Damaged, unsupported or oversized container')}
 require(file.size<=8388608)
 const b=new Uint8Array(await file.arrayBuffer()),v=new DataView(b.buffer),u=i=>v.getUint16(i,true),l=i=>v.getUint32(i,true),decode=(i,n)=>new TextDecoder('utf8',{fatal:true}).decode(b.subarray(i,i+n))
 let end=b.length-22
 while(end>=0&&l(end)!==0x06054b50)end--
 if(b[0]===208&&b[1]===207)throw Error('Compound or encrypted workbook. Supply an unencrypted OOXML copy.')
 require(end>=0&&end+22+u(end+20)===b.length&&!l(end+4)&&u(end+8)===u(end+10)&&u(end+10)<=512)
 let d=l(end+16),sum=0
 const out=new Map
 require(d+l(end+12)===end)
 for(let i=0;i<u(end+10);i++){
  signal?.throwIfAborted()
  const p=l(d+42),n=u(d+28),path=decode(d+46,n),size=l(d+24),compressed=l(d+20),method=u(d+10),start=p+30+n+u(p+28)
  require(n&&n<=1024&&!out.has(path)&&!/(^\/|\\|\x00|(^|\/)\.\.?($|\/))/.test(path)&&l(d)===0x02014b50&&l(p)===0x04034b50&&!(u(d+8)&1)&&u(p+6)===u(d+8)&&u(p+8)===method&&[0,8].includes(method)&&u(p+26)===n&&decode(p+30,n)===path&&start+compressed<=l(end+16)&&(sum+=size)<=16777216)
  let bytes=b.subarray(start,start+compressed)
  if(method===8){
   const reader=new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'),{signal}).getReader()
   bytes=new Uint8Array(size);let pos=0
   for(;;){const {done,value}=await reader.read();if(done)break;if(pos+value.length>size){await reader.cancel();throw Error('Inflation limit exceeded')}bytes.set(value,pos);pos+=value.length}
   require(pos===size)
  }
  require(bytes.length===size&&crc(bytes)===l(d+16));out.set(path,bytes);d+=46+n+u(d+30)+u(d+32)
 }
 require(d===end);return out
}
