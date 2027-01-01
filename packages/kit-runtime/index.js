export class Runtime {
 constructor(url){this.url=url;this.seq=0}
 cancel(){if(this.pending)this.pending(new Error('Cancelled'))}
 request(projectId,revision,payload,{operation='run',engine='m',onEvent=()=>{},budget={},transfer=[],signal}={}){
  this.cancel()
  return new Promise((resolve,reject)=>{
   const worker=new Worker(this.url,{type:operation==='workbook'?'classic':'module'}),requestId=++this.seq
   const ms=Math.min(30000,Math.max(100,Number(budget.ms)||8000)),load=Math.max(ms,Number(budget.load)||60000),abort=()=>finish(new DOMException('Cancelled','AbortError'))
   let timer,started=false
   const finish=(error,result)=>{if(this.pending!==finish)return;clearTimeout(timer);signal?.removeEventListener('abort',abort);worker.terminate();this.pending=null;if(error)reject(error);else resolve(result)}
   timer=setTimeout(()=>finish(new Error('The engine did not load within '+load/1000+' s. Check the connection and try again.')),load)
   this.pending=finish
   if(signal?.aborted)return abort()
   signal?.addEventListener('abort',abort,{once:true})
   worker.onmessageerror=()=>finish(new Error('Invalid worker response'))
   worker.onerror=e=>finish(new Error(e.message||'Worker failed to load'))
   worker.onmessage=e=>{const m=e.data;if(m.protocol!==1)return;if(m.type==='ready'){if(!started&&this.pending===finish){started=true;clearTimeout(timer);timer=setTimeout(()=>finish(new Error('Stopped after '+ms+' ms')),ms)}return}if(m.requestId!==requestId||m.projectId!==projectId||m.revision!==revision)return;if(m.engine!=null&&(m.engine!==engine||m.operation!==operation))return;if(['progress','page','diagnostic'].includes(m.type)){try{onEvent(m)}catch(e){finish(e)}return}finish(m.error,m.result)}
   try{worker.postMessage({protocol:1,projectId,revision,requestId,payload,operation,engine,budget:{...budget,ms}},transfer)}catch(e){finish(e)}
  })
 }
}
