import {extract} from './extract.js'
import {analyze} from './analyze.js'
import {simulate, preflight} from './sandbox.js'
self.onmessage = async ({data}) => {
  const {payload, ...reply} = data
  try {
    if (data.operation === 'simulate') reply.result = simulate(payload)
    else if (data.operation === 'preflight') reply.result = preflight(payload)
    else {
      const project = payload.files ? await extract(payload.files, payload.encoding) : payload.sample
      if (!project.modules.length) throw Error('No modules in project')
      reply.result = {...project, a: analyze(project.modules)}
    }
  } catch (e) {
    reply.error = String(e.message || 'Invalid input')
  }
  postMessage(reply)
}
self.postMessage({protocol: 1, type: 'ready'})
