import {val} from './values.js'

import {declarations} from './logical.js'
export function addModuleScope({a, p, rows, statements, slots, bad}) {
  const spans = a.procs.filter(x => x.mi === p.mi),
    used = new Set(statements.flatMap(x => x.t.map(y => y.k)))
  for (const r of [...rows].reverse()) {
    const at = r.t.findIndex(x => x.k === 'const')
    if (
      at < 0 ||
      at > 1 ||
      spans.some(x => r.line >= x.line && r.line <= (x.end ?? x.line)) ||
      !r.t.some((x, j) => r.t[j + 1]?.k !== '.' && x.type === 'id' && used.has(x.k))
    )
      continue
    statements.unshift({mi: p.mi, line: r.line, t: r.t.slice(at).map(x => ({...x, line: r.line}))})
  }
  for (const r of [...rows].reverse()) {
    if (
      !['dim', 'private', 'public'].includes(r.t[0]?.k) ||
      r.t[1]?.type !== 'id' ||
      spans.some(x => r.line >= x.line && r.line <= (x.end ?? x.line))
    )
      continue
    statements.unshift(
      ...declarations(r.t.map(x => ({...x, line: r.line})))
        .filter(t => used.has(t[1]?.k))
        .map(t => ({mi: p.mi, line: r.line, t, global: true}))
    )
  }
  let member = null
  for (const r of rows) {
    const k = r.t.map(x => x.k),
      at = k[0] === 'public' || k[0] === 'private' ? 1 : 0
    if (k[at] === 'enum') {
      member = -1
      continue
    }
    if (member === null || !k.length) continue
    if (k[0] === 'end' && k[1] === 'enum') {
      member = null
      continue
    }
    member =
      k[1] === '='
        ? Number(
            r.t
              .slice(2)
              .map(x => x.text)
              .join('')
          )
        : member + 1
    if (!Number.isInteger(member)) bad(r)
    if (used.has(k[0]) && !slots.has(k[0]))
      slots.set(k[0], {id: r.t[0].def, kind: 'long', lo: 0, values: [val('Long', member)], const: true})
  }
}
