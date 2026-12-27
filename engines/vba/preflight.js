import {analyze} from './analyze.js'
import {compile} from './compiler.js'
export function preflight({modules, id}) {
  const a = analyze(modules),
    p = a.procs.find(d => d.id === id)
  if (!p) throw Error('Select a procedure')
  const signatures = new Map([
    ['worksheets', 'Literal sheet name'],
    ['range', 'A1 address or block, up to 10000 cells'],
    ['clearcontents', 'Clears values and formulas'],
    ['cells', 'One-based row and column'],
    ['value', 'Cell or same-shape block, no recalculation'],
    ['print', 'Debug output only'],
    ['count', 'Collection size'],
    ['add', 'Append one value'],
    ['number', 'Current error number']
  ])
  let refusal = null
  const units = new Map()
  units.problems = []
  units.followOns = []
  try {
    compile(modules, id, a, units)
  } catch (e) {
    units.problems.push(e.message)
  }
  const refusals = [...new Set(units.problems.length ? units.problems : units.followOns)].slice(0, 30)
  refusal = refusals[0] ?? null
  const members = []
  for (const d of units.size ? [...units.values()].map(u => u.p) : [p])
    for (const r of a.rows[d.mi].slice(d.line + 1, d.end ?? d.line + 1)) {
      r.t.forEach((x, i) => {
        if (
          r.t[i - 1]?.k !== '.' &&
          ![
            'worksheets',
            'range',
            'cells',
            'rows',
            'columns',
            'activeworkbook',
            'activesheet',
            'thisworkbook',
            'worksheetfunction'
          ].includes(x.k)
        )
          return
        members.push({
          mi: d.mi,
          line: r.line,
          col: x.col,
          label: x.text,
          signature: signatures.get(x.k) ?? (refusal ? 'Unverified' : 'Local field'),
          source: modules[d.mi].visible[r.line].trim()
        })
      })
    }
  return {entry: modules[p.mi].name + '.' + p.label, members, refusal, refusals}
}
