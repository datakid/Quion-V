export function declarations(t) {
  const out = [[]]
  let depth = 0
  for (const x of t.slice(1)) {
    if (x.k === '(') depth++
    if (x.k === ')') depth--
    if (x.k === ',' && !depth) out.push([])
    else out.at(-1).push(x)
  }
  return out.map(part => [{...t[0], k: 'dim', text: 'Dim'}, ...part])
}
export function logicalLines(p, m, rows, bad) {
  const statements = []
  let joined = [],
    first = null
  for (const r of rows.slice(p.line + 1, p.end)) {
    const tail = /(^|\s)_\s*$/.test(m.visible[r.line]),
      cont = tail && r.t.at(-1)?.k === '_'
    if ((tail && r.tokens.at(-1)?.type === 'comment') || (!r.t.length && joined.length)) bad(r)
    if (!r.t.length) continue
    first ??= r
    joined.push(...r.t.slice(0, cont ? -1 : r.t.length).map(x => ({...x, line: r.line})))
    if (cont) continue
    joined = joined.filter((x, j) => x.k !== '$' || joined[j - 1]?.col + joined[j - 1]?.text.length !== x.col)
    const owner = k =>
      ['thisworkbook', 'activeworkbook'].includes(joined[k]?.k) &&
      joined[k + 1]?.k === '.' &&
      ['worksheets', 'sheets', 'activesheet'].includes(joined[k + 2]?.k)
    joined = joined.filter((_, j) => !owner(j) && !owner(j - 1))
    let part = [],
      n = 0
    for (const x of [...joined, null]) {
      if (x && (x.k !== ':' || joined[joined.indexOf(x) + 1]?.k === '=')) {
        part.push(x)
        continue
      }
      if (x && part.at(-1)?.k === 'then') bad(first, x)
      if (x && !n && part.length === 1 && part[0].type === 'id') {
        statements.push({mi: p.mi, line: part[0].line, t: [{...part[0], k: 'label', name: part[0].k}]})
        n++
        part = []
        continue
      }
      if (!part.length) continue
      if (n++ && part[0].k === 'dim') bad(first, part[0])
      const then = part.findIndex(y => y.k === 'then'),
        add = t => statements.push({mi: p.mi, line: t[0].line, t})
      if (part[0].k === 'if' && then > 0 && then < part.length - 1) {
        const rest = part.slice(then + 1),
          e = rest.findIndex(y => y.k === 'else'),
          yes = e < 0 ? rest : rest.slice(0, e),
          no = e < 0 ? null : rest.slice(e + 1),
          mark = (...k) => k.map(v => ({...part[0], k: v, text: v}))
        if (x || n > 1 || rest.some(y => y.k === 'if') || !yes.length || (no && !no.length)) bad(first, part[0])
        add(part.slice(0, then + 1))
        add(yes)
        if (no) {
          add(mark('else'))
          add(no)
        }
        add(mark('end', 'if'))
      } else if (part[0].k === 'dim' || part[0].k === 'static')
        declarations(part).forEach(d =>
          statements.push({mi: p.mi, line: d[0].line, t: d, global: part[0].k === 'static'})
        )
      else add(part)
      part = []
    }
    joined = []
    first = null
  }
  if (joined.length) bad(first)
  return statements
}
