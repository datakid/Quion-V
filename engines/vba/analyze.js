export const key = s => s.toLowerCase()
const keywords = new Set(
  'public private friend static sub function property get let set end if then else elseif for each in next while wend do loop until with select case to step exit call byval byref optional dim as new const option explicit on error resume goto declare ptrsafe lib long integer boolean string double variant object true false null empty nothing not and or mod return redim preserve'.split(
    ' '
  )
)
export function lex(line) {
  const tokens = []
  for (const m of line.matchAll(/'[^\n]*|"(?:[^"]|"")*"|[\p{L}_][\p{L}\p{M}\p{N}_]*|\d+(?:\.\d+)?|<>|<=|>=|\S/giu)) {
    let text = m[0],
      k = key(text),
      type = keywords.has(k)
        ? 'keyword'
        : text.startsWith("'")
          ? 'comment'
          : text.startsWith('"')
            ? 'string'
            : /^\d/.test(k)
              ? 'number'
              : /^[\p{L}_]/u.test(k)
                ? 'id'
                : 'op'
    if (k === 'rem' && (!tokens.length || tokens.at(-1).k === ':')) {
      tokens.push({type: 'comment', text: line.slice(m.index), col: m.index})
      break
    }
    tokens.push({type, text, k, col: m.index})
  }
  return tokens
}
const rules = [
  [
    'Auto-run',
    /^(auto_open|auto_close|workbook_open|workbook_beforeclose|worksheet_(change|activate)|document_open)$/i
  ],
  ['Shell', /^(shell|shellexecute|wscript)$/i],
  ['Object creation', /^(createobject|getobject)$/i],
  ['External API', /^declare$/i],
  [
    'File access',
    /^(open|kill|mkdir|rmdir|filecopy|filelen|freefile|chdir|dir|filesystemobject|createtextfile|opentextfile)$/i
  ],
  ['Registry', /^(savesetting|getsetting|deletesetting|regread|regwrite)$/i],
  ['Network', /^(xmlhttp|winhttp|urldownloadtofile|followhyperlink|hyperlinks|connect)$/i]
]
export function analyze(modules) {
  const defs = [],
    calls = [],
    lint = [],
    findings = [],
    rows = [],
    procs = []
  let count = 0
  modules.forEach((m, mi) => {
    let proc = null,
      level = 0
    if (!m.visible.some(l => /^\s*option explicit\s*(?:'.*)?$/i.test(l)))
      lint.push({mi, line: 0, label: 'Missing Option Explicit'})
    rows.push(
      m.visible.map((s, line) => {
        const tokens = lex(s),
          t = tokens.filter(x => x.type !== 'comment'),
          k = t.map(x => x.k),
          first = k[0],
          start = ['private', 'public', 'friend', 'static'].includes(first) ? 1 : 0
        if ((count += tokens.length + 1) > 120000) throw Error('Unsupported: analysis limit')
        const loc = (x, label) => ({mi, line, col: x?.col || 0, length: x?.text.length || 1, label})
        const define = (x, kind, scope, access = 'private') => {
          const d = {...loc(x, x.text), kind, scope, access, k: x.k, id: defs.length, refs: []}
          defs.push(d)
          x.def = d.id
          return d
        }
        if (['sub', 'function', 'property'].includes(k[start])) {
          const i = start + (k[start] === 'property' ? 2 : 1)
          if (proc) lint.push(loc(t[0], 'Missing procedure end'))
          if (t[i]) {
            proc = define(t[i], k[start], null, start ? first : 'public')
            procs.push(proc)
            for (let j = i + 2; j < t.length && k[j] !== ')'; j++)
              if (t[j].type === 'id' && ['(', ',', 'byref', 'byval', 'optional'].includes(k[j - 1]))
                define(t[j], 'parameter', proc.id)
          }
        } else if (['dim', 'const', 'static'].includes(first) || (start && t[1]?.type === 'id')) {
          if (t[1]) {
            define(t[1], 'variable', proc?.id ?? null, first)
            if (!k.includes('as')) lint.push(loc(t[1], 'Implicit Variant: ' + t[1].text))
          }
          let depth = 0
          for (const [j, x] of t.entries()) {
            if (x.k === '(') depth++
            if (x.k === ')') depth--
            if (x.k === ',' && !depth && t[j + 1]?.type === 'id') define(t[j + 1], 'variable', proc?.id ?? null, first)
          }
        }
        for (let i = 0; i < t.length; i++) {
          const x = t[i]
          let rule = rules.find(([, re]) => re.test(x.text))?.[0]
          if (x.type === 'string')
            rule = /https?:|xmlhttp|winhttp/i.test(x.text)
              ? 'Network'
              : /filesystemobject|[a-z]:\\/i.test(x.text)
                ? 'File access'
                : /hkey_|hkcu|hklm/i.test(x.text)
                  ? 'Registry'
                  : null
          if (rule) findings.push({...loc(x, rule), text: x.text, module: m.name})
          if (['range', 'cells'].includes(x.k) && k[i - 1] !== '.') lint.push(loc(x, 'Implicit active sheet'))
          if (['activate', 'select'].includes(x.k) && k[i - 1] === '.') lint.push(loc(x, 'Selection-dependent access'))
        }
        if (/^(end|next|else|elseif|wend|loop)$/.test(first)) level = Math.max(0, level - 1)
        const formatted = s.trim() ? '    '.repeat(level) + s.trim() : ''
        if (
          ['function', 'sub', 'property'].includes(k[start]) ||
          /^(for|while|do|with|else)$/.test(first) ||
          k.at(-1) === 'then'
        )
          level = Math.min(32, level + 1)
        const row = {mi, line, tokens, t, scope: proc?.id, formatted}
        if (first === 'end' && ['sub', 'function', 'property'].includes(k[1]) && proc) {
          proc.end = line
          proc = null
        }
        return row
      })
    )
    if (proc) lint.push({...proc, label: 'Missing End ' + proc.kind})
  })
  const index = new Map()
  for (const d of defs) {
    const list = index.get(d.k) || []
    if (list.some(a => a.mi === d.mi && a.scope === d.scope)) lint.push({...d, label: 'Duplicate: ' + d.label})
    list.push(d)
    index.set(d.k, list)
  }
  for (const {mi, line, t, scope} of rows.flat())
    t.forEach((x, i) => {
      if (x.type !== 'id' || x.def != null) return
      const member = t[i - 1]?.k === '.',
        list = index.get(x.k) || [],
        loc = {mi, line, col: x.col, length: x.text.length}
      let matches = member ? [] : list.filter(d => d.mi === mi && d.scope === scope)
      if (!matches.length && !member) matches = list.filter(d => d.mi === mi && d.scope === null)
      if (!matches.length && !member)
        matches = list.filter(d => d.scope === null && d.access === 'public' && modules[d.mi].kind === 'Standard')
      if (member && i >= 2 && t[i - 2].type === 'id' && t[i - 2].def == null && t[i - 3]?.k !== '.') {
        const qualifiers = modules
          .map((m, j) => (key(m.name) === t[i - 2].k && m.kind === 'Standard' ? j : -1))
          .filter(j => j >= 0)
        if (qualifiers.length === 1)
          matches = list.filter(
            d => d.scope === null && d.mi === qualifiers[0] && (d.mi === mi || d.access === 'public')
          )
      }
      const d = matches.length === 1 ? matches[0] : null
      if (d) {
        x.def = d.id
        d.refs.push(loc)
      }
      if (scope == null) return
      if (!d && i === 0 && t[1]?.k === '=') lint.push({...loc, label: 'Undeclared or unresolved: ' + x.text})
      if (
        d
          ? ['function', 'sub', 'property'].includes(d.kind) && t[i + 1]?.k !== '='
          : member || i === 0 || t[i + 1]?.k === '(' || t[i - 1]?.k === 'call'
      )
        calls.push({...loc, label: defs[scope].label + ' → ' + x.text + (d ? '' : ' · unresolved'), target: d?.id})
    })
  for (const d of defs) if (d.kind === 'variable' && !d.refs.length) lint.push({...d, label: 'Unused: ' + d.label})
  return {rows, defs, calls, lint, findings, procs}
}
export function rename(a, m, d, name) {
  if (
    !d ||
    d.kind !== 'variable' ||
    d.scope == null ||
    !/^v[A-Za-z]\w{0,38}$/.test(name) ||
    a.defs.some(x => x.k === key(name)) ||
    a.rows.flat().some(r => r.t.some(t => t.k === key(name)))
  )
    throw Error('Choose a local variable and a unique name starting with v and a letter.')
  const p = a.defs[d.scope],
    lines = [...m.visible],
    rows = a.rows[d.mi]
  if (
    !p.end ||
    p.kind !== 'sub' ||
    keywords.has(key(name)) ||
    a.defs.filter(x => x.scope === d.scope && x.k === d.k).length !== 1 ||
    !/^\s*end\s+sub\s*$/i.test(lines[p.end]) ||
    rows.some(r => r.t[0]?.k === '#') ||
    !/^\s*(?:(?:public|private)\s+)?sub\s+\w+\s*\(\s*\)\s*$/i.test(lines[p.line])
  )
    throw Error('Unsafe procedure scope')
  for (const r of rows.slice(p.line + 1, p.end)) {
    if (!r.t.length) continue
    if (
      !/^\s*(?:dim\s+\w+\s+as\s+(?:long|integer|string|boolean|double)|\w+\s*=\s*(?:\w+|"(?:[^"]|"")*")(?:\s*[+*-]\s*\w+)*)\s*(?:'.*)?$/i.test(
        lines[r.line]
      ) ||
      r.t.some(t => t.type === 'id' && a.defs[t.def]?.scope !== d.scope)
    )
      throw Error('Ambiguous edit at line ' + (r.line + 1))
    for (const x of [...r.t].reverse())
      if (x.def === d.id) {
        const l = lines[r.line]
        lines[r.line] = l.slice(0, x.col) + name + l.slice(x.col + x.text.length)
      }
  }
  return lines
}
