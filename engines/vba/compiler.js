import {block} from './ranges.js'
import {analyze} from './analyze.js'
import {empty} from './workbook.js'
import {val, defaults, num, str} from './values.js'
import {functions, constants, aggregates} from './library.js'
function declarations(t) {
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
export function compile(modules, id, a = analyze(modules), graph = new Map()) {
  if (graph.has(id)) return graph.get(id)
  const p = a.procs.find(d => d.id === id)
  if (!p) throw Error('Select a procedure')
  const m = modules[p.mi],
    rows = a.rows[p.mi],
    code = [],
    slots = new Map(),
    stack = []
  let units = 0
  const bad = (r, x) => {
    throw Error(
      `Unsupported ${x?.text || m.visible[r.line].trim() || 'syntax'} at ${modules[r.mi].name}:${r.line + 1}:${(x?.col || 0) + 1}–${(x?.col || 0) + (x?.text.length || m.visible[r.line].length)}`
    )
  }
  const h = rows[p.line].t,
    params = []
  let j = ['public', 'private'].includes(h[0]?.k) ? 1 : 0,
    ret = 'variant'
  const eat = k => h[j]?.k === k && !!++j,
    want = k => {
      if (!eat(k)) bad(rows[p.line])
    },
    type = () => {
      const k = h[j++]?.k
      if (!defaults.has(k)) bad(rows[p.line])
      return k
    }
  if (m.kind !== 'Standard' || !p.end || !['sub', 'function'].includes(p.kind)) bad(rows[p.line])
  want(p.kind)
  j++
  if (eat('('))
    if (!eat(')')) {
      do {
        const optional = eat('optional'),
          byRef = !eat('byval')
        if (byRef) eat('byref')
        const x = h[j++]
        if (x?.type !== 'id' || x.def == null || slots.has(x.k)) bad(rows[p.line])
        const array = eat('(')
        if (array) {
          want(')')
          if (!byRef || optional) bad(rows[p.line])
        }
        let kind = 'variant'
        if (eat('as')) {
          const object = {worksheet: 'sheet', range: 'range'}[h[j]?.k]
          if (object) {
            if (array || optional) bad(rows[p.line])
            kind = object
            j++
          } else kind = type()
        }
        let fallback = null
        if (optional) {
          if (eat('=')) {
            const d = h[j++]
            fallback =
              d?.k === 'true' || d?.k === 'false'
                ? val('Boolean', d.k === 'true')
                : /^\d+(\.\d+)?$/.test(d?.text)
                  ? num(+d.text)
                  : d?.text?.startsWith('"')
                    ? str(d.text.slice(1, -1).replaceAll('""', '"'))
                    : bad(rows[p.line])
          } else if (kind !== 'variant') fallback = defaults.get(kind)
          else bad(rows[p.line])
        }
        params.push({name: x.k, byRef, kind, fallback, array})
        slots.set(x.k, {id: x.def, kind, array, dynamic: array, lo: 0, values: array ? [] : [defaults.get(kind)]})
      } while (eat(','))
      want(')')
    }
  if (p.kind === 'function') {
    if (eat('as')) ret = type()
    if (slots.has(p.k)) bad(rows[p.line])
    slots.set(p.k, {id: p.id, kind: ret, lo: 0, values: [defaults.get(ret)]})
  }
  if (j !== h.length || (!graph.size && (p.kind !== 'sub' || params.length))) bad(rows[p.line])
  if (rows[p.end].t.map(x => x.k).join(' ') !== 'end ' + p.kind) bad(rows[p.end])
  const unit = {p, code, slots, params}
  graph.set(id, unit)
  for (const r of rows)
    if (r.t[0]?.k === '#' || r.t.some(x => x.k === 'declare') || (r.t[0]?.k === 'option' && r.t[1]?.k !== 'explicit'))
      bad(r)
  function fieldsFor(type, r) {
    const matches = modules
      .map((m, i) => (m.kind === 'Class' && m.name.toLowerCase() === type.k ? i : -1))
      .filter(i => i >= 0)
    if (matches.length !== 1) bad(r, type)
    const fields = new Map()
    for (const row of a.rows[matches[0]]) {
      const t = row.t
      if (!t.length || t.map(x => x.k).join(' ') === 'option explicit') continue
      if (
        t.length !== 4 ||
        t[0].k !== 'public' ||
        t[1].type !== 'id' ||
        t[2].k !== 'as' ||
        !defaults.has(t[3].k) ||
        fields.has(t[1].k) ||
        ++units > 8192
      )
        bad(row, t[0])
      fields.set(t[1].k, {kind: t[3].k, values: [defaults.get(t[3].k)]})
    }
    return fields
  }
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
  const withs = [],
    host = ['worksheets', 'sheets', 'activesheet', 'thisworkbook', 'range', 'cells', 'font', 'interior']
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
  const labels = new Map()
  for (const r of statements) {
    if (r.t[0].k === 'label') {
      if (stack.length || labels.has(r.t[0].name)) bad(r, r.t[0])
      labels.set(r.t[0].name, code.length)
      continue
    }
    const t = r.t.flatMap((x, j) => {
      const y = r.t[j - 1]
      return x.k === '.' && (!y || y.line !== x.line || y.col + y.text.length < x.col || y.k === '(')
        ? [...(withs.at(-1) ?? bad(r, x)).map(z => ({...z, col: x.col, line: x.line})), x]
        : [x]
    })
    let multi = 0
    if (
      t[0].k === 'application' &&
      t[1]?.k === '.' &&
      ['screenupdating', 'enableevents', 'displayalerts', 'calculation', 'statusbar', 'cutcopymode'].includes(
        t[2]?.k
      ) &&
      t[3]?.k === '=' &&
      t.length === 5 &&
      (['true', 'false'].includes(t[4].k) || /^xl[a-z]+$/.test(t[4].k) || t[4].text.startsWith('"'))
    )
      continue
    if (t.length === 1 && t[0].k === 'doevents') continue
    if (t[0].k === 'with') {
      const prefix = t.slice(1)
      if (
        (!host.includes(prefix[0]?.k) && slots.get(prefix[0]?.k)?.kind !== 'sheet') ||
        prefix.some(z => z.type === 'id' && !host.includes(z.k) && slots.get(z.k)?.kind !== 'sheet')
      )
        bad(r, t[0])
    }
    if (t[0].k === 'end' && t[1]?.k === 'with' && t.length === 2) {
      if (!withs.pop()) bad(r, t[0])
      continue
    }
    let i = 0
    const peek = () => t[i]?.k,
      take = k => (peek() === k ? (i++, true) : false),
      need = k => {
        if (!take(k)) bad(r, t[i])
      },
      next = () => t[i++] || bad(r),
      literal = () => {
        const x = next()
        if (x.type !== 'string') bad(r, x)
        return x.text.slice(1, -1).replaceAll('""', '"')
      }
    const span = {
        mi: p.mi,
        line: r.line + 1,
        col: t[0].col + 1,
        end: t.findLast(x => x.line === r.line).col + t.findLast(x => x.line === r.line).text.length
      },
      emit = (op, data = {}) => code.push({op, span, ...data})
    const proc = x => {
      const d = x?.type === 'id' && a.defs[x.def]
      return d && ['sub', 'function'].includes(d.kind) ? d : null
    }
    const qualified = () => {
      if (t[i + 1]?.k !== '.' || slots.has(peek())) return null
      const d = a.procs.find(
        x =>
          modules[x.mi].name.toLowerCase() === peek() &&
          x.label.toLowerCase() === t[i + 2]?.k &&
          ['sub', 'function'].includes(x.kind)
      )
      if (d && d.mi !== p.mi && a.rows[d.mi][d.line].t[0].k === 'private') bad(r, t[i + 2])
      return d
    }
    function sheetSource() {
      let sheet = null
      const book = take('thisworkbook')
      if (book) need('.')
      if (take('worksheets') || take('sheets')) {
        need('(')
        sheet = literal()
        need(')')
      } else if (book || !take('activesheet')) bad(r, t[0])
      return sheet
    }
    function call(d, bare) {
      const u = compile(modules, d.id, a, graph),
        args = []
      const one = () => {
        const forced = peek() === '(',
          param = u.params[args.length]
        if (!param) bad(r, t[i])
        if (param.kind === 'sheet' || param.kind === 'range') {
          if (slots.get(peek())?.kind === param.kind && (!t[i + 1] || [',', ')'].includes(t[i + 1].k))) {
            args.push({...param, object: next().k, ref: param.byRef && !forced})
            return
          }
          if (forced) bad(r, t[0])
          if (param.kind === 'sheet') args.push({...param, sheetName: sheetSource()})
          else {
            if (!isCell()) bad(r, t[i])
            args.push({...param, range: cell(true)})
          }
          return
        }
        if (param.array) {
          const x = next(),
            s = slots.get(x?.k)
          if (forced || !s?.array || s.kind !== param.kind) bad(r, t[0])
          args.push({...param, array: x.k, name: param.name})
          return
        }
        const e = expr(),
          ref = param.byRef && !forced && e.op === 'local' && !slots.get(e.name).const
        if (ref && (e.field || slots.get(e.name).kind !== param.kind)) bad(r, t[i - 1])
        args.push({e, ref, ...param})
      }
      if (bare) {
        if (peek())
          do one()
          while (take(','))
      } else if (take('('))
        if (!take(')')) {
          do one()
          while (take(','))
          need(')')
        }
      while (args.length < u.params.length && u.params[args.length].fallback)
        args.push({...u.params[args.length], e: u.params[args.length].fallback, ref: false})
      if (args.length !== u.params.length) bad(r, t[0])
      return {op: 'call', u, args}
    }
    const shift = () => {
      if (peek() !== '.' || t[i + 1]?.k !== 'offset') return null
      i += 2
      need('(')
      const down = expr()
      need(',')
      const across = expr()
      need(')')
      return [down, across]
    }
    const isDict = () => slots.get(peek())?.kind === 'dict'
    function entry() {
      const name = next().k
      if (take('(')) return keyed(name)
      need('.')
      const word = next()?.k
      if (word === 'count') return {op: 'dictcount', name}
      if (word !== 'item' && word !== 'exists') bad(r, t[i - 1])
      need('(')
      const node = keyed(name)
      return word === 'exists' ? {...node, op: 'exists'} : node
    }
    function keyed(name) {
      const key = expr()
      need(')')
      return {op: 'entry', name, key}
    }
    const isMember = () => slots.get(peek())?.kind === 'range'
    function member() {
      const name = next().k,
        offset = shift()
      need('.')
      if (['row', 'column', 'address'].includes(peek())) return {op: 'meta', name, offset, what: next().k}
      need('value')
      return {op: 'member', name, offset}
    }
    function location() {
      const x = next(),
        slot = slots.get(x.k)
      if (!slot || slot.id !== x.def) bad(r, x)
      let index
      if (slot.array) {
        need('(')
        index = expr()
        need(')')
      }
      let field
      if (slot.fields) {
        need('.')
        const f = next()
        if (!slot.fields.has(f.k)) bad(r, f)
        field = f.k
      }
      return {op: 'local', name: x.k, index, field}
    }
    function cell(bare) {
      let sheet, ref, row, col
      let sheetVar
      const book = take('thisworkbook')
      if (book) need('.')
      if (take('worksheets') || take('sheets')) {
        need('(')
        sheet = literal()
        need(')')
        need('.')
      } else if (book) bad(r, t[0])
      else if (take('activesheet')) need('.')
      else if (slots.get(peek())?.kind === 'sheet') {
        sheetVar = next().k
        need('.')
      }
      let refs, shape, dyn
      if (take('range')) {
        need('(')
        const save = i,
          pair = () => {
            need('(')
            const down = expr()
            need(',')
            const across = expr()
            need(')')
            return [down, across]
          }
        if (take('cells')) {
          const from = pair()
          if (take(',')) {
            need('cells')
            dyn = {op: 'corners', from, to: pair()}
          } else i = save
        }
        if (!dyn) {
          const arg = t[i],
            e = expr()
          if (e.type === 'String') {
            try {
              ;({ref, refs, shape} = block(e.value))
            } catch {
              bad(r, arg)
            }
          } else dyn = e
        }
      } else {
        need('cells')
        need('(')
        row = expr()
        need(',')
        col = expr()
      }
      need(')')
      let end, resize
      if (peek() === '.' && t[i + 1]?.k === 'end') {
        i += 2
        need('(')
        end = next()?.k
        if (!['xlup', 'xldown', 'xltoleft', 'xltoright'].includes(end)) bad(r, t[0])
        need(')')
      }
      const offset = shift()
      if (peek() === '.' && t[i + 1]?.k === 'resize') {
        i += 2
        need('(')
        const h = expr()
        need(',')
        const w = expr()
        need(')')
        resize = [h, w]
      }
      const moved = end || offset || resize
      if (moved && refs) bad(r, t[0])
      const node = {sheet, sheetVar, row, col, ref, dyn, end, offset, resize, refs, shape}
      if (bare) {
        if (!ref && !dyn && !row) bad(r, t[0])
        return {...node, refs: dyn || moved || !ref ? null : (refs ?? [ref])}
      }
      if (peek() === '.' && ['row', 'column', 'address'].includes(t[i + 1]?.k)) {
        i++
        return {op: 'prop', what: next().k, range: node}
      }
      if (peek() === '.' && ['count', 'rows', 'columns'].includes(t[i + 1]?.k)) {
        i++
        const what = next().k
        if (what !== 'count') {
          need('.')
          need('count')
        }
        return {op: 'extent', what, range: node}
      }
      const dotted = take('.'),
        clear = dotted && take('clearcontents')
      if (dotted && !clear && !take('value2')) need('value')
      if (refs) multi++
      return {op: 'cell', end, resize, sheet, sheetVar, row, col, ref, refs, shape, clear, offset, dyn}
    }
    const isCell = () =>
      ['worksheets', 'sheets', 'activesheet', 'thisworkbook', 'range', 'cells'].includes(peek()) ||
      slots.get(peek())?.kind === 'sheet'
    function atom() {
      const x = t[i]
      if (!x) bad(r)
      if (take('(')) {
        const e = expr()
        need(')')
        return e
      }
      if (Object.hasOwn(functions, peek()) && t[i + 1]?.k === '(' && t[i].def == null && !slots.has(peek())) {
        const name = next().k,
          args = []
        need('(')
        do args.push(expr())
        while (take(','))
        need(')')
        const [min, max] = functions[name]
        if (args.length < min || args.length > max) bad(r, t[0])
        return {op: 'fn', name, args}
      }
      if (take('-')) return {op: '-', left: num(0), right: expr(10)}
      if (take('not')) return {op: 'not', value: expr(3)}
      if (x.type === 'string') return str(literal())
      if (x.type === 'number') {
        i++
        if (!Number.isFinite(+x.k)) bad(r, x)
        return num(+x.k)
      }
      if (take('true') || take('false')) return val('Boolean', x.k === 'true')
      if (take('null')) return val('Null', null)
      if (take('empty')) return empty
      if (take('cverr')) {
        need('(')
        const n = next()
        if (!/^\d{1,5}$/.test(n.k)) bad(r, n)
        need(')')
        return val('Error', +n.k)
      }
      if (take('err')) {
        need('.')
        need('number')
        return {op: 'err'}
      }
      if (slots.get(peek())?.kind === 'sheet' && t[i + 2]?.k === 'name') {
        const sheet = next().k
        i += 2
        return {op: 'sheetname', sheet}
      }
      if (peek() === 'activesheet' && t[i + 2]?.k === 'name') {
        i += 3
        return {op: 'sheetname'}
      }
      if ((peek() === 'worksheets' || peek() === 'sheets') && t[i + 2]?.k === 'count') {
        i += 3
        return {op: 'sheetcount'}
      }
      if (peek() === 'join' && t[i + 1]?.k === '(' && t[i].def == null) {
        i += 2
        const name = next()?.k
        if (!slots.get(name)?.array) bad(r, t[0])
        const sep = take(',') ? expr() : str(' ')
        need(')')
        return {op: 'join', name, sep}
      }
      const lead =
          slots.get(peek())?.kind === 'sheet' || peek() === 'activesheet'
            ? 2
            : (peek() === 'worksheets' || peek() === 'sheets') && t[i + 3]?.k === ')'
              ? 5
              : 0,
        axis = t[i + lead]?.k
      if ((axis === 'rows' || axis === 'columns') && t[i + lead + 1]?.k === '.' && t[i + lead + 2]?.k === 'count') {
        i += lead + 3
        return num(axis === 'rows' ? 1048576 : 16384)
      }
      if (isDict()) return entry()
      if (isCell()) return cell()
      if (isMember()) return member()
      if ((peek() === 'ubound' || peek() === 'lbound') && t[i + 1]?.k === '(' && t[i].def == null) {
        const upper = next().k === 'ubound'
        need('(')
        const name = next()?.k
        if (!slots.get(name)?.array) bad(r, t[0])
        need(')')
        return {op: 'bound', name, upper}
      }
      if (Object.hasOwn(constants, peek()) && t[i].def == null && !slots.has(peek())) return str(constants[next().k])
      const skip = peek() === 'application' && t[i + 1]?.k === '.' ? 2 : 0
      const direct = skip === 2 && Object.hasOwn(aggregates, t[i + 2]?.k)
      if (direct || t[i + skip]?.k === 'worksheetfunction') {
        i += direct ? 2 : skip + 1
        if (!direct) need('.')
        const name = next().k
        if (['match', 'vlookup', 'countif', 'sumif'].includes(name)) {
          const area = () => {
              if (!isCell()) bad(r, t[i])
              return cell(true)
            },
            exact = () => {
              need(',')
              const mode = next()?.k
              if (mode !== '0' && mode !== 'false') bad(r, t[0])
            },
            node = {op: 'lookup', name}
          need('(')
          if (name === 'match' || name === 'vlookup') {
            node.key = expr()
            need(',')
            node.range = area()
            if (name === 'vlookup') {
              need(',')
              node.column = expr()
            }
            exact()
          } else {
            node.range = area()
            need(',')
            node.key = expr()
            if (name === 'sumif' && take(',')) node.sum = area()
          }
          need(')')
          return node
        }
        if (!Object.hasOwn(aggregates, name)) bad(r, t[i - 1])
        need('(')
        if (!isCell()) bad(r, t[i])
        const range = cell(true)
        need(')')
        return {op: 'aggregate', name, range}
      }
      const other = qualified()
      if (other) {
        if (other.kind !== 'function') bad(r, x)
        i += 3
        return call(other)
      }
      const d = proc(x)
      if (d?.kind === 'function' && !(d.id === p.id && t[i + 1]?.k !== '(')) {
        i++
        return call(d)
      }
      const e = location()
      if (slots.get(e.name).collection) {
        need('.')
        need('count')
        e.op = 'count'
      }
      return e
    }
    function expr(min = 1) {
      let left = atom()
      while (true) {
        const prec =
          {
            or: 1,
            and: 2,
            '=': 4,
            '<>': 4,
            '<': 4,
            '>': 4,
            '<=': 4,
            '>=': 4,
            like: 4,
            '&': 5,
            '+': 6,
            '-': 6,
            mod: 7,
            '\\': 8,
            '*': 9,
            '/': 9,
            '^': 11
          }[peek()] ?? 0
        if (prec < min) return left
        left = {op: next().k, left, right: expr(prec + 1)}
      }
    }
    function literalToken(x) {
      return (
        /^\d/.test(x.k) ||
        x.text.startsWith('"') ||
        ['true', 'false', 'rgb', '(', ')', ',', '-', '+'].includes(x.k) ||
        /^(vb|xl)[a-z]+$/.test(x.k)
      )
    }
    function formatting() {
      if (![...host, 'columns', 'rows'].includes(t[0].k) && slots.get(t[0].k)?.kind !== 'range') return false
      let depth = 0,
        equals = -1,
        property = false
      for (const [j, x] of t.entries()) {
        if (x.k === '(') depth++
        else if (x.k === ')') depth--
        else if (!depth && x.k === '=' && equals < 0) equals = j
        else if (
          !depth &&
          x.k === '.' &&
          equals < 0 &&
          [
            'font',
            'interior',
            'borders',
            'numberformat',
            'columnwidth',
            'rowheight',
            'horizontalalignment',
            'verticalalignment',
            'wraptext'
          ].includes(t[j + 1]?.k)
        )
          property = true
      }
      const target = equals < 0 ? t : t.slice(0, equals)
      if (target.some(x => ['sub', 'function'].includes(a.defs[x.def]?.kind))) return false
      if (equals >= 0) return property && equals + 1 < t.length && t.slice(equals + 1).every(literalToken)
      return t.at(-2)?.k === '.' && ['autofit', 'clearformats'].includes(t.at(-1).k)
    }
    const method = (() => {
      let depth = 0
      for (const [j, x] of t.entries()) {
        if (x.k === '(') depth++
        else if (x.k === ')') depth--
        else if (!depth && x.k === '.' && ['copy', 'delete'].includes(t[j + 1]?.k)) return t[j + 1].k
      }
      return null
    })()
    function withTarget() {
      const book = take('thisworkbook')
      if (book) need('.')
      let sheet = false
      if (take('worksheets') || take('sheets')) {
        need('(')
        literal()
        need(')')
        sheet = true
      } else if (book) bad(r, t[0])
      else if (take('activesheet')) sheet = true
      else if (slots.get(peek())?.kind === 'sheet') {
        i++
        sheet = true
      }
      if (!sheet || take('.')) {
        if (peek() !== 'range' && peek() !== 'cells') bad(r, t[i] ?? t[0])
        cell(true)
        if (take('.') && !take('font') && !take('interior')) bad(r, t[i - 1])
      }
    }
    if (t[0].k === 'with') {
      i = 1
      withTarget()
      if (i !== t.length) bad(r, t[i])
      withs.push(t.slice(1))
    } else if (formatting()) {
      i = t.length
      emit('skip', {})
    } else if (method === 'copy') {
      if (!isCell()) bad(r, t[0])
      const source = cell(true)
      need('.')
      need('copy')
      if (take('destination')) {
        need(':')
        need('=')
      }
      if (!isCell()) bad(r, t[0])
      emit('copy', {source, target: cell(true)})
    } else if (method === 'delete') {
      const at = t.findIndex((x, j) => x.k === 'rows' && t[j + 1]?.k === '(')
      if (at >= 0 && at <= 2) {
        const sheetVar = at === 2 && slots.get(t[0].k)?.kind === 'sheet' ? t[0].k : undefined
        if (at && !sheetVar) bad(r, t[0])
        i = at + 1
        need('(')
        const row = expr()
        need(')')
        need('.')
        need('delete')
        emit('rowdelete', {sheetVar, row})
      } else {
        if (!isCell()) bad(r, t[0])
        const range = cell(true)
        need('.')
        need('entirerow')
        need('.')
        need('delete')
        emit('rowdelete', {range})
      }
    } else if (
      peek() === 'dim' &&
      t[2]?.k === 'as' &&
      ['range', 'worksheet', 'object'].includes(t[3]?.k) &&
      t.length === 4
    ) {
      if (slots.has(t[1].k)) bad(r, t[1])
      slots.set(t[1].k, {
        id: t[1].def,
        global: r.global,
        kind: {range: 'range', worksheet: 'sheet', object: 'dict'}[t[3].k],
        lo: 0,
        values: [null]
      })
      i = 4
    } else if (peek() === 'for' && t[1]?.k === 'each') {
      i += 2
      const name = next().k,
        slot = slots.get(name)
      need('in')
      let source
      if (slot?.kind === 'sheet' && ['worksheets', 'sheets'].includes(peek()) && i + 1 === t.length) {
        i++
        source = {all: true}
      } else if (slot?.kind === 'range' && isCell()) source = {range: cell(true)}
      else if (slots.get(peek())?.kind === 'dict' && t[i + 2]?.k === 'keys') {
        if (slot?.kind !== 'variant' || slot.array) bad(r, t[0])
        source = {dict: next().k}
        i += 2
      } else {
        const array = next()?.k
        if (slot?.kind !== 'variant' || slot.array || !slots.get(array)?.array) bad(r, t[0])
        source = {array}
      }
      stack.push(code.length)
      emit('each', {dest: {op: 'local', name}, ...source})
    } else if (take('set')) {
      const x = next(),
        slot = slots.get(x?.k)
      if (withs.length || !slot || slot.id !== x.def || !['range', 'sheet', 'dict'].includes(slot.kind)) bad(r, t[0])
      need('=')
      if (slot.kind === 'dict') {
        need('createobject')
        need('(')
        if (literal().toLowerCase() !== 'scripting.dictionary') bad(r, t[0])
        need(')')
        emit('newdict', {name: x.k})
      } else if (slot.kind === 'range') {
        if (!isCell()) bad(r, t[i])
        emit('setrange', {name: x.k, range: cell(true)})
      } else emit('setsheet', {name: x.k, sheet: sheetSource()})
    } else if (slots.get(peek())?.dynamic && t[i + 1]?.k === '=' && t[i + 2]?.k === 'split') {
      const x = next()
      i += 2
      if (!['string', 'variant'].includes(slots.get(x.k).kind)) bad(r, x)
      need('(')
      const text = expr()
      need(',')
      const sep = expr()
      need(')')
      emit('split', {name: x.k, text, sep})
    } else if (qualified()) {
      const d = qualified()
      i += 3
      emit('call', {value: call(d, true)})
    } else if (isDict() && t[1]?.k === '.' && ['add', 'remove', 'removeall'].includes(t[2]?.k)) {
      const name = next().k
      i++
      const what = next().k
      let key, value
      if (what !== 'removeall') key = expr()
      if (what === 'add') {
        need(',')
        value = expr()
      }
      emit('dictop', {name, what, key, value})
    } else if (take('call')) {
      let d = qualified()
      if (d) i += 3
      else d = proc(next())
      if (!d) bad(r, t[1])
      emit('call', {value: call(d)})
    } else if (proc(t[0]) && t[1]?.k !== '=') {
      const d = proc(next())
      emit('call', {value: call(d, true)})
    } else if (take('exit')) {
      const word = peek()
      if (word === 'for' || word === 'do') {
        i++
        const loop = stack.findLast(x => (word === 'for' ? typeof x === 'number' : x.loop === 'do'))
        if (loop == null) bad(r, t[0])
        emit('jump')
        ;(word === 'for' ? (code[loop].exits ??= []) : loop.exits).push(code.length - 1)
      } else {
        need(p.kind)
        emit('exit')
      }
    } else if (peek() === 'do' || peek() === 'while') {
      const word = next().k,
        block = {loop: word, start: code.length, test: null, exits: []}
      const mode = word === 'while' ? 'while' : take('while') ? 'while' : take('until') ? 'until' : null
      if (mode) {
        emit('if', {value: expr(), until: mode === 'until'})
        block.test = code.length - 1
      }
      stack.push(block)
    } else if (peek() === 'loop' || peek() === 'wend') {
      const word = next().k,
        block = stack.pop()
      if (block?.loop !== (word === 'wend' ? 'while' : 'do')) bad(r, t[0])
      const mode = word === 'loop' ? (take('while') ? 'while' : take('until') ? 'until' : null) : null
      if (mode) {
        if (block.test != null) bad(r, t[0])
        emit('if', {value: expr(), until: mode === 'while', else: block.start})
      } else emit('jump', {to: block.start})
      if (block.test != null) code[block.test].else = code.length
      for (const j of block.exits) code[j].to = code.length
    } else if (take('dim')) {
      const x = next()
      if (
        x.type !== 'id' ||
        slots.has(x.k) ||
        x.def == null ||
        ['range', 'cells', 'worksheets', 'err', 'debug', 'cverr'].includes(x.k)
      )
        bad(r, x)
      let dynamic = false,
        array = false,
        lo = 0,
        hi = 0,
        kind = 'variant',
        collection = false,
        fields
      if (take('(')) {
        array = true
        if (take(')')) {
          dynamic = true
          hi = -1
        } else {
          hi = +next().k
          if (take('to')) {
            lo = hi
            hi = +next().k
          }
          need(')')
          if (!Number.isInteger(lo) || !Number.isInteger(hi) || lo > hi || hi > 4096) bad(r, x)
        }
      }
      if (take('as')) {
        if (take('new')) {
          if (array) bad(r, x)
          if (take('collection')) collection = true
          else fields = fieldsFor(next(), r)
        } else kind = next().k
      }
      if (!defaults.has(kind) || (units += hi - lo + 1) > 8192) bad(r, x)
      slots.set(x.k, {
        id: x.def,
        global: r.global,
        kind,
        array,
        dynamic,
        lo,
        collection,
        fields,
        values: collection ? [] : Array(hi - lo + 1).fill(defaults.get(kind))
      })
      emit('dim')
    } else if (take('debug')) {
      need('.')
      need('print')
      const items = [expr()],
        seps = []
      while (peek() === ';' || peek() === ',') {
        seps.push(next().k)
        if (!peek()) bad(r, t[0])
        items.push(expr())
      }
      emit('print', {value: seps.length ? {op: 'printline', items, seps} : items[0]})
    } else if (take('on')) {
      need('error')
      const resume = take('resume')
      let label
      if (resume) need('next')
      else {
        need('goto')
        if (!take('0')) label = next()?.k ?? bad(r, t[0])
      }
      emit('handler', {resume, label})
    } else if (take('goto')) emit('jump', {label: next()?.k ?? bad(r, t[0])})
    else if (take('resume')) {
      const word = peek() ? next().k : null
      emit('resume', {next: word === 'next', label: word === 'next' ? undefined : (word ?? undefined)})
    } else if (take('redim')) {
      const preserve = take('preserve'),
        x = next(),
        slot = slots.get(x?.k)
      if (!slot?.dynamic || slot.id !== x.def) bad(r, t[0])
      need('(')
      let lo = num(0),
        hi = expr()
      if (take('to')) {
        lo = hi
        hi = expr()
      }
      need(')')
      emit('redim', {name: x.k, lo, hi, preserve})
    } else if (take('for')) {
      const dest = location()
      if (dest.index || !['integer', 'long'].includes(slots.get(dest.name).kind)) bad(r)
      need('=')
      const start = expr()
      if (slots.get(dest.name)?.const || ['range', 'sheet'].includes(slots.get(dest.name)?.kind)) bad(r, t[0])
      need('to')
      const limit = expr(),
        step = take('step') ? expr() : num(1)
      stack.push(code.length)
      emit('for', {dest, start, limit, step})
    } else if (take('next')) {
      const begin = stack.pop()
      if (typeof begin !== 'number') bad(r)
      if (peek()) need(code[begin].dest.name)
      code[begin].end = code.length
      emit('next', {begin})
      for (const j of code[begin].exits ?? []) code[j].to = code.length
    } else if (take('select')) {
      need('case')
      const value = expr()
      emit('select', {value})
      stack.push({loop: 'select', at: code.length - 1, test: null, exits: [], seen: false})
    } else if (take('case')) {
      const block = stack.at(-1)
      if (block?.loop !== 'select' || block.other) bad(r, t[0])
      if (block.seen) {
        emit('jump')
        block.exits.push(code.length - 1)
        code[block.test].else = code.length
      }
      block.seen = true
      if (take('else')) {
        block.other = true
        block.test = null
      } else {
        const sel = {op: 'selected', at: block.at},
          test = (op, right) => ({op, left: sel, right})
        let value = null
        do {
          let one
          if (take('is')) {
            const op = next().k
            if (!['=', '<>', '<', '>', '<=', '>='].includes(op)) bad(r, t[i - 1])
            one = test(op, expr())
          } else {
            const low = expr()
            one = take('to') ? {op: 'and', left: test('>=', low), right: test('<=', expr())} : test('=', low)
          }
          value = value ? {op: 'or', left: value, right: one} : one
        } while (take(','))
        emit('if', {value})
        block.test = code.length - 1
      }
    } else if (peek() === 'end' && t[1]?.k === 'select') {
      i += 2
      const block = stack.pop()
      if (block?.loop !== 'select') bad(r, t[0])
      if (block.test != null) code[block.test].else = code.length
      for (const j of block.exits) code[j].to = code.length
    } else if (take('const')) {
      do {
        const name = next()
        if (name?.type !== 'id' || slots.has(name.k)) bad(r, name)
        const kind = take('as') ? next().k : 'variant'
        if (!defaults.has(kind)) bad(r, name)
        need('=')
        const value = expr()
        if (!value.type) bad(r, name)
        slots.set(name.k, {id: name.def, kind, lo: 0, values: [defaults.get(kind)], const: true})
        emit('assign', {dest: {op: 'local', name: name.k}, value})
      } while (take(','))
    } else if (peek() === 'msgbox' && t[0].def == null && !slots.has('msgbox')) {
      i++
      emit('print', {value: expr()})
      if (take(',')) while (i < t.length && literalToken(t[i])) i++
    } else if (take('if')) {
      const value = expr()
      need('then')
      emit('if', {value})
      stack.push({test: code.length - 1, exits: []})
    } else if (peek() === 'elseif' || peek() === 'else') {
      const block = stack.at(-1),
        word = next().k
      if (typeof block !== 'object' || block.loop || block.test == null) bad(r, t[0])
      emit('jump')
      block.exits.push(code.length - 1)
      code[block.test].else = code.length
      if (word === 'else') block.test = null
      else {
        const value = expr()
        need('then')
        emit('if', {value})
        block.test = code.length - 1
      }
    } else if (peek() === 'end' && t[1]?.k === 'if') {
      i += 2
      const block = stack.pop()
      if (typeof block !== 'object' || block.loop) bad(r, t[0])
      if (block.test != null) code[block.test].else = code.length
      for (const j of block.exits) code[j].to = code.length
    } else if (slots.get(peek())?.collection) {
      const dest = location()
      need('.')
      need('add')
      emit('add', {dest, value: expr()})
    } else {
      const dest = isDict() ? entry() : isCell() ? cell() : isMember() ? member() : location()
      if (dest.clear) {
        if (multi !== (dest.refs ? 1 : 0)) bad(r)
        emit('clear', {dest})
      } else {
        if (
          slots.get(dest.name)?.const ||
          dest.op === 'lastrow' ||
          dest.op === 'meta' ||
          dest.op === 'extent' ||
          dest.op === 'exists' ||
          dest.op === 'dictcount'
        )
          bad(r, t[0])
        need('=')
        const value = expr()
        if (
          multi !== (dest.refs ? 1 : 0) + (dest.refs && value.refs ? 1 : 0) ||
          value.clear ||
          (value.refs && value.shape !== dest.shape)
        )
          bad(r, t[0])
        emit('assign', {dest, value})
      }
    }
    if (i !== t.length) bad(r, t[i])
    if (stack.at(-1)?.loop === 'select' && !stack.at(-1).seen && t[0].k !== 'select') bad(r, t[0])
    if (multi && !['assign', 'clear'].includes(code.at(-1)?.op)) bad(r, t[0])
  }
  if (stack.length || withs.length) bad(rows[p.end])
  for (const c of code)
    if (c.label != null) {
      if (!labels.has(c.label)) bad(rows[p.end])
      c.to = labels.get(c.label)
    }
  return unit
}
