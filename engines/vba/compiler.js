import {analyze} from './analyze.js'

import {val, defaults, num, str} from './values.js'

import {logicalLines} from './logical.js'
import {addModuleScope} from './scope.js'
import {createParser} from './parser.js'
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
  const statements = logicalLines(p, m, rows, bad)
  const withs = [],
    host = ['worksheets', 'sheets', 'activesheet', 'thisworkbook', 'range', 'cells', 'font', 'interior']
  addModuleScope({a, p, rows, statements, slots, bad})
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
    const cursor = {i: 0, multi: 0}
    const {
      peek,
      proc,
      qualified,
      sheetSource,
      call,
      isDict,
      entry,
      isMember,
      member,
      location,
      cell,
      isCell,
      expr,
      take,
      need,
      next,
      literal,
      emit
    } = createParser({a, modules, p, r, t, slots, code, graph, bad, compile, cursor})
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
        cursor.i++
        sheet = true
      }
      if (!sheet || take('.')) {
        if (peek() !== 'range' && peek() !== 'cells') bad(r, t[cursor.i] ?? t[0])
        cell(true)
        if (take('.') && !take('font') && !take('interior')) bad(r, t[cursor.i - 1])
      }
    }
    if (t[0].k === 'with') {
      cursor.i = 1
      withTarget()
      if (cursor.i !== t.length) bad(r, t[cursor.i])
      withs.push(t.slice(1))
    } else if (formatting()) {
      cursor.i = t.length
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
        cursor.i = at + 1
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
      cursor.i = 4
    } else if (peek() === 'for' && t[1]?.k === 'each') {
      cursor.i += 2
      const name = next().k,
        slot = slots.get(name)
      need('in')
      let source
      if (slot?.kind === 'sheet' && ['worksheets', 'sheets'].includes(peek()) && cursor.i + 1 === t.length) {
        cursor.i++
        source = {all: true}
      } else if (slot?.kind === 'range' && isCell()) source = {range: cell(true)}
      else if (slots.get(peek())?.kind === 'dict' && t[cursor.i + 2]?.k === 'keys') {
        if (slot?.kind !== 'variant' || slot.array) bad(r, t[0])
        source = {dict: next().k}
        cursor.i += 2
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
        if (!isCell()) bad(r, t[cursor.i])
        emit('setrange', {name: x.k, range: cell(true)})
      } else emit('setsheet', {name: x.k, sheet: sheetSource()})
    } else if (slots.get(peek())?.dynamic && t[cursor.i + 1]?.k === '=' && t[cursor.i + 2]?.k === 'split') {
      const x = next()
      cursor.i += 2
      if (!['string', 'variant'].includes(slots.get(x.k).kind)) bad(r, x)
      need('(')
      const text = expr()
      need(',')
      const sep = expr()
      need(')')
      emit('split', {name: x.k, text, sep})
    } else if (qualified()) {
      const d = qualified()
      cursor.i += 3
      emit('call', {value: call(d, true)})
    } else if (isDict() && t[1]?.k === '.' && ['add', 'remove', 'removeall'].includes(t[2]?.k)) {
      const name = next().k
      cursor.i++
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
      if (d) cursor.i += 3
      else d = proc(next())
      if (!d) bad(r, t[1])
      emit('call', {value: call(d)})
    } else if (proc(t[0]) && t[1]?.k !== '=') {
      const d = proc(next())
      emit('call', {value: call(d, true)})
    } else if (take('exit')) {
      const word = peek()
      if (word === 'for' || word === 'do') {
        cursor.i++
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
            if (!['=', '<>', '<', '>', '<=', '>='].includes(op)) bad(r, t[cursor.i - 1])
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
      cursor.i += 2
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
      cursor.i++
      emit('print', {value: expr()})
      if (take(',')) while (cursor.i < t.length && literalToken(t[cursor.i])) cursor.i++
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
      cursor.i += 2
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
        if (cursor.multi !== (dest.refs ? 1 : 0)) bad(r)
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
          cursor.multi !== (dest.refs ? 1 : 0) + (dest.refs && value.refs ? 1 : 0) ||
          value.clear ||
          (value.refs && value.shape !== dest.shape)
        )
          bad(r, t[0])
        emit('assign', {dest, value})
      }
    }
    if (cursor.i !== t.length) bad(r, t[cursor.i])
    if (stack.at(-1)?.loop === 'select' && !stack.at(-1).seen && t[0].k !== 'select') bad(r, t[0])
    if (cursor.multi && !['assign', 'clear'].includes(code.at(-1)?.op)) bad(r, t[0])
  }
  if (stack.length || withs.length) bad(rows[p.end])
  for (const c of code)
    if (c.label != null) {
      if (!labels.has(c.label)) bad(rows[p.end])
      c.to = labels.get(c.label)
    }
  return unit
}
