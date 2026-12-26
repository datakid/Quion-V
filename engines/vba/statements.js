import {defaults, num} from './values.js'

export function statementRules({
  t,
  r,
  cursor,
  host,
  slots,
  a,
  take,
  need,
  literal,
  bad,
  peek,
  cell,
  withs,
  emit,
  isCell,
  expr,
  next,
  stack,
  code,
  sheetSource,
  qualified,
  call,
  isDict,
  proc,
  p,
  fieldsFor,
  budget,
  entry,
  isMember,
  member,
  location
}) {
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
  return [
    {
      name: 'with',
      when: () => t[0].k === 'with',
      run: () => {
        cursor.i = 1
        withTarget()
        if (cursor.i !== t.length) bad(r, t[cursor.i])
        withs.push(t.slice(1))
      }
    },
    {
      name: 'formatting',
      when: () => formatting(),
      run: () => {
        cursor.i = t.length
        emit('skip', {})
      }
    },
    {
      name: 'copy',
      when: () => method === 'copy',
      run: () => {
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
      }
    },
    {
      name: 'delete',
      when: () => method === 'delete',
      run: () => {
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
      }
    },
    {
      name: 'dim',
      when: () =>
        peek() === 'dim' && t[2]?.k === 'as' && ['range', 'worksheet', 'object'].includes(t[3]?.k) && t.length === 4,
      run: () => {
        if (slots.has(t[1].k)) bad(r, t[1])
        slots.set(t[1].k, {
          id: t[1].def,
          global: r.global,
          kind: {range: 'range', worksheet: 'sheet', object: 'dict'}[t[3].k],
          lo: 0,
          values: [null]
        })
        cursor.i = 4
      }
    },
    {
      name: 'for',
      when: () => peek() === 'for' && t[1]?.k === 'each',
      run: () => {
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
      }
    },
    {
      name: 'set',
      when: () => take('set'),
      run: () => {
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
      }
    },
    {
      name: 'split',
      when: () => slots.get(peek())?.dynamic && t[cursor.i + 1]?.k === '=' && t[cursor.i + 2]?.k === 'split',
      run: () => {
        const x = next()
        cursor.i += 2
        if (!['string', 'variant'].includes(slots.get(x.k).kind)) bad(r, x)
        need('(')
        const text = expr()
        need(',')
        const sep = expr()
        need(')')
        emit('split', {name: x.k, text, sep})
      }
    },
    {
      name: 'qualified',
      when: () => qualified(),
      run: () => {
        const d = qualified()
        cursor.i += 3
        emit('call', {value: call(d, true)})
      }
    },
    {
      name: 'isDict',
      when: () => isDict() && t[1]?.k === '.' && ['add', 'remove', 'removeall'].includes(t[2]?.k),
      run: () => {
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
      }
    },
    {
      name: 'call',
      when: () => take('call'),
      run: () => {
        let d = qualified()
        if (d) cursor.i += 3
        else d = proc(next())
        if (!d) bad(r, t[1])
        emit('call', {value: call(d)})
      }
    },
    {
      name: 'proc',
      when: () => proc(t[0]) && t[1]?.k !== '=',
      run: () => {
        const d = proc(next())
        emit('call', {value: call(d, true)})
      }
    },
    {
      name: 'exit',
      when: () => take('exit'),
      run: () => {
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
      }
    },
    {
      name: 'do',
      when: () => peek() === 'do' || peek() === 'while',
      run: () => {
        const word = next().k,
          block = {loop: word, start: code.length, test: null, exits: []}
        const mode = word === 'while' ? 'while' : take('while') ? 'while' : take('until') ? 'until' : null
        if (mode) {
          emit('if', {value: expr(), until: mode === 'until'})
          block.test = code.length - 1
        }
        stack.push(block)
      }
    },
    {
      name: 'loop',
      when: () => peek() === 'loop' || peek() === 'wend',
      run: () => {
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
      }
    },
    {
      name: 'dim',
      when: () => take('dim'),
      run: () => {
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
        if (!defaults.has(kind) || (budget.units += hi - lo + 1) > 8192) bad(r, x)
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
      }
    },
    {
      name: 'debug',
      when: () => take('debug'),
      run: () => {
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
      }
    },
    {
      name: 'on',
      when: () => take('on'),
      run: () => {
        need('error')
        const resume = take('resume')
        let label
        if (resume) need('next')
        else {
          need('goto')
          if (!take('0')) label = next()?.k ?? bad(r, t[0])
        }
        emit('handler', {resume, label})
      }
    },
    {
      name: 'goto',
      when: () => take('goto'),
      run: () => {
        emit('jump', {label: next()?.k ?? bad(r, t[0])})
      }
    },
    {
      name: 'resume',
      when: () => take('resume'),
      run: () => {
        const word = peek() ? next().k : null
        emit('resume', {next: word === 'next', label: word === 'next' ? undefined : (word ?? undefined)})
      }
    },
    {
      name: 'redim',
      when: () => take('redim'),
      run: () => {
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
      }
    },
    {
      name: 'for',
      when: () => take('for'),
      run: () => {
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
      }
    },
    {
      name: 'next',
      when: () => take('next'),
      run: () => {
        const begin = stack.pop()
        if (typeof begin !== 'number') bad(r)
        if (peek()) need(code[begin].dest.name)
        code[begin].end = code.length
        emit('next', {begin})
        for (const j of code[begin].exits ?? []) code[j].to = code.length
      }
    },
    {
      name: 'select',
      when: () => take('select'),
      run: () => {
        need('case')
        const value = expr()
        emit('select', {value})
        stack.push({loop: 'select', at: code.length - 1, test: null, exits: [], seen: false})
      }
    },
    {
      name: 'case',
      when: () => take('case'),
      run: () => {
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
      }
    },
    {
      name: 'end',
      when: () => peek() === 'end' && t[1]?.k === 'select',
      run: () => {
        cursor.i += 2
        const block = stack.pop()
        if (block?.loop !== 'select') bad(r, t[0])
        if (block.test != null) code[block.test].else = code.length
        for (const j of block.exits) code[j].to = code.length
      }
    },
    {
      name: 'const',
      when: () => take('const'),
      run: () => {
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
      }
    },
    {
      name: 'msgbox',
      when: () => peek() === 'msgbox' && t[0].def == null && !slots.has('msgbox'),
      run: () => {
        cursor.i++
        emit('print', {value: expr()})
        if (take(',')) while (cursor.i < t.length && literalToken(t[cursor.i])) cursor.i++
      }
    },
    {
      name: 'if',
      when: () => take('if'),
      run: () => {
        const value = expr()
        need('then')
        emit('if', {value})
        stack.push({test: code.length - 1, exits: []})
      }
    },
    {
      name: 'elseif',
      when: () => peek() === 'elseif' || peek() === 'else',
      run: () => {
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
      }
    },
    {
      name: 'end',
      when: () => peek() === 'end' && t[1]?.k === 'if',
      run: () => {
        cursor.i += 2
        const block = stack.pop()
        if (typeof block !== 'object' || block.loop) bad(r, t[0])
        if (block.test != null) code[block.test].else = code.length
        for (const j of block.exits) code[j].to = code.length
      }
    },
    {
      name: 'get',
      when: () => slots.get(peek())?.collection,
      run: () => {
        const dest = location()
        need('.')
        need('add')
        emit('add', {dest, value: expr()})
      }
    },
    {
      name: 'assignment',
      when: () => true,
      run: () => {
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
    }
  ]
}
