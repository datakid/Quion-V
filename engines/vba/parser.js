import {block} from './ranges.js'

import {empty} from './workbook.js'
import {val, num, str} from './values.js'
import {functions, constants, aggregates} from './library.js'
export function createParser({a, modules, p, r, t, slots, code, graph, bad, compile, cursor}) {
  function widthOf(node) {
    if (node.width) return node.width
    const kind = node.op === 'local' && !node.field ? slots.get(node.name)?.kind : null
    return kind === 'integer' || kind === 'long' ? kind : null
  }
  function widen(node) {
    if (!['+', '-', '*'].includes(node.op)) return node
    const widths = [widthOf(node.left), widthOf(node.right)]
    if (widths[0] && widths[1]) node.width = widths.includes('long') ? 'long' : 'integer'
    return node
  }
  const peek = () => t[cursor.i]?.k,
    take = k => (peek() === k ? (cursor.i++, true) : false),
    need = k => {
      if (!take(k)) bad(r, t[cursor.i])
    },
    next = () => t[cursor.i++] || bad(r),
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
    if (t[cursor.i + 1]?.k !== '.' || slots.has(peek())) return null
    const d = a.procs.find(
      x =>
        modules[x.mi].name.toLowerCase() === peek() &&
        x.label.toLowerCase() === t[cursor.i + 2]?.k &&
        ['sub', 'function'].includes(x.kind)
    )
    if (d && d.mi !== p.mi && a.rows[d.mi][d.line].t[0].k === 'private') bad(r, t[cursor.i + 2])
    return d
  }
  function sheetSource() {
    let sheet = null
    const book = take('thisworkbook') || take('activeworkbook')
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
    let positional = 0,
      sawNamed = false
    const one = () => {
      const named = t[cursor.i + 1]?.k === ':' && t[cursor.i + 2]?.k === '='
      if (!named && sawNamed) bad(r, t[cursor.i])
      const index = named ? u.params.findIndex(x => x.name === peek()) : positional++
      if (named) {
        sawNamed = true
        cursor.i += 3
      }
      const forced = peek() === '(',
        param = u.params[index]
      if (!param || args[index]) bad(r, t[cursor.i])
      const place = value => (args[index] = value)
      if (param.kind === 'sheet' || param.kind === 'range') {
        if (slots.get(peek())?.kind === param.kind && (!t[cursor.i + 1] || [',', ')'].includes(t[cursor.i + 1].k))) {
          place({...param, object: next().k, ref: param.byRef && !forced})
          return
        }
        if (forced) bad(r, t[0])
        if (param.kind === 'sheet') place({...param, sheetName: sheetSource()})
        else {
          if (!isCell()) bad(r, t[cursor.i])
          place({...param, range: cell(true)})
        }
        return
      }
      if (param.array) {
        const x = next(),
          s = slots.get(x?.k)
        if (forced || !s?.array || s.kind !== param.kind) bad(r, t[0])
        place({...param, array: x.k, name: param.name})
        return
      }
      const e = expr(),
        ref = param.byRef && !forced && e.op === 'local' && !slots.get(e.name).const
      if (ref && (e.field || (param.kind !== 'variant' && slots.get(e.name).kind !== param.kind)))
        bad(r, t[cursor.i - 1])
      place({e, ref, ...param})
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
    u.params.forEach((param, index) => {
      if (args[index]) return
      if (!param.fallback) bad(r, t[0])
      args[index] = {...param, e: param.fallback, ref: false}
    })
    return {op: 'call', u, args}
  }
  const shift = () => {
    if (peek() !== '.' || t[cursor.i + 1]?.k !== 'offset') return null
    cursor.i += 2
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
    if (word !== 'item' && word !== 'exists') bad(r, t[cursor.i - 1])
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
    if (['row', 'column', 'address'].includes(peek())) {
      const what = next().k
      return {op: 'meta', name, offset, what, absolute: addressFlags(what)}
    }
    need('value')
    return {op: 'member', name, offset}
  }
  const isMatrix = () => slots.get(peek())?.matrix && t[cursor.i + 1]?.k === '('
  function element() {
    const name = next().k
    need('(')
    const row = expr()
    need(',')
    const col = expr()
    need(')')
    return {op: 'element', name, first: row, second: col}
  }
  function addressFlags(what) {
    if (what !== 'address' || !take('(')) return [true, true]
    const flags = []
    do {
      const flag = next()?.k
      if (flag !== 'true' && flag !== 'false') bad(r, t[0])
      flags.push(flag === 'true')
    } while (take(','))
    need(')')
    return [flags[0], flags[1] ?? true]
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
    let sheetVar, sheetExpr
    const module = modules[p.mi]
    let own = module.kind === 'Document' && module.name.toLowerCase() !== 'thisworkbook' ? module.name : undefined
    const codeName = modules.find(m => m.kind === 'Document' && m.name.toLowerCase() === peek())
    if (codeName && peek() !== 'thisworkbook' && t[cursor.i + 1]?.k === '.') {
      own = codeName.name
      cursor.i += 2
    } else if (peek() === 'me' && own) cursor.i += 2
    else if (['activesheet', 'worksheets', 'sheets'].includes(peek()) || slots.get(peek())?.kind === 'sheet')
      own = undefined
    const book = take('thisworkbook') || take('activeworkbook')
    if (book) need('.')
    if (take('worksheets') || take('sheets')) {
      need('(')
      const key = expr()
      if (key.type === 'String') sheet = key.value
      else sheetExpr = key
      need(')')
      need('.')
    } else if (book) bad(r, t[0])
    else if (take('activesheet')) need('.')
    else if (slots.get(peek())?.kind === 'sheet') {
      sheetVar = next().k
      need('.')
    }
    let refs, shape, dyn
    let selected, inner
    if (isTable()) {
      const name = next().k
      cursor.i++
      if (next().k === 'databodyrange') selected = 'body:' + name
      else {
        need('(')
        const column = expr()
        need(')')
        need('.')
        need('databodyrange')
        selected = 'column:' + name
        inner = [column]
      }
    } else if (wholeRange()) {
      const name = next().k
      selected = 'var:' + name
      if (peek() === '.' && t[cursor.i + 1]?.k === 'cells' && t[cursor.i + 2]?.k === '(') {
        cursor.i += 3
        const down = expr()
        need(',')
        const across = expr()
        need(')')
        selected = 'first:' + name
        inner = [down, across].map(at => ({op: '-', left: at, right: num(1)}))
      }
    }
    if (peek() === 'selection' || peek() === 'activecell' || peek() === 'usedrange') selected = next().k
    if (selected) {
      dyn = null
    } else if (take('range')) {
      need('(')
      const save = cursor.i,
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
        } else cursor.i = save
      }
      if (!dyn) {
        const arg = t[cursor.i],
          e = expr()
        if (e.type === 'String' && !/^[a-z]{1,3}:[a-z]{1,3}$/i.test(e.value)) {
          try {
            ;({ref, refs, shape} = block(e.value))
          } catch {
            bad(r, arg)
          }
        } else dyn = e
      }
    } else if (
      peek() === 'cells' &&
      t[cursor.i + 1]?.k === '.' &&
      ['clear', 'clearcontents'].includes(t[cursor.i + 2]?.k)
    ) {
      cursor.i += 3
      return {op: 'cell', clear: true, all: true, sheet, sheetVar, sheetExpr}
    } else {
      need('cells')
      need('(')
      row = expr()
      need(',')
      col = expr()
    }
    if (!selected) need(')')
    let end, resize
    if (peek() === '.' && t[cursor.i + 1]?.k === 'end') {
      cursor.i += 2
      need('(')
      end = next()?.k
      if (!['xlup', 'xldown', 'xltoleft', 'xltoright'].includes(end)) bad(r, t[0])
      need(')')
    }
    let region
    if (peek() === '.' && t[cursor.i + 1]?.k === 'currentregion') {
      cursor.i += 2
      region = true
    }
    const column = selected?.startsWith('column:') ? inner[0] : undefined
    const offset = shift() ?? (column ? undefined : inner)
    if (peek() === '.' && t[cursor.i + 1]?.k === 'resize') {
      cursor.i += 2
      need('(')
      const h = expr()
      need(',')
      const w = expr()
      need(')')
      resize = [h, w]
    }
    let special
    if (peek() === '.' && t[cursor.i + 1]?.k === 'specialcells') {
      cursor.i += 2
      need('(')
      special = next()?.k
      if (!['xlcelltypeconstants', 'xlcelltypeblanks', 'xlcelltypeformulas'].includes(special)) bad(r, t[0])
      need(')')
    }
    const moved = end || region || offset || resize
    if (region && (offset || resize)) bad(r, t[0])
    if (refs && (end || region)) bad(r, t[0])
    if (refs && (offset || resize)) {
      dyn = str(refs[0] + ':' + refs.at(-1))
      ref = refs = shape = undefined
    }
    if (peek() === '.' && t[cursor.i + 1]?.k === 'cells' && t[cursor.i + 2]?.k !== '(' && t[cursor.i + 2]?.k !== '.')
      cursor.i += 2
    const node = {
      column,
      own,
      selected,
      sheet,
      sheetVar,
      sheetExpr,
      row,
      col,
      ref,
      dyn,
      end,
      region,
      special,
      offset,
      resize,
      refs,
      shape
    }
    if (bare) {
      if (!ref && !dyn && !row && !selected) bad(r, t[0])
      return {...node, refs: selected || dyn || moved || !ref ? null : (refs ?? [ref])}
    }
    if (peek() === '.' && ['row', 'column', 'address', 'hasformula'].includes(t[cursor.i + 1]?.k)) {
      cursor.i++
      const what = next().k
      return {op: 'prop', what, range: node, absolute: addressFlags(what)}
    }
    if (peek() === '.' && ['count', 'rows', 'columns'].includes(t[cursor.i + 1]?.k)) {
      cursor.i++
      const what = next().k
      if (what !== 'count') {
        need('.')
        need('count')
      }
      return {op: 'extent', what, range: node}
    }
    const dotted = take('.'),
      clear = dotted && (take('clearcontents') || take('clear'))
    const formula = dotted && !clear && (take('formular1c1') ? 'r1c1' : take('formula'))
    if (dotted && !clear && !formula && !take('value2')) need('value')
    if (refs) cursor.multi++
    return {
      op: 'cell',
      formula,
      own,
      column,
      selected,
      end,
      region,
      special,
      resize,
      sheet,
      sheetVar,
      sheetExpr,
      row,
      col,
      ref,
      refs,
      shape,
      clear,
      offset,
      dyn
    }
  }
  const wholeRange = () => {
    if (slots.get(peek())?.kind !== 'range') return false
    const following = t[cursor.i + 1]?.k
    const uses = [
      'rows',
      'columns',
      'count',
      'cells',
      'copy',
      'sort',
      'find',
      'clearcontents',
      'clear',
      'resize',
      'currentregion',
      'specialcells',
      'font',
      'interior',
      'formula',
      'hasformula'
    ]
    return (
      !following || following === ')' || following === ',' || (following === '.' && uses.includes(t[cursor.i + 2]?.k))
    )
  }
  const isTable = () => {
    if (slots.get(peek())?.kind !== 'table' || t[cursor.i + 1]?.k !== '.') return false
    const word = t[cursor.i + 2]?.k
    return (
      (word === 'databodyrange' && t[cursor.i + 3]?.k !== 'is') ||
      (word === 'listcolumns' && t[cursor.i + 3]?.k === '(')
    )
  }
  const isCell = () =>
    isTable() ||
    ['me'].includes(peek()) ||
    modules.some(m => m.kind === 'Document' && m.name.toLowerCase() === peek() && t[cursor.i + 1]?.k === '.') ||
    wholeRange() ||
    [
      'worksheets',
      'sheets',
      'activesheet',
      'thisworkbook',
      'activeworkbook',
      'range',
      'cells',
      'selection',
      'usedrange',
      'activecell'
    ].includes(peek()) ||
    slots.get(peek())?.kind === 'sheet'
  function atom() {
    const x = t[cursor.i]
    if (!x) bad(r)
    if (take('(')) {
      const e = expr()
      need(')')
      return e
    }
    if (
      Object.hasOwn(functions, peek()) &&
      t[cursor.i + 1]?.k === '(' &&
      t[cursor.i].def == null &&
      !slots.has(peek())
    ) {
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
    if (take('-')) return widen({op: '-', left: {...num(0), width: 'integer'}, right: expr(10)})
    if (take('not')) return {op: 'not', value: expr(3)}
    if (x.type === 'string') return str(literal())
    if (x.type === 'number') {
      cursor.i++
      if (!Number.isFinite(+x.k)) bad(r, x)
      const literalNode = num(+x.k)
      if (/^\d+$/.test(x.k) && literalNode.value <= 2147483647)
        literalNode.width = literalNode.value <= 32767 ? 'integer' : 'long'
      return literalNode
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
      if (take('description')) return {op: 'errText'}
      need('number')
      return {op: 'err'}
    }
    if (slots.get(peek())?.kind === 'sheet' && t[cursor.i + 2]?.k === 'name') {
      const sheet = next().k
      cursor.i += 2
      return {op: 'sheetname', sheet}
    }
    if (peek() === 'activesheet' && t[cursor.i + 2]?.k === 'name') {
      cursor.i += 3
      return {op: 'sheetname'}
    }
    if ((peek() === 'worksheets' || peek() === 'sheets') && t[cursor.i + 2]?.k === 'count') {
      cursor.i += 3
      return {op: 'sheetcount'}
    }
    if (peek() === 'join' && t[cursor.i + 1]?.k === '(' && t[cursor.i].def == null) {
      cursor.i += 2
      const name = next()?.k
      if (!slots.get(name)?.array) bad(r, t[0])
      const sep = take(',') ? expr() : str(' ')
      need(')')
      return {op: 'join', name, sep}
    }
    const lead =
        slots.get(peek())?.kind === 'sheet' || peek() === 'activesheet'
          ? 2
          : (peek() === 'worksheets' || peek() === 'sheets') && t[cursor.i + 3]?.k === ')'
            ? 5
            : 0,
      axis = t[cursor.i + lead]?.k
    if (
      (axis === 'rows' || axis === 'columns') &&
      t[cursor.i + lead + 1]?.k === '.' &&
      t[cursor.i + lead + 2]?.k === 'count'
    ) {
      cursor.i += lead + 3
      return num(axis === 'rows' ? 1048576 : 16384)
    }
    if (
      ['range', 'table'].includes(slots.get(peek())?.kind) &&
      t[cursor.i + 1]?.k === 'is' &&
      t[cursor.i + 2]?.k === 'nothing'
    ) {
      const name = peek()
      cursor.i += 3
      return {op: 'isnothing', name}
    }
    if (slots.get(peek())?.kind === 'table' && !isTable()) {
      const name = next().k
      need('.')
      if (take('databodyrange')) {
        need('is')
        need('nothing')
        return {op: 'emptytable', name}
      }
      const what = next()?.k
      if (what !== 'listcolumns' && what !== 'listrows') bad(r, t[0])
      need('.')
      need('count')
      return {op: 'tablecount', name, what}
    }
    if (isDict()) return entry()
    if (isCell()) return cell()
    if (isMember()) return member()
    if (isMatrix()) return element()
    if ((peek() === 'ubound' || peek() === 'lbound') && slots.get(t[cursor.i + 2]?.k)?.matrix) {
      const upper = next().k === 'ubound'
      need('(')
      const name = next().k
      const dimension = take(',') ? expr() : num(1)
      need(')')
      return {op: 'extentOf', name, upper, dimension}
    }
    if ((peek() === 'ubound' || peek() === 'lbound') && t[cursor.i + 1]?.k === '(' && t[cursor.i].def == null) {
      const upper = next().k === 'ubound'
      need('(')
      const name = next()?.k
      if (!slots.get(name)?.array) bad(r, t[0])
      need(')')
      return {op: 'bound', name, upper}
    }
    if ((peek() === 'date' || peek() === 'now') && t[cursor.i].def == null && !slots.has(peek())) {
      cursor.i++
      if (take('(')) need(')')
      return {op: 'today'}
    }
    if (Object.hasOwn(constants, peek()) && t[cursor.i].def == null && !slots.has(peek())) {
      const constant = constants[next().k]
      return typeof constant === 'number' ? num(constant) : str(constant)
    }
    if ((peek() === 'inputbox' || peek() === 'msgbox') && t[cursor.i + 1]?.k === '(' && t[cursor.i].def == null) {
      const kind = next().k
      need('(')
      const args = [expr()]
      while (take(',')) args.push(expr())
      need(')')
      return {op: 'ask', kind, prompt: args[0]}
    }
    const skip = peek() === 'application' && t[cursor.i + 1]?.k === '.' ? 2 : 0
    const direct =
      skip === 2 && (Object.hasOwn(aggregates, t[cursor.i + 2]?.k) || ['match', 'vlookup'].includes(t[cursor.i + 2]?.k))
    if (direct || t[cursor.i + skip]?.k === 'worksheetfunction') {
      cursor.i += direct ? 2 : skip + 1
      if (!direct) need('.')
      const name = next().k
      if (name === 'trim') {
        need('(')
        const value = expr()
        need(')')
        return {op: 'fn', name: 'sheettrim', args: [value]}
      }
      if (['match', 'vlookup', 'countif', 'sumif', 'countifs', 'sumifs'].includes(name)) {
        const area = () => {
            if (!isCell()) bad(r, t[cursor.i])
            return cell(true)
          },
          exact = () => {
            need(',')
            const mode = next()?.k
            if (mode !== '0' && mode !== 'false') bad(r, t[0])
          },
          node = {op: 'lookup', name, soft: direct}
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
          if (name === 'sumifs') {
            node.sum = area()
            need(',')
          }
          node.range = area()
          need(',')
          node.key = expr()
          if (name === 'sumif' && take(',')) node.sum = area()
          node.more = []
          while (name.endsWith('ifs') && take(',')) {
            const range = area()
            need(',')
            node.more.push([range, expr()])
          }
        }
        need(')')
        return node
      }
      if (name === 'round' || name === 'roundup' || name === 'rounddown') {
        need('(')
        const value = expr()
        need(',')
        const digits = expr()
        need(')')
        return {op: 'rounding', name, value, digits}
      }
      if (!Object.hasOwn(aggregates, name)) bad(r, t[cursor.i - 1])
      need('(')
      const parts = []
      do {
        const save = cursor.i
        if (isCell()) {
          const range = cell(true)
          if (peek() === ',' || peek() === ')') {
            parts.push({range})
            continue
          }
          cursor.i = save
        }
        parts.push({value: expr()})
      } while (take(','))
      need(')')
      return {op: 'aggregate', name, parts}
    }
    const other = qualified()
    if (other) {
      if (other.kind !== 'function') bad(r, x)
      cursor.i += 3
      return call(other)
    }
    const d = proc(x)
    if (d?.kind === 'function' && !(d.id === p.id && t[cursor.i + 1]?.k !== '(')) {
      cursor.i++
      return call(d)
    }
    if (slots.get(peek())?.collection) {
      const name = next().k
      if (take('(')) return item(name)
      need('.')
      if (take('count')) return {op: 'count', name}
      need('item')
      need('(')
      return item(name)
    }
    const e = location()
    if (slots.get(e.name).collection) {
      need('.')
      need('count')
      e.op = 'count'
    }
    return e
  }
  function item(name) {
    const position = expr()
    need(')')
    return {op: 'item', name, position}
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
      left = widen({op: next().k, left, right: expr(prec + 1)})
    }
  }
  return {
    peek,
    isMatrix,
    element,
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
  }
}
