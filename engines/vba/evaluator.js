import {shiftFormula, fromR1C1} from './formulas.js'
import {dateFunctions} from './dates.js'
import {empty, address} from './workbook.js'
import {val, fault, cast, bank, compare, like, number, num, str, text} from './values.js'
import {numbers, aggregates, apply} from './library.js'
import {block, columnOf, split, jump} from './ranges.js'

const descriptions = {
  5: 'Invalid procedure call or argument',
  6: 'Overflow',
  9: 'Subscript out of range',
  11: 'Division by zero',
  13: 'Type mismatch',
  91: 'Object variable or With block variable not set',
  94: 'Invalid use of Null',
  457: 'This key is already associated with an element of this collection'
}
export function createEvaluator({run, frame, limits, depth, invoke}) {
  const {book, account} = run
  function at(e) {
    const slot = frame.get(e.name),
      s = e.field ? slot.fields.get(e.field) : slot,
      index = e.index ? read(e.index).value : 0
    if (!Number.isInteger(index)) fault(13)
    const j = e.index ? index - s.lo : (s.base ?? 0)
    if (!Number.isInteger(j) || j < 0 || j >= s.values.length) fault(9)
    return [s, j]
  }
  function local(e, v) {
    const [s, j] = at(e)
    if (v) s.values[j] = cast(s.kind, v)
    return s.values[j]
  }
  function sheetNamed(sheet) {
    const name = sheet ?? book.active
    if (!book.sheets.has(name)) fault(9)
    return name
  }
  function single(source) {
    const range = resolve(source),
      refs = range.refs ?? [range.ref]
    const block = refs.length > 1 ? refs[0] + ':' + refs.at(-1) : undefined
    return {
      block,
      sheet: range.sheet ?? book.active,
      ref: refs[0] ?? address(read(range.row).value, read(range.col).value)
    }
  }
  function region(name, ref) {
    const cells = book.sheets.get(name)
    if (!cells) fault(9)
    const filled = [...cells].filter(([, v]) => v.type !== 'Empty' || v.formula != null).map(([key]) => split(key))
    let [top, left] = split(ref)
    let bottom = top
    let right = left
    for (let grown = true; grown; ) {
      grown = false
      for (const [y, x] of filled) {
        if (y < top - 1 || y > bottom + 1 || x < left - 1 || x > right + 1) continue
        if (y >= top && y <= bottom && x >= left && x <= right) continue
        top = Math.min(top, y)
        bottom = Math.max(bottom, y)
        left = Math.min(left, x)
        right = Math.max(right, x)
        grown = true
      }
    }
    return block(address(top, left) + ':' + address(bottom, right))
  }
  function columns(name, text) {
    const cells = book.sheets.get(name)
    if (!cells) fault(9)
    const [from, to] = text
      .toUpperCase()
      .split(':')
      .map(c => columnOf(str(c)))
    let last = 1
    for (const [key, v] of cells) {
      const [y, x] = split(key)
      if ((v.type !== 'Empty' || v.formula != null) && x >= Math.min(from, to) && x <= Math.max(from, to))
        last = Math.max(last, y)
    }
    return block(address(1, from) + ':' + address(last, to))
  }
  function chosen(e) {
    const found = resolve({...e, special: null}, true)
    const name = found.sheet ?? book.active
    const cells = book.sheets.get(name)
    const refs = found.refs ?? [found.ref]
    if (!cells || refs.length < 2) throw Error('Unsupported SpecialCells on a single cell')
    const refsKept = refs.filter(ref => {
      const cell = cells.get(ref)
      const filled = cell && (cell.type !== 'Empty' || cell.formula != null)
      if (e.special === 'xlcelltypeblanks') return !filled
      return filled && (cell.formula != null) === (e.special === 'xlcelltypeformulas')
    })
    if (!refsKept.length) fault(1004)
    return {...found, special: null, list: true, shape: '0x0', ref: refsKept[0], refs: refsKept}
  }
  function resolve(e, clip) {
    if (e.special) return chosen(e)
    if (e.op === 'member') return e
    if (
      !(e.row || e.end || e.region || e.offset || e.resize || e.dyn || e.sheetVar || e.sheetExpr || e.selected || e.own)
    )
      return e
    const found = locate(e, clip)
    if (!(found.row || found.end || found.region || found.offset || found.resize)) return found
    let ref = found.ref ?? address(read(found.row).value, columnOf(read(found.col)))
    if (found.end) ref = jump(book, found.sheet ?? book.active, ref, found.end)
    let [top, left] = split(ref)
    if (found.offset) {
      const [down, across] = found.offset.map(x => read(x).value)
      top += down
      left += across
    }
    ref = address(top, left)
    let box = found.region ? region(found.sheet ?? book.active, ref) : {ref}
    if (found.resize) {
      const [h, w] = found.resize.map(x => read(x).value)
      if (!Number.isInteger(h) || !Number.isInteger(w) || h < 1 || w < 1) fault(5)
      box = block(ref + ':' + address(top + h - 1, left + w - 1))
    }
    return {
      ...found,
      row: null,
      col: null,
      end: null,
      region: null,
      offset: null,
      resize: null,
      refs: undefined,
      shape: undefined,
      ...box
    }
  }
  function sheetByKey(key) {
    if (typeof key.value === 'string') return key.value
    const name = [...book.sheets.keys()][key.value - 1]
    if (!name) fault(9)
    return name
  }
  function locate(e, clip) {
    if (/^(var|first):/.test(e.selected)) {
      const [use, name] = e.selected.split(':')
      const at = frame.get(name).values[0]
      if (!at) fault(91)
      const whole = at.block ?? at.ref
      e = {...e, selected: null, sheet: at.sheet, dyn: str(use === 'first' ? whole.split(':')[0] : whole)}
    }
    if (e.own) {
      const sheet = run.codeNames.get(e.own.toLowerCase())
      if (!sheet) throw Error('Unsupported sheet code name ' + e.own)
      if (!/^(var|first):/.test(e.selected)) e = {...e, sheet, own: undefined}
    }
    if (e.selected?.startsWith('body:') || e.selected?.startsWith('column:')) {
      const [use, name] = e.selected.split(':')
      const table = tableOf(name)
      const [top, left] = split(table.from)
      const [bottom, right] = split(table.to)
      const first = top + table.header
      const last = bottom - table.totals
      if (last < first) fault(91)
      let at = use === 'column' ? read(e.column).value : null
      if (typeof at === 'string') {
        const cells = book.sheets.get(table.sheet)
        const wanted = at.toLowerCase()
        const found = table.header
          ? Array.from({length: right - left + 1}, (_, k) => cells.get(address(top, left + k))?.value).findIndex(
              value => String(value ?? '').toLowerCase() === wanted
            )
          : -1
        if (found < 0) fault(9)
        at = found + 1
      }
      if (at !== null && (!Number.isInteger(at) || at < 1 || left + at - 1 > right)) fault(9)
      const from = address(first, at === null ? left : left + at - 1)
      const to = address(last, at === null ? right : left + at - 1)
      e = {...e, selected: null, own: undefined, sheet: table.sheet, dyn: str(from + ':' + to)}
    }
    if (e.selected === 'usedrange') {
      const sheet = e.sheetVar
        ? frame.get(e.sheetVar).values[0]
        : e.sheetExpr
          ? sheetByKey(read(e.sheetExpr))
          : (e.sheet ?? book.active)
      const cells = book.sheets.get(sheet)
      if (!cells) fault(9)
      const filled = [...cells].filter(([, v]) => v.type !== 'Empty' || v.formula != null).map(([key]) => split(key))
      const rows = filled.length ? filled.map(([y]) => y) : [1]
      const cols = filled.length ? filled.map(([, x]) => x) : [1]
      run.approximated.push(run.current)
      const used = address(Math.min(...rows), Math.min(...cols)) + ':' + address(Math.max(...rows), Math.max(...cols))
      e = {...e, selected: null, sheetVar: null, sheetExpr: null, sheet, dyn: str(used)}
    }
    if (e.selected) {
      const selection = run.selection
      if (!selection) throw Error('Unsupported ' + e.selected + ' before any Select')
      const address = e.selected === 'activecell' ? selection.text.split(':')[0] : selection.text
      e = {...e, selected: null, sheet: selection.sheet, dyn: str(address)}
    }
    if (e.sheetExpr) e = {...e, sheet: sheetByKey(read(e.sheetExpr)), sheetExpr: null}
    if (e.sheetVar) {
      const sheet = frame.get(e.sheetVar).values[0]
      if (sheet == null) throw Error('Unsupported unset worksheet')
      e = {...e, sheet, sheetVar: null}
    }
    if (!e.dyn) return e
    const corner = x => address(read(x[0]).value, columnOf(read(x[1]))),
      v = e.dyn.op === 'corners' ? str(corner(e.dyn.from) + ':' + corner(e.dyn.to)) : read(e.dyn)
    if (v.type !== 'String') throw Error('Unsupported Range address')
    const whole = /^[a-z]{1,3}:[a-z]{1,3}$/i.test(v.value)
    if (whole && !clip) throw Error('Unsupported whole-column use')
    const found = whole ? columns(e.sheet ?? book.active, v.value) : block(v.value)
    if (found.refs && e.offset) {
      const [down, across] = e.offset.map(x => read(x).value)
      const moved = at => {
        const [y, x] = split(at)
        return address(y + down, x + across)
      }
      return {...e, dyn: null, offset: null, ...block(moved(found.refs[0]) + ':' + moved(found.refs.at(-1)))}
    }
    return {...e, dyn: null, ...found}
  }
  function entered(v) {
    if (v?.type !== 'String') return v
    if (v.value === '') return empty
    return /^-?\d{1,15}$/.test(v.value) ? num(Number(v.value)) : v
  }
  function formulaCell(e, v) {
    const stored = book.sheets.get(e.sheet ?? book.active)?.get(e.ref)
    if (v === undefined)
      return str(stored?.formula != null ? '=' + stored.formula : stored && stored.type !== 'Empty' ? text(stored) : '')
    if (v.type !== 'String' || !v.value.startsWith('=')) return book.cell(e.sheet, e.ref, entered(v), run.current)
    const [row, column] = split(e.ref)
    const [top, left] = split(e.anchor ?? e.ref)
    const formula = shiftFormula(v.value.slice(1), row - top, column - left)
    return book.cell(e.sheet, e.ref, {type: 'Uncached', value: null, formula}, run.current)
  }
  function cell(e, v) {
    e = resolve(e)
    if (e.refs) throw Error('Unsupported multi-cell value')
    if (e.formula) {
      if (e.formula !== 'r1c1') return formulaCell(e, v)
      if (v?.type !== 'String') throw Error('Unsupported FormulaR1C1 use')
      return formulaCell({...e, formula: true, anchor: e.ref}, str(fromR1C1(v.value, ...split(e.ref))))
    }
    return book.cell(e.sheet, e.ref, entered(v), run.current)
  }
  function call({u, args}) {
    const passed = args.map(a => {
        if (a.array) return [a.name, frame.get(a.array)]
        if (a.object) {
          const s = frame.get(a.object)
          return [a.name, a.ref ? s : {...s, values: s.values.slice()}]
        }
        if (a.range) return [a.name, {kind: 'range', values: [single(a.range)]}]
        if (a.kind === 'sheet') return [a.name, {kind: 'sheet', values: [sheetNamed(a.sheetName)]}]
        if (a.ref) {
          const [s, base] = at(a.e)
          return [a.name, {kind: s.kind, values: s.values, base, lo: 0}]
        }
        return [a.name, {kind: a.kind, values: [cast(a.kind, account(read(a.e)))], lo: 0}]
      }),
      here = run.current
    const result = invoke(u, passed, depth + 1)
    run.current = here
    return result
  }
  const set = (c, item) => (frame.get(c.dest.name).values[0] = c.array ? cast('variant', item) : item)
  function member(e, v) {
    const at = frame.get(e.name).values[0]
    if (!at) fault(91)
    if (at.block) {
      if (v === undefined || e.offset) throw Error('Unsupported multi-cell Range variable use')
      for (const ref of block(at.block).refs) cell({sheet: at.sheet, ref}, account({...v}))
      return v
    }
    return cell({...at, offset: e.offset}, v)
  }
  function lookup(e) {
    const load = source => {
      const found = resolve(source, true),
        [h, w] = found.shape?.split('x').map(Number) ?? [1, 1],
        refs = found.refs ?? [found.ref]
      return {
        h,
        w,
        all: () => refs.map(ref => book.cell(found.sheet, ref, undefined, run.current)),
        get: k => book.cell(found.sheet, refs[k], undefined, run.current)
      }
    }
    const key = read(e.key),
      area = load(e.range),
      isText = typeof key.value === 'string'
    if (isText && /[*?~]/.test(key.value)) throw Error('Unsupported wildcard lookup')
    const same = v =>
      v.type !== 'Empty' &&
      typeof v.value === typeof key.value &&
      (isText ? v.value.toLowerCase() === key.value.toLowerCase() : v.value === key.value)
    if (e.name === 'match') {
      if (area.h > 1 && area.w > 1) fault(1004)
      const at = area.all().findIndex(same)
      if (at < 0) return miss(e)
      return num(at + 1)
    }
    if (e.name === 'vlookup') {
      const column = read(e.column).value
      if (!Number.isInteger(column) || column < 1 || column > area.w) fault(1004)
      for (let row = 0; row < area.h; row++)
        if (same(area.get(row * area.w))) return area.get(row * area.w + column - 1)
      return miss(e)
    }
    const conditions = [[area, key], ...e.more.map(([range, value]) => [load(range), read(value)])]
    const sum = e.sum ? load(e.sum) : area
    if (conditions.some(([range]) => range.h !== area.h || range.w !== area.w) || sum.h !== area.h || sum.w !== area.w)
      throw Error('Unsupported criteria shape')
    const tests = conditions.map(([range, value]) => {
      const values = range.all()
      return values.map(criteria(value, values))
    })
    const hits = tests[0].map((_, k) => tests.every(column => column[k]))
    if (e.name.startsWith('count')) return num(hits.filter(Boolean).length)
    return num(numbers(sum.all().filter((_, k) => hits[k])).reduce((a, b) => a + b, 0))
  }
  function table(name) {
    const map = frame.get(name).values[0]
    if (!map) fault(91)
    return map
  }
  function keyOf(v) {
    if (
      (!['string', 'number', 'boolean'].includes(typeof v.value) && v.type !== 'Empty') ||
      v.type === 'Date' ||
      v.type === 'Error'
    )
      throw Error('Unsupported Dictionary key')
    return typeof v.value + ':' + v.value
  }
  function entryAccess(e, v) {
    const map = table(e.name),
      key = account(read(e.key)),
      id = keyOf(key)
    if (v || !map.has(id)) {
      if (map.size > 10000) throw Error('Memory budget')
      map.set(id, {key, value: v ?? empty})
    }
    return map.get(id).value
  }
  function move(name, cells, to, from) {
    const next = from ? (cells.get(from) ?? empty) : empty
    if (next.type !== 'Empty' || (cells.get(to) ?? empty).type !== 'Empty')
      book.cell(name, to, account({...next}), run.current)
  }
  function insertRows(name, cells, row, count, used) {
    const last = Math.max(...used.map(([y]) => y))
    const columns = [...new Set(used.map(([, x]) => x))]
    for (let y = last + count; y >= row; y--)
      for (const x of columns) move(name, cells, address(y, x), y - count >= row ? address(y - count, x) : null)
  }
  function miss(e) {
    if (!e.soft) fault(1004)
    return val('Error', 2042)
  }
  function findCell(c) {
    const range = resolve(c.range, true)
    const name = range.sheet ?? book.active
    const refs = range.refs ?? [range.ref]
    const [height, width] = range.shape?.split('x').map(Number) ?? [1, 1]
    if (height > 1 && width > 1) throw Error('Unsupported Find in a two-dimension range')
    if (refs.some(ref => book.sheets.get(name)?.get(ref)?.formula != null)) throw Error('Unsupported Find in formulas')
    const fold = value => (c.matchCase ? value : value.toLowerCase())
    const what = fold(text(read(c.what)))
    if (!what || /[*?~]/.test(what)) throw Error('Unsupported Find text')
    const order = [...refs.slice(1), refs[0]]
    const hit = order.find(ref => {
      const value = account({...book.cell(name, ref, undefined, run.current)})
      if (value.type === 'Empty') return false
      return c.part ? fold(text(value)).includes(what) : fold(text(value)) === what
    })
    frame.get(c.name).values[0] = hit ? {sheet: name, ref: hit} : null
  }
  function loadRange(c) {
    const range = resolve(c.value)
    const slot = frame.get(c.name)
    const refs = range.refs ?? [range.ref]
    const [h, w] = range.shape?.split('x').map(Number) ?? [1, 1]
    const cells = refs.map(ref => account({...book.cell(range.sheet, ref, undefined, run.current)}))
    slot.data = refs.length > 1 ? {h, w, cells} : null
    if (!slot.data) slot.values[0] = cells[0]
  }
  function element(e, value) {
    const data = frame.get(e.name).data
    if (!data) fault(13)
    const row = read(e.first).value
    const col = read(e.second).value
    if (!Number.isInteger(row) || !Number.isInteger(col) || row < 1 || col < 1 || row > data.h || col > data.w) fault(9)
    const at = (row - 1) * data.w + col - 1
    if (value) data.cells[at] = cast(frame.get(e.name).kind, value)
    return data.cells[at]
  }
  function dumpRange(c) {
    const slot = frame.get(c.name)
    const flat = {h: 1, w: slot.values.length, cells: slot.values}
    if (c.transpose && slot.data) throw Error('Unsupported Transpose of a two-dimension array')
    const data = c.transpose ? {h: flat.w, w: 1, cells: flat.cells} : (slot.data ?? flat)
    const range = resolve(c.dest)
    const refs = range.refs ?? [range.ref]
    if ((range.shape ?? '1x1') !== data.h + 'x' + data.w) throw Error('Unsupported array and range shape')
    refs.forEach((ref, k) => book.cell(range.sheet, ref, account({...entered(data.cells[k])}), run.current))
  }
  function sortRange(c) {
    const range = resolve(c.range)
    const key = resolve(c.key)
    const name = range.sheet ?? book.active
    const cells = book.sheets.get(name)
    const refs = range.refs ?? [range.ref]
    const [, width] = range.shape?.split('x').map(Number) ?? [1, 1]
    const column = split(key.ref)[1] - split(refs[0])[1]
    if (!cells || column < 0 || column >= width) fault(1004)
    if (refs.some(ref => cells.get(ref)?.formula != null)) throw Error('Unsupported Sort of formulas')
    const rows = []
    for (let i = c.header ? width : 0; i < refs.length; i += width)
      rows.push(refs.slice(i, i + width).map(ref => account({...book.cell(name, ref, undefined, run.current)})))
    const rank = v => ['number', 'string', 'boolean'].indexOf(typeof v.value)
    const collator = new Intl.Collator('en', {sensitivity: 'accent'})
    const order = (x, y) =>
      rank(x) - rank(y) || (typeof x.value === 'string' ? collator.compare(x.value, y.value) : x.value - y.value)
    rows.sort((first, second) => {
      const x = first[column]
      const y = second[column]
      if (x.type === 'Empty' || y.type === 'Empty') return (x.type === 'Empty') - (y.type === 'Empty')
      return c.descending ? order(y, x) : order(x, y)
    })
    rows.flat().forEach((value, k) => book.cell(name, refs[k + (c.header ? width : 0)], value, run.current))
  }
  function deleteRows(c) {
    let name,
      row,
      count = 1
    if (c.range) {
      const found = resolve(c.range)
      name = found.sheet ?? book.active
      row = split(found.ref)[0]
      count = found.shape ? +found.shape.split('x')[0] : 1
    } else {
      name = c.sheetVar ? frame.get(c.sheetVar).values[0] : book.active
      row = read(c.row).value
    }
    const cells = book.sheets.get(name)
    if (!cells || !Number.isInteger(row) || row < 1) fault(1004)
    if ([...cells.values()].some(v => v.formula != null)) throw Error('Unsupported row delete on a sheet with formulas')
    const used = [...cells]
      .filter(([, v]) => v.type !== 'Empty')
      .map(([ref]) => split(ref))
      .filter(([y]) => y >= row)
    if (!used.length) return
    if (c.insert) return insertRows(name, cells, row, count, used)
    const last = Math.max(...used.map(([y]) => y)),
      columns = [...new Set(used.map(([, x]) => x))]
    for (let y = row; y <= last; y++)
      for (const x of columns) {
        const next = cells.get(address(y + count, x)) ?? empty,
          now = cells.get(address(y, x)) ?? empty
        if (next.type !== 'Empty' || now.type !== 'Empty')
          book.cell(name, address(y, x), account({...next}), run.current)
      }
  }
  function criteria(key, values) {
    const written = typeof key.value === 'string' ? /^(<>|>=|<=|=|>|<)(.*)$/.exec(key.value) : null
    const operator = written?.[1] ?? '='
    const operand = written ? written[2] : key.value
    if (typeof operand === 'string' && /[*?~]/.test(operand)) throw Error('Unsupported wildcard criteria')
    const numeric = typeof operand === 'number' || (operand !== '' && !Number.isNaN(Number(operand)))
    if (!written && typeof operand === 'string' && numeric) throw Error('Unsupported numeric text criteria')
    if (numeric && values.some(v => typeof v.value === 'string' && Number(v.value) === Number(operand)))
      throw Error('Unsupported numeric text in criteria range')
    const equal = v => {
      if (operand === '') return written ? v.type === 'Empty' : false
      if (numeric) return typeof v.value === 'number' && v.value === Number(operand)
      return typeof v.value === typeof operand && String(v.value).toLowerCase() === String(operand).toLowerCase()
    }
    if (operator === '=') return equal
    if (operator === '<>') return v => !equal(v)
    if (!numeric) throw Error('Unsupported text comparison criteria')
    const limit = Number(operand)
    return v =>
      typeof v.value === 'number' &&
      (operator === '>'
        ? v.value > limit
        : operator === '<'
          ? v.value < limit
          : operator === '>='
            ? v.value >= limit
            : v.value <= limit)
  }
  function position(e) {
    const at = read(e.position).value
    if (!Number.isInteger(at) || at < 1 || at > frame.get(e.name).values.length) fault(9)
    return at - 1
  }
  function tableOf(name) {
    const table = frame.get(name).values[0]
    if (!table) fault(91)
    return table
  }
  function findTable(c) {
    const sheet = c.own
      ? run.codeNames.get(c.own.toLowerCase())
      : c.sheet
        ? sheetNamed(sheetByKey(read(c.sheet)))
        : book.active
    const table = run.tables.find(
      x => x.sheet === sheet && x.name.toLowerCase() === String(read(c.table).value).toLowerCase()
    )
    if (!table) fault(9)
    frame.get(c.name).values[0] = table
  }
  function addTableRow(c) {
    const table = tableOf(c.name)
    if (table.totals) throw Error('Unsupported ListRows.Add with a totals row')
    const [row, column] = split(table.to)
    table.to = address(row + 1, column)
  }
  function read(e) {
    if (e.op === 'emptytable') {
      const table = tableOf(e.name)
      return val('Boolean', split(table.to)[0] - table.totals < split(table.from)[0] + table.header)
    }
    if (e.op === 'tablecount') {
      const table = tableOf(e.name)
      const [top, left] = split(table.from)
      const [bottom, right] = split(table.to)
      return num(e.what === 'listcolumns' ? right - left + 1 : bottom - table.totals - top - table.header + 1)
    }
    if (e.op === 'isnothing') return val('Boolean', !frame.get(e.name).values[0])
    if (e.op === 'entry') return entryAccess(e)
    if (e.op === 'exists') return val('Boolean', table(e.name).has(keyOf(read(e.key))))
    if (e.op === 'dictcount') return num(table(e.name).size)
    if (e.op === 'lookup') return lookup(e)
    if (e.op === 'aggregate') {
      const values = e.parts.flatMap(part => {
        if (!part.range) {
          const value = read(part.value)
          if (e.name !== 'counta' && typeof value.value !== 'number') throw Error('Unsupported argument to ' + e.name)
          return [value]
        }
        const range = resolve(part.range, true)
        return (range.refs ?? [range.ref]).map(ref => book.cell(range.sheet, ref, undefined, run.current))
      })
      if (values.some(x => x.type === 'Error')) throw Error('Unsupported error value in ' + e.name)
      return num(aggregates[e.name](values))
    }
    if (e.op === 'rounding') {
      const value = read(e.value).value
      const digits = read(e.digits).value
      if (typeof value !== 'number' || !Number.isInteger(digits) || digits < 0 || digits > 10)
        throw Error('Unsupported argument to ' + e.name)
      const factor = 10 ** digits
      const step = e.name === 'round' ? Math.round : e.name === 'roundup' ? Math.ceil : Math.floor
      return num((Math.sign(value) * step(Number((Math.abs(value) * factor).toPrecision(15)))) / factor || 0)
    }
    if (e.op === 'member') return member(e)
    if (e.op === 'prop') {
      const at = resolve(e.range),
        [y, x] = split(at.ref)
      if (e.what === 'hasformula') {
        if (at.refs) throw Error('Unsupported block HasFormula')
        return val('Boolean', book.sheets.get(at.sheet ?? book.active)?.get(at.ref)?.formula != null)
      }
      if (e.what === 'row') return num(y)
      if (e.what === 'column') return num(x)
      if (at.refs) throw Error('Unsupported block Address')
      const [row, column] = e.absolute
      return str((column ? '$' : '') + address(1, x).slice(0, -1) + (row ? '$' : '') + y)
    }
    if (e.op === 'printline') {
      let line = ''
      e.items.forEach((x, k) => {
        if (k && e.seps[k - 1] === ',') line += ' '.repeat(14 - (line.length % 14))
        const v = read(x)
        line +=
          v.type === 'Null' ? 'Null' : typeof v.value === 'number' ? (v.value < 0 ? '' : ' ') + text(v) + ' ' : text(v)
      })
      return account(str(line))
    }
    if (e.op === 'extent') {
      if (e.range.special) {
        if (e.what !== 'count') throw Error('Unsupported SpecialCells property')
        return num(chosen(e.range).refs.length)
      }
      const [h, w] = resolve(e.range).shape?.split('x').map(Number) ?? [1, 1]
      return num(e.what === 'rows' ? h : e.what === 'columns' ? w : h * w)
    }
    if (e.op === 'meta') {
      const at = frame.get(e.name).values[0]
      if (!at || e.offset) throw Error('Unsupported range property')
      const [, c, n] = /([A-Z]+)(\d+)/.exec(at.ref)
      return e.what === 'address'
        ? str((e.absolute[1] ? '$' : '') + c + (e.absolute[0] ? '$' : '') + n)
        : num(e.what === 'row' ? +n : [...c].reduce((a, x) => 26 * a + x.charCodeAt(0) - 64, 0))
    }
    if (e.op === 'codesheet') {
      const sheet = run.codeNames.get(e.name.toLowerCase())
      if (!sheet) fault(9)
      return str(sheet)
    }
    if (e.op === 'sheetname') {
      const name = e.sheet ? frame.get(e.sheet).values[0] : book.active
      if (name == null) throw Error('Unsupported unset worksheet')
      return str(name)
    }
    if (e.op === 'sheetcount') return num(book.sheets.size)
    if (e.op === 'join') {
      const sep = read(e.sep)
      return account(
        str(
          frame
            .get(e.name)
            .values.map(text)
            .join(String(sep.value ?? ''))
        )
      )
    }
    if (e.op === 'bound') {
      const s = frame.get(e.name)
      if (!s.values.length) fault(9)
      return num(e.upper ? s.lo + s.values.length - 1 : s.lo)
    }
    if (e.op === 'fn') return apply(account, e.name, e.args.map(read))
    if (e.op === 'selected') return limits[e.at]
    if (e.type) return e
    if (e.op === 'call') return call(e)
    if (e.op === 'err') return num(run.err)
    if (e.op === 'today') {
      if (!run.today) throw Error("Set today's date to use Date or Now")
      const [year, month, day] = run.today.split('-').map(Number)
      return dateFunctions.dateserial([num(year), num(month), num(day)])
    }
    if (e.op === 'errText') {
      const custom = run.raised?.number === run.err ? run.raised.text : null
      return str(custom ?? (run.err ? (descriptions[run.err] ?? 'Application-defined or object-defined error') : ''))
    }
    if (e.op === 'ask') {
      const answer = run.answers.shift()
      if (answer === undefined) throw Error('No answer left for ' + e.kind + ': ' + text(read(e.prompt)))
      run.output.push(str(text(read(e.prompt)) + ' → ' + answer))
      if (e.kind === 'inputbox') return str(answer)
      const code = {ok: 1, cancel: 2, abort: 3, retry: 4, ignore: 5, yes: 6, no: 7}[answer.trim().toLowerCase()]
      if (!code) throw Error('MsgBox answer must be OK, Cancel, Abort, Retry, Ignore, Yes or No')
      return num(code)
    }
    if (e.op === 'element') return element(e)
    if (e.op === 'extentOf') {
      const data = frame.get(e.name).data
      const dimension = read(e.dimension).value
      if (!data || (dimension !== 1 && dimension !== 2)) fault(9)
      return num(!e.upper ? 1 : dimension === 1 ? data.h : data.w)
    }
    if (e.op === 'local') {
      if (frame.get(e.name).data) throw Error('Unsupported whole-array use')
      return local(e)
    }
    if (e.op === 'cell') {
      if (e.clear || e.refs) throw Error('Unsupported multi-cell value')
      return cell(e)
    }
    if (e.op === 'count') return num(frame.get(e.name).values.length)
    if (e.op === 'item') return frame.get(e.name).values[position(e)]
    const bool = v => {
      if (v.type !== 'Boolean') throw Error('Unsupported logical operand')
      return v.value
    }
    if (e.op === 'not') return val('Boolean', !bool(read(e.value)))
    const a = read(e.left),
      b = read(e.right)
    if (e.op === 'and' || e.op === 'or') {
      const l = bool(a),
        r = bool(b)
      return val('Boolean', e.op === 'and' ? l && r : l || r)
    }
    if ((a.type === 'Null' || b.type === 'Null') && (e.op !== '&' || a.type === b.type)) return val('Null', null)
    if (a.type === 'Error' || b.type === 'Error') fault(13)
    if (['=', '<>', '<', '>', '<=', '>='].includes(e.op)) return compare(e.op, a, b)
    if (e.op === 'like') return val('Boolean', like(a, b))
    if (e.op === '&') return account(str(text(a) + text(b)))
    if (
      e.op === '+' &&
      [a, b].some(v => v.type === 'String') &&
      [a, b].every(v => v.type === 'String' || v.type === 'Empty')
    )
      return account(str(text(a) + text(b)))
    let x = number(a),
      y = number(b)
    if (e.op === '/' && !y) fault(11)
    const whole = e.op === 'mod' || e.op === '\\'
    if (whole) {
      x = bank(x)
      y = bank(y)
      if (!y) fault(11)
    }
    if (e.op === '^' && ((x < 0 && !Number.isInteger(y)) || (!x && y < 0))) fault(5)
    const n =
      e.op === '+'
        ? x + y
        : e.op === '-'
          ? x - y
          : e.op === '*'
            ? x * y
            : e.op === '^'
              ? x ** y
              : e.op === 'mod'
                ? x % y || 0
                : whole
                  ? Math.trunc(x / y) || 0
                  : x / y
    if (!Number.isFinite(n)) fault(6)
    if (e.width) {
      const max = e.width === 'integer' ? 32768 : 2147483648
      if (n >= max || n < -max) fault(6)
    }
    if ((e.op === '+' || e.op === '-') && (a.type === 'Date') !== (b.type === 'Date')) return val('Date', n)
    return num(n)
  }
  return {
    findTable,
    addTableRow,
    position,
    sheetByKey,
    local,
    sheetNamed,
    single,
    resolve,
    cell,
    call,
    set,
    member,
    table,
    keyOf,
    entryAccess,
    deleteRows,
    sortRange,
    loadRange,
    dumpRange,
    element,
    findCell,
    read
  }
}
