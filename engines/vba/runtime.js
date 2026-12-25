import {empty, address, VirtualBook} from './workbook.js'
import {val, defaults, fault, cast, bank, truth, compare, like, number, copy, num, str, text} from './values.js'
import {numbers, aggregates, apply} from './library.js'
import {block, columnOf, split, jump} from './ranges.js'
import {compile} from './compiler.js'
export function simulate({modules, id, snapshot, pauseAt}) {
  const root = compile(modules, id),
    book = new VirtualBook(snapshot),
    output = []
  let steps = 0,
    used = 0,
    err = 0,
    current
  const skipped = []
  const globals = new Map()
  function account(v) {
    used += 32 + (typeof v.value === 'string' ? v.value.length * 2 : 0)
    if (used > 16777216) throw Error('Memory budget')
    return v
  }
  function invoke({p, code, slots}, bound, depth) {
    if (depth > 64) throw Error('Stack limit')
    const frame = new Map(
        [...slots].map(([k, s]) => {
          if (!s.global) return [k, copy(s)]
          if (!globals.has(s.id)) globals.set(s.id, copy(s))
          return [k, globals.get(s.id)]
        })
      ),
      limits = []
    for (const [k, s] of bound) frame.set(k, s)
    let pc = 0,
      resume = false,
      handler = null,
      active = false,
      failed = 0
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
      if (refs.length > 1) throw Error('Unsupported multi-cell Range variable')
      return {sheet: range.sheet ?? book.active, ref: refs[0] ?? address(read(range.row).value, read(range.col).value)}
    }
    function resolve(e) {
      if (!(e.row || e.end || e.offset || e.resize || e.dyn || e.sheetVar)) return e
      const found = locate(e)
      if (!(found.row || found.end || found.offset || found.resize)) return found
      let ref = found.ref ?? address(read(found.row).value, columnOf(read(found.col)))
      if (found.end) ref = jump(book, found.sheet ?? book.active, ref, found.end)
      let [top, left] = split(ref)
      if (found.offset) {
        const [down, across] = found.offset.map(x => read(x).value)
        top += down
        left += across
      }
      ref = address(top, left)
      let box = {ref}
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
        offset: null,
        resize: null,
        refs: undefined,
        shape: undefined,
        ...box
      }
    }
    function locate(e) {
      if (e.sheetVar) {
        const sheet = frame.get(e.sheetVar).values[0]
        if (sheet == null) throw Error('Unsupported unset worksheet')
        e = {...e, sheet, sheetVar: null}
      }
      if (!e.dyn) return e
      const corner = x => address(read(x[0]).value, columnOf(read(x[1]))),
        v = e.dyn.op === 'corners' ? str(corner(e.dyn.from) + ':' + corner(e.dyn.to)) : read(e.dyn)
      if (v.type !== 'String') throw Error('Unsupported Range address')
      const found = block(v.value)
      if (found.refs && e.offset) throw Error('Unsupported block Offset')
      return {...e, dyn: null, ...found}
    }
    function cell(e, v) {
      e = resolve(e)
      if (e.refs) throw Error('Unsupported multi-cell value')
      return book.cell(e.sheet, e.ref, v, current)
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
            return [a.name, {kind: a.kind, values: s.values, base, lo: 0}]
          }
          return [a.name, {kind: a.kind, values: [cast(a.kind, account(read(a.e)))], lo: 0}]
        }),
        here = current
      const result = invoke(u, passed, depth + 1)
      current = here
      return result
    }
    const set = (c, item) => (frame.get(c.dest.name).values[0] = c.array ? cast('variant', item) : item)
    function member(e, v) {
      const at = frame.get(e.name).values[0]
      if (!at) throw Error('Unsupported unset range')
      return cell({...at, offset: e.offset}, v)
    }
    function lookup(e) {
      const load = source => {
        const found = resolve(source),
          [h, w] = found.shape?.split('x').map(Number) ?? [1, 1],
          refs = found.refs ?? [found.ref]
        return {
          h,
          w,
          all: () => refs.map(ref => book.cell(found.sheet, ref, undefined, current)),
          get: k => book.cell(found.sheet, refs[k], undefined, current)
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
        if (at < 0) fault(1004)
        return num(at + 1)
      }
      if (e.name === 'vlookup') {
        const column = read(e.column).value
        if (!Number.isInteger(column) || column < 1 || column > area.w) fault(1004)
        for (let row = 0; row < area.h; row++)
          if (same(area.get(row * area.w))) return area.get(row * area.w + column - 1)
        fault(1004)
      }
      const values = area.all()
      if (isText && (/^[<>=]/.test(key.value) || !Number.isNaN(Number(key.value)))) throw Error('Unsupported criteria')
      if (!isText && values.some(v => typeof v.value === 'string' && Number(v.value) === key.value))
        throw Error('Unsupported numeric text in criteria range')
      const hits = values.map(same)
      if (e.name === 'countif') return num(hits.filter(Boolean).length)
      const sum = e.sum ? load(e.sum) : area
      if (sum.h !== area.h || sum.w !== area.w) throw Error('Unsupported SumIf shape')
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
      if ([...cells.values()].some(v => v.formula != null))
        throw Error('Unsupported row delete on a sheet with formulas')
      const used = [...cells]
        .filter(([, v]) => v.type !== 'Empty')
        .map(([ref]) => split(ref))
        .filter(([y]) => y >= row)
      if (!used.length) return
      const last = Math.max(...used.map(([y]) => y)),
        columns = [...new Set(used.map(([, x]) => x))]
      for (let y = row; y <= last; y++)
        for (const x of columns) {
          const next = cells.get(address(y + count, x)) ?? empty,
            now = cells.get(address(y, x)) ?? empty
          if (next.type !== 'Empty' || now.type !== 'Empty') book.cell(name, address(y, x), account({...next}), current)
        }
    }
    function read(e) {
      if (e.op === 'entry') return entryAccess(e)
      if (e.op === 'exists') return val('Boolean', table(e.name).has(keyOf(read(e.key))))
      if (e.op === 'dictcount') return num(table(e.name).size)
      if (e.op === 'lookup') return lookup(e)
      if (e.op === 'aggregate') {
        const range = resolve(e.range),
          values = (range.refs ?? [range.ref]).map(ref => book.cell(range.sheet, ref, undefined, current))
        if (values.some(x => x.type === 'Error')) throw Error('Unsupported error value in ' + e.name)
        return num(aggregates[e.name](values))
      }
      if (e.op === 'member') return member(e)
      if (e.op === 'prop') {
        const at = resolve(e.range),
          [y, x] = split(at.ref)
        if (e.what === 'row') return num(y)
        if (e.what === 'column') return num(x)
        if (at.refs) throw Error('Unsupported block Address')
        return str('$' + address(1, x).slice(0, -1) + '$' + y)
      }
      if (e.op === 'printline') {
        let line = ''
        e.items.forEach((x, k) => {
          if (k && e.seps[k - 1] === ',') line += ' '.repeat(14 - (line.length % 14))
          const v = read(x)
          line +=
            v.type === 'Null'
              ? 'Null'
              : typeof v.value === 'number'
                ? (v.value < 0 ? '' : ' ') + text(v) + ' '
                : text(v)
        })
        return account(str(line))
      }
      if (e.op === 'extent') {
        const [h, w] = resolve(e.range).shape?.split('x').map(Number) ?? [1, 1]
        return num(e.what === 'rows' ? h : e.what === 'columns' ? w : h * w)
      }
      if (e.op === 'meta') {
        const at = frame.get(e.name).values[0]
        if (!at || e.offset) throw Error('Unsupported range property')
        const [, c, n] = /([A-Z]+)(\d+)/.exec(at.ref)
        return e.what === 'address'
          ? str('$' + c + '$' + n)
          : num(e.what === 'row' ? +n : [...c].reduce((a, x) => 26 * a + x.charCodeAt(0) - 64, 0))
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
      if (e.op === 'err') return num(err)
      if (e.op === 'local') return local(e)
      if (e.op === 'cell') {
        if (e.clear || e.refs) throw Error('Unsupported multi-cell value')
        return cell(e)
      }
      if (e.op === 'count') return num(frame.get(e.name).values.length)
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
      return num(n)
    }
    while (pc < code.length) {
      const c = code[pc]
      current = c.span
      if (steps === pauseAt)
        throw {
          pause: {
            status: 'Paused',
            span: c.span,
            frame: p.label,
            steps,
            locals: Object.fromEntries([...frame].map(([k, s]) => [k, s.fields ? Object.fromEntries(s.fields) : s])),
            err,
            output
          }
        }
      try {
        if (++steps > 100000) throw Error('Step budget')
        if (c.op === 'exit') {
          err = 0
          break
        }
        if (c.op === 'call') call(c.value)
        if (c.op === 'split') {
          const text = read(c.text),
            sep = read(c.sep)
          if (text.type !== 'String' || sep.type !== 'String' || !text.value) throw Error('Unsupported Split argument')
          const s = frame.get(c.name),
            parts = sep.value ? text.value.split(sep.value) : [text.value]
          if (parts.length > 4097) throw Error('Memory budget')
          s.values = parts.map(x => account(str(x)))
          s.lo = 0
        }
        if (c.op === 'newdict') frame.get(c.name).values[0] = new Map()
        if (c.op === 'dictop') {
          const map = table(c.name)
          if (c.what === 'removeall') map.clear()
          else {
            const key = account(read(c.key)),
              id = keyOf(key)
            if (c.what === 'add') {
              if (map.has(id)) fault(457)
              if (map.size > 10000) throw Error('Memory budget')
              map.set(id, {key, value: account(read(c.value))})
            } else if (!map.delete(id)) fault(32811)
          }
        }
        if (c.op === 'copy') {
          const source = resolve(c.source),
            target = resolve(c.target),
            from = source.refs ?? [source.ref],
            [, w] = source.shape?.split('x').map(Number) ?? [1, 1]
          if (target.refs?.length > 1 && target.shape !== source.shape) throw Error('Unsupported Copy shape')
          const fromSheet = source.sheet ?? book.active,
            [top, left] = split(target.ref)
          if (from.some(ref => book.sheets.get(fromSheet)?.get(ref)?.formula != null))
            throw Error('Unsupported Copy of formulas')
          const values = from.map(ref => account({...book.cell(fromSheet, ref, undefined, current)}))
          values.forEach((v, k) =>
            book.cell(target.sheet ?? book.active, address(top + Math.floor(k / w), left + (k % w)), v, current)
          )
        }
        if (c.op === 'rowdelete') deleteRows(c)
        if (c.op === 'skip') skipped.push(c.span)
        if (c.op === 'setsheet') frame.get(c.name).values[0] = sheetNamed(c.sheet)
        if (c.op === 'setrange') frame.get(c.name).values[0] = single(c.range)
        if (c.op === 'handler') {
          resume = c.resume
          handler = c.to ?? null
          active = false
          err = 0
        }
        if (c.op === 'resume') {
          if (!active) throw Error('Unsupported Resume without an error')
          active = false
          err = 0
          if (c.to != null) pc = c.to - 1
          else {
            if (['for', 'next', 'if', 'select'].includes(code[failed].op))
              throw Error('Unsupported Resume into a block test')
            pc = c.next ? failed : failed - 1
          }
        }
        if (c.op === 'redim') {
          const s = frame.get(c.name)
          if (!s.dynamic) throw Error('Unsupported ReDim of a fixed array')
          const lo = read(c.lo).value,
            hi = read(c.hi).value,
            size = hi - lo + 1
          if (!Number.isInteger(lo) || !Number.isInteger(hi) || size < 1 || size > 4097) fault(9)
          if (c.preserve && s.values.length && lo !== s.lo) fault(9)
          used += 32 * size
          if (used > 16777216) throw Error('Memory budget')
          s.values = Array.from({length: size}, (_, k) => (c.preserve && s.values[k]) || defaults.get(s.kind))
          s.lo = lo
        }
        if (c.op === 'clear') {
          const dest = resolve(c.dest)
          for (const ref of dest.refs ?? [dest.ref]) cell({...dest, ref, refs: null}, account({...empty}))
        }
        if (c.op === 'assign') {
          const dest = resolve(c.dest),
            value = resolve(c.value),
            refs = dest.refs
          if (value.refs && (!refs || value.shape !== dest.shape)) throw Error('Unsupported range shape')
          if (refs) {
            const all = value.refs ? value.refs.map(ref => account(cell({...value, ref, refs: null}))) : null,
              one = all ? null : account(read(value))
            refs.forEach((ref, k) => cell({...dest, ref, refs: null}, all ? all[k] : account({...one})))
          } else {
            const v = account(read(value))
            ;(({cell, member, entry: entryAccess})[dest.op] ?? local)(dest, v)
          }
        }
        if (c.op === 'if' && truth(read(c.value)) === !!c.until) pc = c.else - 1
        if (c.op === 'jump') pc = c.to - 1
        if (c.op === 'add') frame.get(c.dest.name).values.push(account(read(c.value)))
        if (c.op === 'print') output.push(account(read(c.value)))
        if (c.op === 'for') {
          const start = read(c.start),
            max = read(c.limit).value
          if (!Number.isInteger(max)) throw Error('Unsupported For limit')
          const step = read(c.step).value
          if (!Number.isInteger(step)) throw Error('Unsupported For step')
          limits[pc] = {max, step}
          const v = local(c.dest, start).value
          if (step < 0 ? v < max : v > max) pc = c.end
        }
        if (c.op === 'select') limits[pc] = account(read(c.value))
        if (c.op === 'each') {
          let items
          if (c.all) items = [...book.sheets.keys()]
          else if (c.dict) items = [...table(c.dict).values()].map(x => x.key)
          else if (c.array) items = frame.get(c.array).values.slice()
          else {
            const range = resolve(c.range)
            items = (range.refs ?? [range.ref]).map(ref => ({sheet: range.sheet, ref}))
          }
          limits[pc] = {k: 0, items}
          if (items.length) set(c, items[0])
          else pc = c.end
        }
        if (c.op === 'next' && code[c.begin].op === 'each') {
          const f = code[c.begin],
            state = limits[c.begin],
            k = ++state.k
          if (k < state.items.length) {
            set(f, state.items[k])
            pc = c.begin
          }
        } else if (c.op === 'next') {
          const f = code[c.begin]
          const {max, step} = limits[c.begin],
            v = local(f.dest, num(local(f.dest).value + step)).value
          if (step < 0 ? v >= max : v <= max) pc = c.begin
        }
      } catch (e) {
        if (e.pause) throw e
        if (handler != null && !active && e.number) {
          err = e.number
          active = true
          failed = pc
          pc = handler
          continue
        }
        const control = ['for', 'next', 'if', 'select'].includes(c.op)
        if (resume && e.number && !control) err = e.number
        else {
          if (!e.at) {
            e.message += ` at ${p.label}:${c.span.line}:${c.span.col}–${c.span.end}`
            e.at = true
          }
          if (resume && control) e.number = undefined
          throw e
        }
      }
      pc++
    }
    return p.kind === 'function' ? frame.get(p.k).values[0] : empty
  }
  try {
    invoke(root, [], 0)
  } catch (e) {
    if (e.pause) return e.pause
    throw e
  }
  return {status: 'Complete', skipped, steps, output, err, diff: book.diff(), history: book.history}
}
