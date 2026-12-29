import {empty, address} from './workbook.js'
import {defaults, fault, truth, num, str} from './values.js'

import {split} from './ranges.js'

export function createOperations({run, frame, limits, code, flow, evaluator}) {
  const {book, output, skipped, account} = run
  const {
    findTable,
    addTableRow,
    position,
    sheetByKey,
    loadRange,
    dumpRange,
    element,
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
    sortRange,
    findCell,
    deleteRows,
    read
  } = evaluator
  const whole = range => {
    if (range.list) throw Error('Unsupported use of SpecialCells')
    return range
  }
  const operations = {
    clip(c) {
      run.clipboard = whole(resolve(c.source))
    },
    pastevalues(c) {
      const source = run.clipboard
      if (!source) fault(1004)
      const target = resolve(c.target)
      const [h, w] = source.shape?.split('x').map(Number) ?? [1, 1]
      if (target.refs?.length > 1 && target.shape !== source.shape) throw Error('Unsupported paste shape')
      const values = (source.refs ?? [source.ref]).map(ref => {
        const {type, value} = book.cell(source.sheet ?? book.active, ref, undefined, run.current)
        return account({type, value})
      })
      const [top, left] = split(target.ref)
      if (values.length !== h * w) throw Error('Unsupported paste shape')
      values.forEach((v, k) =>
        book.cell(target.sheet ?? book.active, address(top + Math.floor(k / w), left + (k % w)), v, run.current)
      )
    },
    copysheet(c) {
      const from = sheetNamed(sheetByKey(read(c.source)))
      const target = sheetNamed(sheetByKey(read(c.target)))
      let n = 2
      while (book.sheets.has(`${from} (${n})`)) n++
      const copyName = `${from} (${n})`
      if (copyName.length > 31) throw Error('Unsupported copy of a sheet with a long name')
      const cells = [...book.sheets.get(from)]
      const order = [...book.sheets]
      const at = order.findIndex(([name]) => name === target) + (c.after ? 1 : 0)
      order.splice(at, 0, [copyName, new Map()])
      book.sheets.clear()
      for (const [name, content] of order) book.sheets.set(name, content)
      for (const [ref, value] of cells) book.cell(copyName, ref, account({...value}), run.current)
      run.added.add(copyName)
      run.selection = null
      book.active = copyName
    },
    settable: findTable,
    addrow: addTableRow,
    activate(c) {
      const name = sheetNamed(sheetByKey(read(c.sheet)))
      if (name !== book.active) run.selection = null
      book.active = name
    },
    pick(c) {
      const range = resolve(c.range)
      if (sheetNamed(range.sheet) !== book.active) fault(1004)
      const refs = range.refs ?? [range.ref]
      run.selection = {sheet: book.active, text: refs.length > 1 ? refs[0] + ':' + refs.at(-1) : refs[0]}
    },
    errclear() {
      run.err = 0
      run.raised = null
    },
    raise(c) {
      const number = read(c.number).value
      if (!Number.isInteger(number) || !number) fault(5)
      const custom = c.description ? String(read(c.description).value) : null
      const error = Error(custom ?? 'VBA error ' + number)
      error.number = number
      error.text = custom
      throw error
    },
    load: loadRange,
    array(c) {
      const slot = frame.get(c.name)
      slot.values = c.items.map(item => account(read(item)))
      slot.lo = 0
    },
    redim2(c) {
      const slot = frame.get(c.name)
      const h = read(c.first).value
      const w = read(c.second).value
      if (!Number.isInteger(h) || !Number.isInteger(w) || h < 1 || w < 1 || h * w > 20000) fault(9)
      run.used += 32 * h * w
      if (run.used > 16777216) throw Error('Memory budget')
      slot.data = {h, w, cells: Array(h * w).fill(defaults.get(slot.kind))}
    },
    addsheet(c) {
      let n = 1
      while (book.sheets.has('New sheet ' + n)) n++
      const name = 'New sheet ' + n
      book.sheets.set(name, new Map())
      run.added.add(name)
      book.active = name
      if (c.name) frame.get(c.name).values[0] = name
    },
    rename(c) {
      const from = c.name ? frame.get(c.name).values[0] : book.active
      const to = read(c.value).value
      if (!run.added.has(from)) throw Error('Unsupported rename of an existing sheet')
      const taken = [...book.sheets.keys()].some(
        name => name !== from && name.toLowerCase() === String(to).toLowerCase()
      )
      if (typeof to !== 'string' || !to || to.length > 31 || /[\\/?*:[\]]/.test(to) || taken) fault(1004)
      book.sheets.set(to, book.sheets.get(from))
      if (to !== from) book.sheets.delete(from)
      for (const entry of book.history) if (entry.name === from) entry.name = to
      run.added.delete(from)
      run.added.add(to)
      if (book.active === from) book.active = to
      if (c.name) frame.get(c.name).values[0] = to
    },
    dump: dumpRange,
    sort: sortRange,
    find: findCell,
    setnothing(c) {
      frame.get(c.name).values[0] = null
    },
    dim() {},
    exit(c) {
      {
        run.err = 0
        return 'exit'
      }
    },
    call(c) {
      call(c.value)
    },
    split(c) {
      {
        const text = read(c.text),
          sep = read(c.sep)
        if (text.type !== 'String' || sep.type !== 'String' || !text.value) throw Error('Unsupported Split argument')
        const s = frame.get(c.name),
          parts = sep.value ? text.value.split(sep.value) : [text.value]
        if (parts.length > 4097) throw Error('Memory budget')
        s.values = parts.map(x => account(str(x)))
        s.lo = 0
      }
    },
    newdict(c) {
      frame.get(c.name).values[0] = new Map()
    },
    dictop(c) {
      {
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
    },
    copy(c) {
      {
        const source = whole(resolve(c.source)),
          target = resolve(c.target),
          from = source.refs ?? [source.ref],
          [, w] = source.shape?.split('x').map(Number) ?? [1, 1]
        if (target.refs?.length > 1 && target.shape !== source.shape) throw Error('Unsupported Copy shape')
        const fromSheet = source.sheet ?? book.active,
          [top, left] = split(target.ref)
        if (from.some(ref => book.sheets.get(fromSheet)?.get(ref)?.formula != null))
          throw Error('Unsupported Copy of formulas')
        const values = from.map(ref => account({...book.cell(fromSheet, ref, undefined, run.current)}))
        values.forEach((v, k) =>
          book.cell(target.sheet ?? book.active, address(top + Math.floor(k / w), left + (k % w)), v, run.current)
        )
      }
    },
    rowdelete(c) {
      deleteRows(c)
    },
    skip(c) {
      skipped.push(c.span)
    },
    setsheet(c) {
      frame.get(c.name).values[0] = sheetNamed(c.sheet)
    },
    setrange(c) {
      frame.get(c.name).values[0] = single(c.range)
    },
    handler(c) {
      {
        flow.resume = c.resume
        flow.handler = c.to ?? null
        flow.active = false
        run.err = 0
      }
    },
    resume(c) {
      {
        if (!flow.active) throw Error('Unsupported Resume without an error')
        flow.active = false
        run.err = 0
        if (c.to != null) flow.pc = c.to - 1
        else {
          if (['for', 'next', 'if', 'select'].includes(code[flow.failed].op))
            throw Error('Unsupported Resume into a block test')
          flow.pc = c.next ? flow.failed : flow.failed - 1
        }
      }
    },
    redim(c) {
      {
        const s = frame.get(c.name)
        if (!s.dynamic) throw Error('Unsupported ReDim of a fixed array')
        const lo = read(c.lo).value,
          hi = read(c.hi).value,
          size = hi - lo + 1
        if (!Number.isInteger(lo) || !Number.isInteger(hi) || size < 1 || size > 4097) fault(9)
        if (c.preserve && s.values.length && lo !== s.lo) fault(9)
        run.used += 32 * size
        if (run.used > 16777216) throw Error('Memory budget')
        s.values = Array.from({length: size}, (_, k) => (c.preserve && s.values[k]) || defaults.get(s.kind))
        s.lo = lo
      }
    },
    clear(c) {
      {
        const dest = resolve(c.dest)
        if (dest.all) dest.refs = [...book.sheets.get(dest.sheet ?? book.active).keys()]
        for (const ref of dest.refs ?? [dest.ref]) cell({...dest, ref, refs: null}, account({...empty}))
      }
    },
    assign(c) {
      {
        const dest = resolve(c.dest),
          value = resolve(c.value),
          refs = dest.refs
        if (value.refs && (!refs || value.shape !== dest.shape)) throw Error('Unsupported range shape')
        if (refs) {
          const all = value.refs ? value.refs.map(ref => account(cell({...value, ref, refs: null}))) : null,
            one = all ? null : account(read(value))
          refs.forEach((ref, k) => cell({...dest, ref, refs: null, anchor: refs[0]}, all ? all[k] : account({...one})))
        } else {
          const v = account(read(value))
          ;(({cell, member, entry: entryAccess, element})[dest.op] ?? local)(dest, v)
        }
      }
    },
    if(c) {
      if (truth(read(c.value)) === !!c.until) flow.pc = c.else - 1
    },
    jump(c) {
      flow.pc = c.to - 1
    },
    removeitem(c) {
      frame.get(c.dest.name).values.splice(position({name: c.dest.name, position: c.position}), 1)
    },
    erase(c) {
      const slot = frame.get(c.name)
      slot.data = null
      slot.values = slot.dynamic ? [] : slot.values.map(() => defaults.get(slot.kind))
    },
    add(c) {
      frame.get(c.dest.name).values.push(account(read(c.value)))
    },
    print(c) {
      output.push(account(read(c.value)))
    },
    for(c) {
      {
        const start = read(c.start),
          max = read(c.limit).value
        if (!Number.isInteger(max)) throw Error('Unsupported For limit')
        const step = read(c.step).value
        if (!Number.isInteger(step)) throw Error('Unsupported For step')
        limits[flow.pc] = {max, step}
        const v = local(c.dest, start).value
        if (step < 0 ? v < max : v > max) flow.pc = c.end
      }
    },
    select(c) {
      limits[flow.pc] = account(read(c.value))
    },
    each(c) {
      {
        let items
        if (c.all) items = [...book.sheets.keys()]
        else if (c.dict) items = [...table(c.dict).values()].map(x => x.key)
        else if (c.array) {
          const {values, data} = frame.get(c.array)
          items = data
            ? data.cells.map((_, k) => data.cells[(k % data.h) * data.w + Math.floor(k / data.h)])
            : values.slice()
        } else {
          const range = resolve(c.range)
          const refs = range.refs ?? [range.ref]
          const [height, width] = range.shape?.split('x').map(Number) ?? [1, 1]
          items = c.rows
            ? Array.from({length: height}, (_, row) => ({
                sheet: range.sheet,
                ref: refs[row * width],
                block: width > 1 ? refs[row * width] + ':' + refs[row * width + width - 1] : undefined
              }))
            : refs.map(ref => ({sheet: range.sheet, ref}))
        }
        limits[flow.pc] = {k: 0, items}
        if (items.length) set(c, items[0])
        else flow.pc = c.end
      }
    },
    next(c) {
      if (code[c.begin].op === 'each') {
        const f = code[c.begin],
          state = limits[c.begin],
          k = ++state.k
        if (k < state.items.length) {
          set(f, state.items[k])
          flow.pc = c.begin
        }
      } else {
        const f = code[c.begin]
        const {max, step} = limits[c.begin],
          v = local(f.dest, num(local(f.dest).value + step)).value
        if (step < 0 ? v >= max : v <= max) flow.pc = c.begin
      }
    }
  }
  return c => operations[c.op](c)
}
