import {empty, address} from './workbook.js'
import {defaults, fault, truth, num, str} from './values.js'

import {split} from './ranges.js'

export function createOperations({run, frame, limits, code, flow, evaluator}) {
  const {book, output, skipped, account} = run
  const {local, sheetNamed, single, resolve, cell, call, set, member, table, keyOf, entryAccess, deleteRows, read} =
    evaluator
  return function execute(c) {
    if (c.op === 'exit') {
      run.err = 0
      return 'exit'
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
      const values = from.map(ref => account({...book.cell(fromSheet, ref, undefined, run.current)}))
      values.forEach((v, k) =>
        book.cell(target.sheet ?? book.active, address(top + Math.floor(k / w), left + (k % w)), v, run.current)
      )
    }
    if (c.op === 'rowdelete') deleteRows(c)
    if (c.op === 'skip') skipped.push(c.span)
    if (c.op === 'setsheet') frame.get(c.name).values[0] = sheetNamed(c.sheet)
    if (c.op === 'setrange') frame.get(c.name).values[0] = single(c.range)
    if (c.op === 'handler') {
      flow.resume = c.resume
      flow.handler = c.to ?? null
      flow.active = false
      run.err = 0
    }
    if (c.op === 'resume') {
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
    if (c.op === 'redim') {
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
    if (c.op === 'if' && truth(read(c.value)) === !!c.until) flow.pc = c.else - 1
    if (c.op === 'jump') flow.pc = c.to - 1
    if (c.op === 'add') frame.get(c.dest.name).values.push(account(read(c.value)))
    if (c.op === 'print') output.push(account(read(c.value)))
    if (c.op === 'for') {
      const start = read(c.start),
        max = read(c.limit).value
      if (!Number.isInteger(max)) throw Error('Unsupported For limit')
      const step = read(c.step).value
      if (!Number.isInteger(step)) throw Error('Unsupported For step')
      limits[flow.pc] = {max, step}
      const v = local(c.dest, start).value
      if (step < 0 ? v < max : v > max) flow.pc = c.end
    }
    if (c.op === 'select') limits[flow.pc] = account(read(c.value))
    if (c.op === 'each') {
      let items
      if (c.all) items = [...book.sheets.keys()]
      else if (c.dict) items = [...table(c.dict).values()].map(x => x.key)
      else if (c.array) items = frame.get(c.array).values.slice()
      else {
        const range = resolve(c.range)
        items = (range.refs ?? [range.ref]).map(ref => ({sheet: range.sheet, ref}))
      }
      limits[flow.pc] = {k: 0, items}
      if (items.length) set(c, items[0])
      else flow.pc = c.end
    }
    if (c.op === 'next' && code[c.begin].op === 'each') {
      const f = code[c.begin],
        state = limits[c.begin],
        k = ++state.k
      if (k < state.items.length) {
        set(f, state.items[k])
        flow.pc = c.begin
      }
    } else if (c.op === 'next') {
      const f = code[c.begin]
      const {max, step} = limits[c.begin],
        v = local(f.dest, num(local(f.dest).value + step)).value
      if (step < 0 ? v >= max : v <= max) flow.pc = c.begin
    }
  }
}
