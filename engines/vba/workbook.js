import {calculate} from './calc.js'
export const empty = {type: 'Empty', value: null}
export function address(row, col) {
  if (!Number.isInteger(row) || row < 1 || row > 1048576 || !Number.isInteger(col) || col < 1 || col > 16384)
    throw Error('Invalid Cells coordinates')
  let s = ''
  while (col) {
    s = String.fromCharCode(65 + ((col - 1) % 26)) + s
    col = Math.floor((col - 1) / 26)
  }
  return s + row
}
export function normalize(s) {
  const m = /^([A-Z]{1,3})([1-9]\d{0,6})$/i.exec(s)
  if (!m) throw Error('Invalid Range ' + s)
  return address(
    +m[2],
    [...m[1].toUpperCase()].reduce((n, c) => 26 * n + c.charCodeAt(0) - 64, 0)
  )
}
export class VirtualBook {
  constructor(snapshot) {
    this.active = snapshot.active
    this.sheets = structuredClone(snapshot.sheets)
    this.history = []
  }
  cell(sheet, ref, value, span) {
    const name = sheet ?? this.active,
      cells = this.sheets.get(name)
    if (!cells) throw Error('Unknown sheet ' + name)
    const before = cells.get(ref) ?? empty
    if (!value) {
      if (before.formula != null && (before.type === 'Uncached' || this.history.length)) {
        const result = calculate(cells, ref)
        if (result !== null) return {type: 'Double', value: result}
        if (before.type === 'Uncached') throw Error('No formula cache: ' + ref)
        throw Error('Formula ' + ref + ' may be out of date and cannot be recalculated')
      }
      return before.formula != null ? {value: before.value, type: before.type} : before
    }
    this.history.push({name, ref, before, after: value, span})
    cells.set(ref, value)
  }
  diff() {
    const changes = new Map()
    for (const e of this.history) {
      const k = e.name + '!' + e.ref
      changes.set(k, {...e, before: changes.get(k)?.before ?? e.before})
    }
    return [...changes.values()].filter(x => JSON.stringify(x.before) !== JSON.stringify(x.after))
  }
}
export function blank(name = 'Sheet1') {
  return {active: name, sheets: new Map([[name, new Map()]])}
}
