import {normalize, address} from './workbook.js'
import {str} from './values.js'
export function block(text) {
  const [from, to = from, extra] = String(text).split(':').map(normalize)
  if (extra) throw Error('Invalid Range ' + text)
  const at = a => {
      const [, c, n] = /([A-Z]+)(\d+)/.exec(a)
      return [+n, [...c].reduce((v, x) => 26 * v + x.charCodeAt(0) - 64, 0)]
    },
    [y1, x1] = at(from),
    [y2, x2] = at(to),
    h = Math.abs(y2 - y1) + 1,
    w = Math.abs(x2 - x1) + 1
  if (h * w > 10000) throw Error('Range over 10000 cells')
  return h * w > 1
    ? {
        ref: from,
        shape: h + 'x' + w,
        refs: Array.from({length: h * w}, (_, k) =>
          address(Math.min(y1, y2) + Math.floor(k / w), Math.min(x1, x2) + (k % w))
        )
      }
    : {ref: from}
}
export const columnOf = v =>
  typeof v.value === 'string' ? [...v.value.toUpperCase()].reduce((a, x) => 26 * a + x.charCodeAt(0) - 64, 0) : v.value
export const split = ref => {
  const [, c, n] = /([A-Z]+)(\d+)/.exec(ref)
  return [+n, columnOf(str(c))]
}
export function jump(book, sheet, ref, dir) {
  const cells = book.sheets.get(sheet)
  if (!cells) throw Error('Unknown sheet ' + sheet)
  let [row, column] = split(ref)
  const across = dir === 'xltoleft' || dir === 'xltoright',
    step = dir === 'xlup' || dir === 'xltoleft' ? -1 : 1
  const along = [...cells]
      .filter(([, v]) => v.type !== 'Empty' || v.formula != null)
      .map(([k]) => split(k))
      .filter(([y, x]) => (across ? y === row : x === column))
      .map(([y, x]) => (across ? x : y)),
    filled = new Set(along)
  let at = across ? column : row
  if (filled.has(at) && filled.has(at + step)) while (filled.has(at + step)) at += step
  else {
    const ahead = along.filter(x => (x - at) * step > 0)
    at = ahead.length
      ? ahead.reduce((a, b) => (step > 0 ? Math.min(a, b) : Math.max(a, b)))
      : step > 0
        ? across
          ? 16384
          : 1048576
        : 1
  }
  return across ? address(row, at) : address(at, column)
}
