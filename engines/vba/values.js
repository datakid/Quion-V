import {empty} from './workbook.js'
export const val = (type, value) => ({type, value}),
  num = n => val('Double', n),
  str = s => val('String', s)
export const defaults = new Map([
  ['variant', empty],
  ['long', val('Long', 0)],
  ['integer', val('Integer', 0)],
  ['double', num(0)],
  ['boolean', val('Boolean', false)],
  ['date', val('Date', 0)],
  ['string', str('')]
])
export const fault = number => {
  throw Object.assign(Error('VBA error ' + number), {number})
}
export function text(v) {
  if (v.type === 'Date' || v.type === 'Error') throw Error('Unsupported ' + v.type + ' to text')
  if (v.value == null) return ''
  if (typeof v.value === 'boolean') return v.value ? 'True' : 'False'
  if (typeof v.value !== 'number') return String(v.value)
  const size = Math.abs(v.value)
  if (size && (size >= 1e15 || size < 1e-4)) throw Error('Unsupported number formatting')
  return String(Number(v.value.toPrecision(15)))
}
export function cast(kind, v) {
  if (kind === 'variant' || kind === v.type.toLowerCase()) return v
  if (v.type === 'Null') fault(94)
  if (v.type === 'Error') fault(13)
  if (kind === 'date') {
    if (v.type === 'Empty') return val('Date', 0)
    if (typeof v.value === 'number') return val('Date', v.value)
    throw Error('Unsupported Date conversion')
  }
  if (v.type === 'Date') throw Error('Unsupported Date conversion')
  if (kind === 'string') return str(text(v))
  if (kind === 'boolean') {
    if (v.type === 'Empty') return val('Boolean', false)
    if (typeof v.value === 'number') return val('Boolean', v.value !== 0)
    throw Error('Unsupported Boolean conversion')
  }
  let n = v.type === 'Empty' ? 0 : typeof v.value === 'boolean' ? (v.value ? -1 : 0) : v.value
  if (typeof n === 'string') {
    if (/^-?\d+$/.test(n)) n = Number(n)
    else if (n.trim() && !Number.isNaN(Number(n.replaceAll(',', ''))))
      throw Error('Unsupported numeric string conversion')
    else fault(13)
  }
  if (kind !== 'double') {
    n = bank(n) || 0
    const max = kind === 'integer' ? 32768 : 2147483648
    if (n >= max || n < -max) fault(6)
  }
  return val(defaults.get(kind).type, n)
}
export const bank = x => (x % 1 && Math.abs(x % 1) === 0.5 ? 2 * Math.round(x / 2) : Math.round(x))
export function truth(v) {
  if (v.type === 'Null' || v.type === 'Empty') return false
  if ((typeof v.value !== 'number' && typeof v.value !== 'boolean') || v.type === 'Error') fault(13)
  return !!v.value
}
export function compare(op, a, b) {
  const blank = (v, o) =>
      v.type === 'Empty' ? (typeof o.value === 'string' ? '' : typeof o.value === 'boolean' ? false : 0) : v.value,
    x = blank(a, b),
    y = blank(b, a)
  if (typeof x !== typeof y || (typeof x === 'boolean' && op !== '=' && op !== '<>'))
    throw Error('Unsupported comparison')
  return val(
    'Boolean',
    op === '='
      ? x === y
      : op === '<>'
        ? x !== y
        : op === '<'
          ? x < y
          : op === '>'
            ? x > y
            : op === '<='
              ? x <= y
              : x >= y
  )
}
export function like(a, b) {
  if (![a, b].every(x => x.type === 'String' || x.type === 'Empty')) throw Error('Unsupported Like operand')
  const p = String(b.value ?? '')
  if (p.length > 256 || p.split('*').length > 9) throw Error('Unsupported Like pattern')
  const source = p.replace(/\[(!?)([^\]]*)\]|\[|\*+|\?|#|[^*?#\[]/g, (m, not, set) => {
    if (m === '[') fault(93)
    if (set !== undefined) return set ? '[' + (not ? '^' : '') + set.replace(/[\\^]/g, '\\$&') + ']' : not ? '!' : ''
    return m[0] === '*'
      ? '[\\s\\S]*'
      : m === '?'
        ? '[\\s\\S]'
        : m === '#'
          ? '[0-9]'
          : m.replace(/[.+^${}()|\]\\]/g, '\\$&')
  })
  return new RegExp('^(?:' + source + ')$').test(String(a.value ?? ''))
}
export function number(v) {
  if (v.type === 'Empty') return 0
  if (typeof v.value === 'boolean') return v.value ? -1 : 0
  if (typeof v.value === 'number') return v.value
  if (v.type === 'String' && v.value.trim() && !Number.isNaN(Number(v.value.replaceAll(',', ''))))
    throw Error('Unsupported arithmetic on a numeric string')
  fault(13)
}
export const copy = s => ({
  ...s,
  values: s.values?.slice(),
  fields: s.fields && new Map([...s.fields].map(([k, f]) => [k, copy(f)]))
})
