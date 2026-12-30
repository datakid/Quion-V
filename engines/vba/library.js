import {dateFunctions, formatDate, dateMasks} from './dates.js'
import {val, fault, text, bank, truth, num, str} from './values.js'
export const functions = {
  len: [1, 1],
  ucase: [1, 1],
  lcase: [1, 1],
  trim: [1, 1],
  left: [2, 2],
  right: [2, 2],
  mid: [2, 3],
  cstr: [1, 1],
  clng: [1, 1],
  cint: [1, 1],
  cdbl: [1, 1],
  round: [1, 2],
  sqr: [1, 1],
  iif: [3, 3],
  isempty: [1, 1],
  isnumeric: [1, 1],
  instr: [2, 3],
  replace: [3, 3],
  chrw: [1, 1],
  ascw: [1, 1],
  instrrev: [2, 2],
  sgn: [1, 1],
  choose: [2, 30],
  switch: [2, 30],
  typename: [1, 1],
  iserror: [1, 1],
  dateserial: [3, 3],
  year: [1, 1],
  month: [1, 1],
  day: [1, 1],
  weekday: [1, 1],
  dateadd: [3, 3],
  datediff: [3, 3],
  strconv: [2, 2],
  string: [2, 2],
  val: [1, 1],
  strcomp: [2, 2],
  format: [2, 2],
  chr: [1, 1],
  asc: [1, 1],
  space: [1, 1],
  strreverse: [1, 1],
  abs: [1, 1],
  int: [1, 1],
  fix: [1, 1]
}
export const constants = {
  vbcrlf: '\r\n',
  vbnewline: '\r\n',
  vblf: '\n',
  vbtab: '\t',
  vbnullstring: '',
  vbuppercase: 1,
  vblowercase: 2,
  vbpropercase: 3,
  vbok: 1,
  vbcancel: 2,
  vbyes: 6,
  vbno: 7,
  vbokcancel: 1,
  vbyesnocancel: 3,
  vbyesno: 4,
  vbcritical: 16,
  vbquestion: 32,
  vbexclamation: 48,
  vbinformation: 64,
  vbdefaultbutton1: 0,
  vbdefaultbutton2: 256
}
export const numbers = v => v.filter(x => typeof x.value === 'number').map(x => x.value)
const ranked = (values, direction) => {
  const k = values.at(-1).value
  const n = numbers(values.slice(0, -1)).sort((a, b) => (a - b) * direction)
  if (!Number.isInteger(k) || k < 1 || k > n.length) fault(1004)
  return n[k - 1]
}
export const aggregates = {
  sum: v => numbers(v).reduce((a, b) => a + b, 0),
  min: v => (numbers(v).length ? Math.min(...numbers(v)) : 0),
  max: v => (numbers(v).length ? Math.max(...numbers(v)) : 0),
  count: v => numbers(v).length,
  large: v => ranked(v, -1),
  small: v => ranked(v, 1),
  median: v => {
    const n = numbers(v).sort((a, b) => a - b)
    if (!n.length) throw Error('Unsupported Median of no numbers')
    return (n[(n.length - 1) >> 1] + n[n.length >> 1]) / 2
  },
  average: v => {
    const n = numbers(v)
    if (!n.length) throw Error('Unsupported Average of no numbers')
    return n.reduce((a, b) => a + b, 0) / n.length
  },
  counta: v => v.filter(x => x.type !== 'Empty').length
}
const numeric = {
  sgn: Math.sign,
  round: bank,
  cdbl: x => x,
  cint: x => {
    const n = bank(x)
    if (n < -32768 || n > 32767) throw Error('Unsupported CInt range')
    return n
  },
  sqr: x => {
    if (x < 0) throw Error('Unsupported Sqr of negative')
    return Math.sqrt(x)
  },
  abs: Math.abs,
  int: Math.floor,
  fix: Math.trunc,
  clng: x => {
    const n = x % 1 && Math.abs(x % 1) === 0.5 ? 2 * Math.round(x / 2) : Math.round(x)
    if (Math.abs(n) > 2147483647) throw Error('Unsupported CLng range')
    return n
  }
}
const digits = v => (v.type === 'String' && /^-?\d+$/.test(v.value) ? {type: 'Double', value: Number(v.value)} : v)
export function apply(account, name, [v, ...rest]) {
  if (name === 'typename') return str(v.width ? (v.width === 'integer' ? 'Integer' : 'Long') : v.type)
  if (name === 'choose') {
    if (!Number.isInteger(v.value)) throw Error('Unsupported Choose index')
    return rest[v.value - 1] ?? val('Null', null)
  }
  if (name === 'switch') {
    const all = [v, ...rest]
    if (all.length % 2) fault(5)
    for (let i = 0; i < all.length; i += 2) if (truth(all[i])) return all[i + 1]
    return val('Null', null)
  }
  if (name === 'instrrev') {
    const [source, find] = [v, rest[0]].map(x => {
      if (x.type !== 'String' && x.type !== 'Empty') throw Error('Unsupported argument to InStrRev')
      return String(x.value ?? '')
    })
    return num(find ? source.lastIndexOf(find) + 1 : source.length)
  }
  if (name === 'clng' || name === 'cint' || name === 'cdbl') v = digits(v)
  if (name === 'sheettrim') {
    if (v.type !== 'String' && v.type !== 'Empty') throw Error('Unsupported argument to Trim')
    return account(
      str(
        String(v.value ?? '')
          .replace(/ +/g, ' ')
          .replace(/^ | $/g, '')
      )
    )
  }
  if (name === 'chrw') {
    if (!Number.isInteger(v.value) || v.value < -32768 || v.value > 65535) fault(5)
    return str(String.fromCharCode(v.value & 65535))
  }
  if (name === 'ascw') {
    if (v.type !== 'String' || !v.value) fault(5)
    const code = v.value.charCodeAt(0)
    return num(code > 32767 ? code - 65536 : code)
  }
  if (name === 'iserror') return val('Boolean', v.type === 'Error')
  if (Object.hasOwn(dateFunctions, name)) return dateFunctions[name]([v, ...rest])
  if (name === 'format' && dateMasks.includes(rest[0].value)) return formatDate(v, rest[0].value)
  if (name === 'string') {
    if (!Number.isInteger(v.value) || v.value < 0 || v.value > 100000 || !rest[0].value) fault(5)
    return account(str(String(rest[0].value)[0].repeat(v.value)))
  }
  if (name === 'strconv') {
    const mode = rest[0].value
    if (v.type !== 'String' || ![1, 2, 3].includes(mode)) throw Error('Unsupported StrConv')
    const proper = () => v.value.toLowerCase().replace(/(^|\s)(\S)/g, (_, gap, letter) => gap + letter.toUpperCase())
    return account(str(mode === 1 ? v.value.toUpperCase() : mode === 2 ? v.value.toLowerCase() : proper()))
  }
  if (name === 'round' && rest.length) {
    const digits = rest[0].value
    if (typeof v.value !== 'number' || !Number.isInteger(digits) || digits < 0 || digits > 10)
      throw Error('Unsupported argument to round')
    return num(bank(Number((v.value * 10 ** digits).toPrecision(15))) / 10 ** digits)
  }
  if (name === 'chr') {
    if (!Number.isInteger(v.value) || v.value < 0 || v.value > 127) throw Error('Unsupported Chr code')
    return str(String.fromCharCode(v.value))
  }
  if (name === 'space') {
    if (!Number.isInteger(v.value) || v.value < 0) fault(5)
    if (v.value > 100000) throw Error('Memory budget')
    return account(str(' '.repeat(v.value)))
  }
  if (name === 'asc') {
    if (v.type !== 'String' || !v.value) fault(5)
    const code = v.value.charCodeAt(0)
    if (code > 127) throw Error('Unsupported Asc character')
    return num(code)
  }
  if (name === 'strreverse') {
    if (v.type !== 'String') throw Error('Unsupported argument to strreverse')
    return account(str([...v.value].reverse().join('')))
  }
  if (name === 'strcomp') {
    const [a, b] = [v, rest[0]].map(x => {
      if (x.type !== 'String' && x.type !== 'Empty') throw Error('Unsupported argument to strcomp')
      return String(x.value ?? '')
    })
    return num(a < b ? -1 : a > b ? 1 : 0)
  }
  if (name === 'format') {
    const digits = {0: 0, '0.0': 1, '0.00': 2, '#,##0': 0, '#,##0.0': 1, '#,##0.00': 2, '0%': 0, '0.0%': 1, '0.00%': 2},
      mask = rest[0].value
    if (typeof v.value !== 'number' || !Object.hasOwn(digits, mask)) throw Error('Unsupported Format')
    return account(
      str(
        new Intl.NumberFormat('en-US', {
          style: mask.endsWith('%') ? 'percent' : 'decimal',
          minimumFractionDigits: digits[mask],
          maximumFractionDigits: digits[mask],
          useGrouping: mask.startsWith('#')
        })
          .format(v.value)
          .replace(/^-(?=[0.,]+$)/, '')
      )
    )
  }
  if (name === 'val') {
    if (v.type !== 'String' && v.type !== 'Empty') throw Error('Unsupported argument to val')
    const source = String(v.value ?? '').replace(/[ \t\n]/g, '')
    if (/^&[ho]/i.test(source)) throw Error('Unsupported Val radix')
    return num(Number((/^[+-]?(\d+(\.\d*)?|\.\d+)([ed][+-]?\d+)?/i.exec(source)?.[0] ?? '0').replace(/d/i, 'e')))
  }
  if (name === 'iif') return truth(v) ? rest[0] : rest[1]
  if (name === 'isempty') return val('Boolean', v.type === 'Empty')
  if (name === 'isnumeric') {
    if (v.type === 'String') {
      if (/^\s*-?\d+(\.\d+)?\s*$/.test(v.value)) return val('Boolean', true)
      if (!/\d/.test(v.value)) return val('Boolean', false)
    }
    if (v.type === 'String' || v.type === 'Error' || v.type === 'Date') throw Error('Unsupported argument to ' + name)
    return val('Boolean', v.type !== 'Null')
  }
  if (name === 'instr' || name === 'replace') {
    const all = [v, ...rest],
      start = name === 'instr' && all.length === 3 ? all.shift().value : 1
    const [s, find, to] = all.map(x => {
      if (x.type !== 'String' && x.type !== 'Empty') throw Error('Unsupported argument to ' + name)
      return String(x.value ?? '')
    })
    if (!Number.isInteger(start)) throw Error('Unsupported argument to ' + name)
    if (start < 1) fault(5)
    if (name === 'replace') return account(str(find ? s.split(find).join(to) : s))
    return num(start > s.length ? 0 : s.indexOf(find, start - 1) + 1)
  }
  if (v.type === 'Null') return v
  if (v.type === 'Error') fault(13)
  if (Object.hasOwn(numeric, name)) {
    if (typeof v.value !== 'number') throw Error('Unsupported argument to ' + name)
    const result = numeric[name](v.value)
    return name === 'clng' ? val('Long', result) : name === 'cint' ? val('Integer', result) : num(result)
  }
  if (v.type !== 'String' && v.type !== 'Empty' && (name === 'len' || !['number', 'boolean'].includes(typeof v.value)))
    throw Error('Unsupported argument to ' + name)
  const s = text(v),
    [a, b] = rest.map(x => {
      if (!Number.isInteger(x.value)) throw Error('Unsupported argument to ' + name)
      return x.value
    })
  if (name === 'len') return num(s.length)
  if ((name === 'mid' && (a < 1 || b < 0)) || ((name === 'left' || name === 'right') && a < 0)) fault(5)
  const out =
    name === 'cstr'
      ? s
      : name === 'ucase'
        ? s.toUpperCase()
        : name === 'lcase'
          ? s.toLowerCase()
          : name === 'trim'
            ? s.replace(/^ +| +$/g, '')
            : name === 'left'
              ? s.slice(0, a)
              : name === 'right'
                ? s.slice(Math.max(0, s.length - a))
                : s.slice(a - 1, b === undefined ? undefined : a - 1 + b)
  if ((name === 'ucase' || name === 'lcase') && out.length !== s.length) throw Error('Unsupported case conversion')
  return account(str(out))
}
