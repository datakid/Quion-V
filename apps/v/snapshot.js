import {shiftFormula} from '../../engines/vba/formulas.js'
import {normalize} from '../../engines/vba/workbook.js'
const point = ref => {
  const [, column, row] = /^([A-Z]+)(\d+)$/.exec(ref)
  return [Number(row), [...column].reduce((n, c) => 26 * n + c.charCodeAt(0) - 64, 0)]
}
function shared(master, ref) {
  const [row, column] = point(ref)
  const [top, left] = point(master.ref)
  try {
    return master.text
      .split(/("(?:[^"]|"")*")/)
      .map((part, i) => (i % 2 ? part : shiftFormula(part, row - top, column - left)))
      .join('')
  } catch {
    return master.text
  }
}
export function snapshot(parts) {
  const xml = path => {
    const s = new TextDecoder('utf-8', {fatal: true}).decode(parts.get(path))
    if (/<!DOCTYPE/i.test(s)) throw Error('Unsupported XML')
    const doc = new DOMParser().parseFromString(s, 'application/xml')
    if (doc.querySelector('parsererror')) throw Error('Invalid XML')
    return doc
  }
  const book = xml('xl/workbook.xml'),
    rels = xml('xl/_rels/workbook.xml.rels'),
    sheets = new Map(),
    codeNames = new Map(),
    tables = [],
    rtl = new Set(),
    widths = new Map(),
    strings = parts.has('xl/sharedStrings.xml')
      ? [...xml('xl/sharedStrings.xml').querySelectorAll('si')].map(s => s.textContent)
      : []
  const active = Number(book.querySelector('workbookView')?.getAttribute('activeTab') || 0)
  for (const s of book.querySelectorAll('sheet')) {
    const rel = [...rels.querySelectorAll('Relationship')].find(x => x.getAttribute('Id') === s.getAttribute('r:id'))
    const path = rel.getAttribute('Target').replace(/^\/xl\//, ''),
      cells = new Map(),
      masters = new Map()
    for (const c of xml('xl/' + path).querySelectorAll('c')) {
      const ref = normalize(c.getAttribute('r')),
        t = c.getAttribute('t'),
        v = c.querySelector('v')?.textContent,
        f = c.querySelector('f'),
        cell = {}
      if (t === 'inlineStr') Object.assign(cell, {type: 'String', value: c.querySelector('is')?.textContent ?? ''})
      else if (v == null || (v === '' && t !== 'str'))
        Object.assign(cell, {type: f ? 'Uncached' : 'Empty', value: null})
      else if (t === 's') Object.assign(cell, {type: 'String', value: strings[+v]})
      else if (t === 'b') Object.assign(cell, {type: 'Boolean', value: v === '1'})
      else if (!t || t === 'n') Object.assign(cell, {type: 'Double', value: Number(v)})
      else Object.assign(cell, {type: t === 'e' ? 'Error' : t === 'd' ? 'Date' : 'String', value: v})
      if (f) {
        const group = f.getAttribute('t') === 'shared' ? f.getAttribute('si') : null
        if (group !== null && f.textContent) masters.set(group, {ref, text: f.textContent})
        cell.formula = !f.textContent && masters.has(group) ? shared(masters.get(group), ref) : f.textContent
      }
      cells.set(ref, cell)
    }
    const name = s.getAttribute('name')
    sheets.set(name, cells)
    const view = xml('xl/' + path)
      .querySelector('sheetView')
      ?.getAttribute('rightToLeft')
    if (view === '1' || view === 'true') rtl.add(name)
    const columns = new Map()
    for (const col of xml('xl/' + path).querySelectorAll('cols > col')) {
      const width = Number(col.getAttribute('width'))
      const last = Math.min(Number(col.getAttribute('max')), 256)
      for (let at = Number(col.getAttribute('min')); width > 0 && at <= last; at++)
        columns.set(at, Math.min(Math.round(width * 7 + 5), 420))
    }
    widths.set(name, columns)
    const codeName = xml('xl/' + path)
      .querySelector('sheetPr')
      ?.getAttribute('codeName')
    if (codeName) codeNames.set(codeName.toLowerCase(), name)
    const links = 'xl/' + path.replace(/([^/]+)$/, '_rels/$1.rels')
    if (!parts.has(links)) continue
    for (const link of xml(links).querySelectorAll('Relationship')) {
      const target = /tables\/table\d+\.xml$/.exec(link.getAttribute('Target'))?.[0]
      if (!target || !parts.has('xl/' + target)) continue
      const table = xml('xl/' + target).documentElement
      const [from, to = from] = table.getAttribute('ref').split(':')
      tables.push({
        name: table.getAttribute('displayName'),
        sheet: name,
        from: normalize(from),
        to: normalize(to),
        header: Number(table.getAttribute('headerRowCount') ?? 1),
        totals: Number(table.getAttribute('totalsRowCount') ?? 0)
      })
    }
  }
  return {active: [...sheets.keys()][active], sheets, codeNames, tables, rtl, widths}
}
