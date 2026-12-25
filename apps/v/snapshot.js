import {normalize} from '../../engines/vba/workbook.js'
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
    strings = parts.has('xl/sharedStrings.xml')
      ? [...xml('xl/sharedStrings.xml').querySelectorAll('si')].map(s => s.textContent)
      : []
  const active = Number(book.querySelector('workbookView')?.getAttribute('activeTab') || 0)
  for (const s of book.querySelectorAll('sheet')) {
    const rel = [...rels.querySelectorAll('Relationship')].find(x => x.getAttribute('Id') === s.getAttribute('r:id'))
    const path = rel.getAttribute('Target').replace(/^\/xl\//, ''),
      cells = new Map()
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
      if (f) cell.formula = f.textContent
      cells.set(ref, cell)
    }
    sheets.set(s.getAttribute('name'), cells)
  }
  return {active: [...sheets.keys()][active], sheets}
}
