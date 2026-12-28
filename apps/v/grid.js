import {calculate} from '../../engines/vba/calc.js'
const letters = column =>
  (column > 26 ? letters(Math.floor((column - 1) / 26)) : '') + String.fromCharCode(65 + ((column - 1) % 26))
const position = ref => {
  const [, column, row] = /^([A-Z]+)(\d+)$/.exec(ref)
  return [Number(row), [...column].reduce((n, c) => 26 * n + c.charCodeAt(0) - 64, 0)]
}
const element = (tag, text, className) => {
  const node = document.createElement(tag)
  if (text !== undefined) node.textContent = text
  if (className) node.className = className
  return node
}
const quoted = text => {
  const safe = /^[=+\-@\t\r]/.test(text) && !/^-?\d+(\.\d+)?$/.test(text) ? "'" + text : text
  return /[",\r\n]/.test(safe) ? '"' + safe.replaceAll('"', '""') + '"' : safe
}
function download(name, cells, live) {
  const used = [...cells].filter(([, cell]) => cell.type !== 'Empty').map(([ref]) => position(ref))
  const rows = used.reduce((most, [row]) => Math.max(most, row), 0)
  const columns = used.reduce((most, [, column]) => Math.max(most, column), 0)
  if (rows * columns > 1000000) return
  const lines = Array.from({length: rows}, (_, row) =>
    Array.from({length: columns}, (_, column) => {
      const ref = letters(column + 1) + (row + 1)
      const cell = cells.get(ref)
      return cell ? quoted(shown(cell, live && cell.formula != null ? calculate(cells, ref) : null)) : ''
    }).join(',')
  )
  const link = element('a')
  link.href = URL.createObjectURL(new Blob(['\ufeff' + lines.join('\r\n')], {type: 'text/csv'}))
  link.download = name + '.csv'
  link.click()
  setTimeout(() => URL.revokeObjectURL(link.href), 1000)
}
const shown = (cell, result = null) => {
  if (result !== null) return String(result)
  if (cell.type === 'Uncached') return '=' + cell.formula
  if (typeof cell.value === 'boolean') return cell.value ? 'True' : 'False'
  return String(cell.value ?? '')
}
export function drawGrid(host, book, changes = [], pick) {
  if (!host) return
  const sheets = new Map([...book.sheets].map(([name, cells]) => [name, new Map(cells)]))
  const changed = new Set()
  for (const {name, ref, after} of changes) {
    if (!sheets.has(name)) sheets.set(name, new Map())
    sheets.get(name).set(ref, after)
    changed.add(name + '!' + ref)
  }
  const tabs = element('div', undefined, 'gridTabs')
  const frame = element('div', undefined, 'gridFrame')
  const note = element('p')
  const save = element('button', 'Download CSV', 'gridSave')
  save.type = 'button'
  let current
  save.onclick = () => download(current, sheets.get(current) ?? new Map(), changes.length > 0)
  const select = name => {
    current = name
    for (const tab of tabs.children) tab.setAttribute('aria-pressed', String(tab.textContent === name))
    const cells = sheets.get(name) ?? new Map()
    const used = [...cells.keys()].map(position)
    const lastRow = used.reduce((most, [row]) => Math.max(most, row), 8)
    const lastColumn = used.reduce((most, [, column]) => Math.max(most, column), 6)
    const rows = Math.min(lastRow, 100)
    const columns = Math.min(lastColumn, 26)
    const table = element('table', undefined, 'grid')
    const header = table.createTHead().insertRow()
    header.append(element('th'))
    for (let column = 1; column <= columns; column++) {
      const head = element('th', letters(column))
      const width = book.widths?.get(name)?.get(column)
      if (width) head.style.minWidth = head.style.width = width + 'px'
      header.append(head)
    }
    const body = table.createTBody()
    for (let row = 1; row <= rows; row++) {
      const line = body.insertRow()
      line.append(element('th', String(row)))
      for (let column = 1; column <= columns; column++) {
        const ref = letters(column) + row
        const cell = cells.get(ref)
        const result = changes.length && cell?.formula != null ? calculate(cells, ref) : null
        const node = element('td', cell ? shown(cell, result) : '')
        node.dir = 'auto'
        if (result !== null || typeof cell?.value === 'number') node.className = 'number'
        if (changed.has(name + '!' + ref)) node.classList.add('hit')
        if (cell && cell.type !== 'Empty')
          node.title = ref + ' · ' + (cell.formula != null ? '=' + cell.formula : shown(cell))
        line.append(node)
      }
    }
    frame.dir = book.rtl?.has(name) ? 'rtl' : 'ltr'
    frame.replaceChildren(table)
    note.textContent = lastRow > rows || lastColumn > columns ? 'Showing the first 100 rows and 26 columns.' : ''
  }
  for (const name of sheets.keys()) {
    const tab = element('button', name)
    tab.type = 'button'
    tab.onclick = () => {
      select(name)
      pick?.(name)
    }
    tabs.append(tab)
  }
  host.replaceChildren(tabs, frame, note, save)
  select(changes[0]?.name ?? book.active)
  if (pick && book.sheets.size > 1)
    host.prepend(element('p', 'Macros run with the sheet you pick here as the active sheet: ' + book.active))
}
