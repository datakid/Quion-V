const point = ref => {
  const [, column, row] = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(ref)
  return [Number(row), [...column.toUpperCase()].reduce((n, c) => 26 * n + c.charCodeAt(0) - 64, 0)]
}
const name = column =>
  (column > 26 ? name(Math.floor((column - 1) / 26)) : '') + String.fromCharCode(65 + ((column - 1) % 26))
const unsupported = () => {
  throw Error('unsupported formula')
}
function evaluate(cells, ref, path) {
  const cell = cells.get(ref)
  if (!cell) return 0
  if (cell.formula == null) {
    if (cell.type === 'Empty') return 0
    return typeof cell.value === 'number' ? cell.value : unsupported()
  }
  if (path.has(ref) || path.size > 64) unsupported()
  path.add(ref)
  const tokens = cell.formula.match(/\$?[A-Z]{1,3}\$?\d+|\d+(?:\.\d+)?|SUM\(|[-+*/():,]|\S/gi) ?? []
  let at = 0
  const isRef = token => /^\$?[A-Z]{1,3}\$?\d+$/i.test(token ?? '')
  const plain = token => token.replaceAll('$', '').toUpperCase()
  const take = token => tokens[at]?.toUpperCase() === token && ++at
  const expression = () => {
    let value = term()
    for (;;)
      if (take('+')) value += term()
      else if (take('-')) value -= term()
      else return value
  }
  const term = () => {
    let value = factor()
    for (;;)
      if (take('*')) value *= factor()
      else if (take('/')) value /= factor() || unsupported()
      else return value
  }
  const argument = () => {
    if (!isRef(tokens[at]) || tokens[at + 1] !== ':') return expression()
    const [top, left] = point(tokens[at])
    const [bottom, right] = isRef(tokens[at + 2]) ? point(tokens[at + 2]) : unsupported()
    at += 3
    if ((Math.abs(bottom - top) + 1) * (Math.abs(right - left) + 1) > 10000) unsupported()
    let total = 0
    for (let row = Math.min(top, bottom); row <= Math.max(top, bottom); row++)
      for (let column = Math.min(left, right); column <= Math.max(left, right); column++) {
        const item = cells.get(name(column) + row)
        if (item?.formula != null || typeof item?.value === 'number') total += evaluate(cells, name(column) + row, path)
      }
    return total
  }
  const factor = () => {
    if (take('-')) return -factor()
    if (take('+')) return factor()
    if (take('(')) {
      const value = expression()
      return take(')') ? value : unsupported()
    }
    if (take('SUM(')) {
      let total = argument()
      while (take(',')) total += argument()
      return take(')') ? total : unsupported()
    }
    const token = tokens[at++]
    if (isRef(token)) return evaluate(cells, plain(token), path)
    return /^\d/.test(token ?? '') ? Number(token) : unsupported()
  }
  const value = expression()
  path.delete(ref)
  return at === tokens.length && Number.isFinite(value) ? value : unsupported()
}
export function calculate(cells, ref) {
  try {
    return Number(evaluate(cells, ref, new Set()).toPrecision(15))
  } catch {
    return null
  }
}
