export function shiftFormula(formula, rows, columns) {
  if (!rows && !columns) return formula
  if (/["'![]/.test(formula) || /(^|[^A-Z0-9$])\$?[A-Z]{1,3}:\$?[A-Z]{1,3}($|[^A-Z0-9$])/i.test(formula))
    throw Error('Unsupported relative formula fill')
  const letters = number => {
    let name = ''
    for (let n = number; n; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + ((n - 1) % 26)) + name
    return name
  }
  const number = name => [...name.toUpperCase()].reduce((n, c) => 26 * n + c.charCodeAt(0) - 64, 0)
  return formula.replace(
    /(?<![A-Z0-9_.])(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)(?![A-Z0-9_(])/gi,
    (_, fixedColumn, column, fixedRow, row) =>
      fixedColumn +
      (fixedColumn ? column : letters(number(column) + columns)) +
      fixedRow +
      (fixedRow ? row : Number(row) + rows)
  )
}
export function fromR1C1(formula, row, column) {
  if (!formula.startsWith('=') || /["'!\[\]]{2}|["'!]/.test(formula)) throw Error('Unsupported FormulaR1C1 text')
  const letters = number =>
    (number > 26 ? letters(Math.floor((number - 1) / 26)) : '') + String.fromCharCode(65 + ((number - 1) % 26))
  return formula.replace(/(?<![A-Za-z_])R(\[-?\d+\]|\d*)C(\[-?\d+\]|\d*)(?![A-Za-z0-9_(])/g, (_, r, c) => {
    const resolve = (part, base) =>
      !part ? [base, false] : part[0] === '[' ? [base + Number(part.slice(1, -1)), false] : [Number(part), true]
    const [y, fixedRow] = resolve(r, row)
    const [x, fixedColumn] = resolve(c, column)
    if (x < 1 || y < 1) throw Error('FormulaR1C1 points outside the sheet')
    return (fixedColumn ? '$' : '') + letters(x) + (fixedRow ? '$' : '') + y
  })
}
