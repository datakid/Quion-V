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
