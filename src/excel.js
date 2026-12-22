/** @typedef {{ kind: 'zeros' | 'digits' | 'date' | 'exponent' | 'plus' | 'formula' | 'long', becomes: string, lost: boolean }} Harm */

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']
const MONTH = '(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)'
const show = (/** @type {number} */ day, /** @type {number} */ month) => `${day}-${MONTHS[month][0].toUpperCase()}${MONTHS[month].slice(1)}`

/** What Excel does to a cell when you open the CSV with a double click, or null when it leaves it alone. @param {string} cell @returns {Harm | null} */
export function harm(cell) {
  const v = cell.trim()
  if (v === '' || v.length > 40 && !/^[=+\-@]/.test(v)) return null
  if (/^0\d+$/.test(v)) return { kind: 'zeros', becomes: exponent(v.replace(/^0+(?=\d)/, '')), lost: true }
  if (/^\+\d{5,}$/.test(v)) return { kind: 'plus', becomes: exponent(v.slice(1)), lost: true }
  if (/^-?\d{16,}$/.test(v)) return { kind: 'digits', becomes: exponent(v), lost: true }
  if (/^\d{12,15}$/.test(v)) return { kind: 'long', becomes: exponent(v), lost: false }
  if (/^\d+(\.\d+)?e[+-]?\d{1,3}$/i.test(v)) return { kind: 'exponent', becomes: Number(v).toExponential(2).toUpperCase().replace(/E([+-])(\d)$/, 'E$10$2'), lost: true }
  const day = dateLike(v)
  if (day) return { kind: 'date', becomes: day, lost: true }
  if (/^[=@]/.test(v) || (/^[+-]/.test(v) && !/^[+-]?[\d.,]*%?$/.test(v) && !/^[+-][\d\s().-]+$/.test(v))) return { kind: 'formula', becomes: 'a formula', lost: true }
  return null
}

/** Excel shows at most 11 digits before it switches, and keeps 15. @param {string} digits */
const exponent = (digits) => (digits.replace('-', '').length > 11 ? Number(digits).toExponential(5).replace(/\.?0*e\+?(\d+)$/, 'E+$1') : digits)

/** Part numbers and gene names that Excel takes for a day. @param {string} v */
function dateLike(v) {
  let m = /^(\d{1,2})[-/](\d{1,2})$/.exec(v)
  if (m) {
    const [a, b] = [Number(m[1]), Number(m[2])]
    if (a >= 1 && a <= 12 && b >= 1 && b <= 31) return show(b, a - 1)
    if (b >= 1 && b <= 12 && a >= 1 && a <= 31) return show(a, b - 1)
    return null
  }
  m = new RegExp(`^${MONTH}[-/ ]?(\\d{1,2})$`, 'i').exec(v)
  if (m && Number(m[2]) >= 1 && Number(m[2]) <= 31) return show(Number(m[2]), MONTHS.indexOf(m[1].slice(0, 3).toLowerCase()))
  m = new RegExp(`^(\\d{1,2})[-/ ]?${MONTH}$`, 'i').exec(v)
  if (m && Number(m[1]) >= 1 && Number(m[1]) <= 31) return show(Number(m[1]), MONTHS.indexOf(m[2].slice(0, 3).toLowerCase()))
  return null
}

/** A number that a spreadsheet can hold without changing it. @param {string} cell */
export const isNumber = (cell) => /^-?(0|[1-9]\d{0,14})(\.\d+)?$/.test(cell) && cell.replace(/[-.]/g, '').length <= 15

/**
 * @param {string[][]} rows
 * @returns {{ row: number, column: number, value: string, harm: Harm }[]}
 */
export function harms(rows) {
  return rows.flatMap((cells, row) => cells.flatMap((value, column) => { const h = harm(value); return h ? [{ row, column, value, harm: h }] : [] }))
}

/** Columns where everything under the heading is a plain number stay numbers, so sums and sorting work. @param {string[][]} rows */
export function numberColumns(rows) {
  const width = Math.max(0, ...rows.map((r) => r.length))
  const body = rows.slice(1)
  return Array.from({ length: width }, (_, c) => {
    const cells = body.map((r) => (r[c] ?? '').trim()).filter((v) => v !== '')
    return cells.length > 0 && cells.every(isNumber)
  })
}
