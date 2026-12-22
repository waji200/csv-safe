/**
 * Bytes to text. Excel writes CSV files in at least three ways.
 * @param {Uint8Array} bytes @returns {{ text: string, encoding: string, bom: boolean }}
 */
export function decode(bytes) {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return { text: new TextDecoder('utf-16le').decode(bytes), encoding: 'UTF-16', bom: true }
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return { text: new TextDecoder('utf-16be').decode(bytes), encoding: 'UTF-16', bom: true }
  const bom = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf
  try {
    return { text: new TextDecoder('utf-8', { fatal: true }).decode(bytes), encoding: 'UTF-8', bom }
  } catch {
    return { text: new TextDecoder('windows-1252').decode(bytes), encoding: 'Windows-1252', bom: false }
  }
}

/** Comma, semicolon, tab or bar: whichever splits the first lines into the same number of parts. @param {string} text */
export function delimiterOf(text) {
  const said = /^sep=(.)\r?\n/i.exec(text)
  if (said) return said[1]
  let best = ','
  let score = 0
  for (const d of [',', ';', '\t', '|']) {
    const rows = parse(text.slice(0, 20000), d).slice(0, 20)
    const width = rows[0]?.length ?? 1
    const same = rows.filter((r) => r.length === width).length / Math.max(1, rows.length)
    const value = width > 1 ? same * 10 + Math.min(width, 9) / 10 : 0
    if (value > score) { score = value; best = d }
  }
  return best
}

/** @param {string} text @param {string} [delimiter] @returns {string[][]} */
export function parse(text, delimiter = delimiterOf(text)) {
  text = text.replace(/^\uFEFF/, '').replace(/^sep=.\r?\n/i, '')
  /** @type {string[][]} */
  const rows = []
  /** @type {string[]} */
  let row = []
  let cell = ''
  let quoted = false
  for (let i = 0; i < text.length; i++) {
    const c = text[i]
    if (quoted) {
      if (c === '"' && text[i + 1] === '"') { cell += '"'; i++ }
      else if (c === '"') quoted = false
      else cell += c
    } else if (c === '"' && cell === '') quoted = true
    else if (c === delimiter) { row.push(cell); cell = '' }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++
      row.push(cell)
      rows.push(row)
      row = []
      cell = ''
    } else cell += c
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row) }
  while (rows.length && rows.at(-1)?.every((c) => c === '')) rows.pop()
  return rows
}
