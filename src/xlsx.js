import { numberColumns, isNumber } from './excel.js'

const encoder = new TextEncoder()
const xml = (/** @type {string} */ s) => s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, '').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

/** 0 → A, 26 → AA @param {number} n */
export function letters(n) {
  let s = ''
  for (n++; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s
  return s
}

/** A workbook where text stays text. @param {string[][]} rows @param {{ sheet?: string }} [options] @returns {Promise<Uint8Array>} */
export async function toXlsx(rows, { sheet = 'Sheet1' } = {}) {
  if (rows.length > 1048576) throw new Error('Excel holds 1,048,576 rows at most, and this file has more')
  const numbers = numberColumns(rows)
  const widths = numbers.map((_, c) => Math.min(60, Math.max(8, ...rows.slice(0, 200).map((r) => Math.max(...(r[c] ?? '').split('\n').map((l) => l.length)) + 2))))
  const body = rows.map((cells, r) => `<row r="${r + 1}">${cells.map((value, c) => {
    const at = `${letters(c)}${r + 1}`
    if (value === '') return ''
    if (r > 0 && numbers[c] && isNumber(value.trim())) return `<c r="${at}"><v>${value.trim()}</v></c>`
    return `<c r="${at}" t="inlineStr" s="${r === 0 ? 2 : value.includes('\n') ? 3 : 1}"><is><t xml:space="preserve">${xml(value.slice(0, 32767))}</t></is></c>`
  }).join('')}</row>`).join('')
  const name = xml(sheet.replace(/[\\/?*[\]:]/g, ' ').slice(0, 31).trim() || 'Sheet1').replaceAll('"', '&quot;')

  return zip({
    '[Content_Types].xml': `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`,
    '_rels/.rels': `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `${HEAD}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
    // 49 is the number format "Text", so what you type into these cells later stays as typed too
    'xl/styles.xml': `${HEAD}<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="49" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`,
    'xl/worksheets/sheet1.xml': `${HEAD}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>${widths.length ? `<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"${numbers[i] ? '' : ' style="1"'}/>`).join('')}</cols>` : ''}<sheetData>${body}</sheetData>${rows.length > 1 && widths.length ? `<ignoredErrors><ignoredError sqref="A1:${letters(widths.length - 1)}${rows.length}" numberStoredAsText="1"/></ignoredErrors>` : ''}</worksheet>`,
  })
}

const TABLE = Uint32Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0 })
/** @param {Uint8Array} bytes */
export function crc32(bytes) {
  let c = 0xffffffff
  for (const b of bytes) c = TABLE[(c ^ b) & 255] ^ (c >>> 8)
  return (c ^ 0xffffffff) >>> 0
}

/** @param {Record<string, string>} files @returns {Promise<Uint8Array>} */
async function zip(files) {
  /** @type {Uint8Array[]} */
  const parts = []
  /** @type {Uint8Array[]} */
  const directory = []
  let offset = 0
  for (const [path, text] of Object.entries(files)) {
    const name = encoder.encode(path)
    const data = encoder.encode(text)
    const packed = new Uint8Array(await new Response(new Blob([data]).stream().pipeThrough(new CompressionStream('deflate-raw'))).arrayBuffer())
    const common = (/** @type {DataView} */ v, /** @type {number} */ at) => {
      v.setUint16(at, 20, true); v.setUint16(at + 2, 0x0800, true); v.setUint16(at + 4, 8, true); v.setUint32(at + 6, 0x00210000, true)
      v.setUint32(at + 10, crc32(data), true); v.setUint32(at + 14, packed.length, true); v.setUint32(at + 18, data.length, true); v.setUint16(at + 22, name.length, true)
    }
    const local = new Uint8Array(30 + name.length)
    const l = new DataView(local.buffer)
    l.setUint32(0, 0x04034b50, true)
    common(l, 4)
    local.set(name, 30)
    const central = new Uint8Array(46 + name.length)
    const c = new DataView(central.buffer)
    c.setUint32(0, 0x02014b50, true)
    c.setUint16(4, 20, true)
    common(c, 6)
    c.setUint32(42, offset, true)
    central.set(name, 46)
    parts.push(local, packed)
    directory.push(central)
    offset += local.length + packed.length
  }
  const size = directory.reduce((n, d) => n + d.length, 0)
  const end = new Uint8Array(22)
  const e = new DataView(end.buffer)
  e.setUint32(0, 0x06054b50, true)
  e.setUint16(8, directory.length, true); e.setUint16(10, directory.length, true)
  e.setUint32(12, size, true); e.setUint32(16, offset, true)
  const all = [...parts, ...directory, end]
  const out = new Uint8Array(all.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const p of all) { out.set(p, at); at += p.length }
  return out
}
