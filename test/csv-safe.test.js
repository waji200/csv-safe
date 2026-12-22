import assert from 'node:assert/strict'
import { spawnSync } from 'node:child_process'
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { test } from 'node:test'
import { fileURLToPath } from 'node:url'
import { inflateRawSync } from 'node:zlib'
import { decode, delimiterOf, harm, letters, numberColumns, parse, toXlsx } from '../src/index.js'
import { crc32 } from '../src/xlsx.js'

/** Take our own workbook apart again. @param {Uint8Array} bytes */
function unzip(bytes) {
  const v = new DataView(bytes.buffer)
  /** @type {Record<string, string>} */
  const files = {}
  for (let at = 0; v.getUint32(at, true) === 0x04034b50;) {
    const [crc, packed, size, name] = [v.getUint32(at + 14, true), v.getUint32(at + 18, true), v.getUint32(at + 22, true), v.getUint16(at + 26, true)]
    const from = at + 30 + name
    const data = inflateRawSync(bytes.subarray(from, from + packed))
    assert.equal(data.length, size)
    assert.equal(crc32(data), crc)
    files[Buffer.from(bytes.subarray(at + 30, from)).toString()] = data.toString()
    at = from + packed
  }
  return files
}

test('reads CSV the way it is written in the wild', () => {
  assert.deepEqual(parse('a,b\r\n"x, ""y""","1\n2"\r\n\r\n'), [['a', 'b'], ['x, "y"', '1\n2']])
  assert.deepEqual(parse('\uFEFFa;b\n1,5;2'), [['a', 'b'], ['1,5', '2']])
  assert.deepEqual(parse('sep=|\na|b\n1|2'), [['a', 'b'], ['1', '2']])
  assert.equal(delimiterOf('a\tb\n1\t2'), '\t')
  assert.equal(delimiterOf('just one column\nx, y'), ',')
  assert.deepEqual(parse(''), [])
})

test('guesses the encoding', () => {
  assert.equal(decode(new TextEncoder().encode('Zoë')).text, 'Zoë')
  assert.deepEqual(decode(Uint8Array.from([0x5a, 0x6f, 0xeb])), { text: 'Zoë', encoding: 'Windows-1252', bom: false })
  assert.equal(decode(Uint8Array.from([0xff, 0xfe, 0x41, 0])).text, 'A')
})

test('knows what Excel does', () => {
  const kind = (/** @type {string} */ v) => harm(v)?.kind ?? null
  assert.deepEqual(harm('00501'), { kind: 'zeros', becomes: '501', lost: true })
  assert.equal(harm('3-4')?.becomes, '4-Mar')
  assert.equal(harm('31/12')?.becomes, '31-Dec')
  assert.equal(harm('SEPT2')?.becomes, '2-Sep')
  assert.equal(harm('MARCH1')?.becomes, '1-Mar')
  assert.equal(harm('2E5')?.becomes, '2.00E+05')
  assert.deepEqual(['12345678901234567', '+4915112345678', '123456789012', '=1+1', '@now', '+cmd', '-A1'].map(kind), ['digits', 'plus', 'long', 'formula', 'formula', 'formula', 'formula'])
  for (const fine of ['', '0', '0.5', '12', '-3.5', '+5%', '12345678901', 'MARC1', '45-67', 'DEC', 'May I', 'hello', '1,234', '2026-01-02', '-', '555-1234']) assert.equal(kind(fine) === null || fine === '-', true, fine)
})

test('writes text as text and numbers as numbers', async () => {
  const rows = parse('id,zip,amount,mixed\n1,01067,12.50,7\n2,10115,-3,x<&>\n')
  assert.deepEqual(numberColumns(rows), [true, false, true, false])
  const files = unzip(await toXlsx(rows, { sheet: 'a/b:c' }))
  const sheet = files['xl/worksheets/sheet1.xml']
  assert.match(sheet, /<c r="A2"><v>1<\/v><\/c>/)
  assert.match(sheet, /<c r="B2" t="inlineStr" s="1"><is><t xml:space="preserve">01067</)
  assert.match(sheet, /x&lt;&amp;&gt;/)
  assert.match(files['xl/workbook.xml'], /name="a b c"/)
})

test('columns past Z', () => assert.deepEqual([0, 25, 26, 701, 702].map(letters), ['A', 'Z', 'AA', 'ZZ', 'AAA']))

test('the command line', () => {
  const cli = fileURLToPath(new URL('../src/cli.js', import.meta.url))
  const orders = fileURLToPath(new URL('../examples/orders.csv', import.meta.url))
  const dir = mkdtempSync(path.join(tmpdir(), 'csv-safe-'))
  const run = (/** @type {string[]} */ ...args) => spawnSync(process.execPath, [cli, ...args], { cwd: dir, encoding: 'utf8' })
  assert.match(run(orders, 'out.xlsx').stdout, /2 cells would lose the zeros/)
  assert.ok(unzip(new Uint8Array(readFileSync(path.join(dir, 'out.xlsx'))))['xl/worksheets/sheet1.xml'].includes('00501'))
  assert.equal(run(orders, '--check').status, 1)
  writeFileSync(path.join(dir, 'fine.csv'), 'a,b\n1,x\n')
  assert.equal(run('fine.csv', '--check').status, 0)
  assert.equal(run('nope.csv').status, 2)
})
