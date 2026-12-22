#!/usr/bin/env node
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import path from 'node:path'
import { parseArgs } from 'node:util'
import { KINDS, decode, delimiterOf, harms, letters, parse, toXlsx } from './index.js'

const HELP = `
  csv-safe <file.csv> [out.xlsx]   make an Excel file where everything stays as it is

  --check                          only say what Excel would change. Exits with 1 if it's anything
  --delimiter <character>          when it guesses wrong. "tab" works too
`
const color = Boolean(process.env.FORCE_COLOR) || (process.stdout.isTTY && !process.env.NO_COLOR)
const paint = (/** @type {number} */ a, /** @type {number} */ b) => (/** @type {string | number} */ s) => (color ? `\x1b[${a}m${s}\x1b[${b}m` : String(s))
const bold = paint(1, 22), dim = paint(2, 22), red = paint(31, 39), yellow = paint(33, 39), green = paint(32, 39)

const { values, positionals } = parseArgs({ allowPositionals: true, options: { check: { type: 'boolean' }, delimiter: { type: 'string' }, help: { type: 'boolean', short: 'h' } } })
const [file, target] = positionals
if (values.help || !file) {
  console.log(HELP)
  process.exit(values.help ? 0 : 2)
}
if (!existsSync(file)) {
  console.error(`\n  ${file} does not exist.\n`)
  process.exit(2)
}
const { text, encoding, bom } = decode(readFileSync(file))
const delimiter = values.delimiter === 'tab' ? '\t' : values.delimiter ?? delimiterOf(text)
const rows = parse(text, delimiter)
const found = harms(rows)
const odd = encoding === 'UTF-8' && !bom && /[^\x00-\x7f]/.test(text)

const out = ['', `  ${bold(path.basename(file))}  ${rows.length} rows, ${Math.max(0, ...rows.map((r) => r.length))} columns`, '']
if (found.length || odd) out.push(`  ${yellow(bold('If you had opened it in Excel'))}`, '')
for (const kind of /** @type {(keyof typeof KINDS)[]} */ (Object.keys(KINDS))) {
  const cells = found.filter((f) => f.harm.kind === kind)
  if (!cells.length) continue
  const tint = kind === 'long' ? yellow : red
  out.push(`  ${tint('●')} ${cells.length} cell${cells.length === 1 ? '' : 's'} would ${KINDS[kind]}`)
  for (const c of cells.slice(0, 3)) out.push(`    ${dim(`${letters(c.column)}${c.row + 1}`.padEnd(6))} ${c.value.length > 34 ? `${c.value.slice(0, 33)}…` : c.value}  ${dim('→')}  ${tint(c.harm.becomes)}`)
}
if (odd) {
  const sample = /[^\s,;]*[^\x00-\x7f][^\s,;]*/.exec(text)?.[0] ?? ''
  out.push(`  ${red('●')} Letters like ${sample} may look like ${red(new TextDecoder('windows-1252').decode(new TextEncoder().encode(sample)))}`, `    ${dim('the file is UTF-8 and doesn\'t say so')}`)
}
if (found.length || odd) out.push('')
if (values.check) {
  if (!found.length && !odd) out.push(`  ${green('✓')} Excel would leave everything alone.`, '')
  process.exitCode = found.some((f) => f.harm.lost) || odd ? 1 : 0
} else {
  const to = target ?? `${file.replace(/\.(csv|tsv|txt)$/i, '')}.xlsx`
  writeFileSync(to, await toXlsx(rows, { sheet: path.basename(file).replace(/\.\w+$/, '') }))
  out.push(`  ${green('✓')} Wrote ${bold(path.basename(to))}. Open that one, and everything is as it was.`, '')
}
console.log(out.join('\n'))
