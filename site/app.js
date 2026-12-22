import { KINDS, decode, delimiterOf, harms, parse, toXlsx } from '../src/index.js'

const $ = (id) => document.getElementById(id)
const el = (tag, text, className = '') => Object.assign(document.createElement(tag), { textContent: text, className })
const SHOWN = 200
let link

async function open(file) {
  if (!file) return
  if (/\.xlsx?$/i.test(file.name)) return message(file.name, 'That is an Excel file already. This is for CSV files.')
  const { text, encoding, bom } = decode(new Uint8Array(await file.arrayBuffer()))
  const rows = parse(text, delimiterOf(text))
  if (!rows.length) return message(file.name, 'There is nothing in this file.')
  const found = harms(rows)
  const cells = new Map(found.map((f) => [`${f.row}:${f.column}`, f.harm]))
  message(file.name, `${rows.length.toLocaleString('en')} rows, ${Math.max(...rows.map((r) => r.length))} columns`)

  const list = Object.entries(KINDS).flatMap(([kind, does]) => {
    const n = found.filter((f) => f.harm.kind === kind).length
    return n ? [el('li', `${n.toLocaleString('en')} cell${n === 1 ? '' : 's'} would ${does}`, kind === 'long' ? 'mild' : '')] : []
  })
  if (encoding === 'UTF-8' && !bom && /[^\x00-\x7f]/.test(text)) {
    const sample = /[^\s,;]*[^\x00-\x7f][^\s,;]*/.exec(text)[0].slice(0, 30)
    list.push(el('li', `Letters like ${sample} may look like ${new TextDecoder('windows-1252').decode(new TextEncoder().encode(sample))}`))
  }
  $('list').replaceChildren(...(list.length ? list : [el('li', 'Excel would leave everything alone.', 'fine')]))

  // rows with something to see come first when the file is long
  const order = rows.map((_, i) => i).slice(1)
  if (rows.length > SHOWN) { const hit = new Set(found.map((f) => f.row)); order.sort((a, b) => Number(hit.has(b)) - Number(hit.has(a)) || a - b) }
  const head = el('tr', '')
  head.append(...rows[0].map((c) => el('th', c)))
  const body = order.slice(0, SHOWN).map((i) => {
    const tr = el('tr', '')
    tr.append(...rows[i].map((value, c) => {
      const harm = cells.get(`${i}:${c}`)
      const td = el('td', value, harm ? 'harm' : '')
      if (harm) td.append(el('small', harm.becomes))
      return td
    }))
    return tr
  })
  $('table').replaceChildren(head, ...body)
  $('more').textContent = rows.length - 1 > SHOWN ? `Showing ${SHOWN} of ${(rows.length - 1).toLocaleString('en')} rows, the ones that Excel would change first. The file you save has all of them.` : ''

  if (link) URL.revokeObjectURL(link)
  const name = file.name.replace(/\.\w+$/, '')
  link = URL.createObjectURL(new Blob([await toXlsx(rows, { sheet: name })], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }))
  Object.assign($('save'), { href: link, download: `${name}.xlsx`, hidden: false })
}

function message(name, text) {
  $('result').hidden = false
  document.body.classList.add('loaded')
  $('name').textContent = name
  $('sum').textContent = text
  $('save').hidden = true
  for (const id of ['list', 'table', 'more']) $(id).replaceChildren()
}

$('file').onchange = () => { open($('file').files[0]); $('file').value = '' }
$('try').onclick = async () => open(new File([await (await fetch('examples/orders.csv')).blob()], 'orders.csv'))
document.ondragover = (e) => { e.preventDefault(); document.body.classList.add('over') }
document.ondragleave = () => document.body.classList.remove('over')
document.ondrop = (e) => { e.preventDefault(); document.body.classList.remove('over'); open(e.dataTransfer.files[0]) }
