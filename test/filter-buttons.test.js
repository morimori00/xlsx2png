import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const rel = (id, type, target) => `<Relationship Id="${id}" Type="http://x/${type}" Target="${target}"/>`
/** Sheet with cells in A1:D3; `after` follows its sheetData, `table` is the XML of a table. */
const sheet = async (after, table) => (await readWorkbook(zip({
  '_rels/.rels': `<Relationships>${rel('a', 'officeDocument', 'wb.xml')}</Relationships>`, 'wb.xml': '<workbook><sheets><sheet name="S" r:id="r1"/></sheets></workbook>',
  '_rels/wb.xml.rels': `<Relationships>${rel('r1', 'worksheet', 's.xml')}</Relationships>`,
  ...(table && { '_rels/s.xml.rels': `<Relationships>${rel('t', 'table', 't.xml')}</Relationships>`, 't.xml': table }),
  's.xml': `<worksheet><sheetData>${[1, 2, 3].map(r => `<row r="${r}">${[...'ABCD'].map(c => `<c r="${c}${r}"><v>1</v></c>`).join('')}</row>`).join('')}</sheetData>${after}</worksheet>`
}))).sheet(0)
const filters = async (...args) => (await sheet(...args)).filters.map(({ r, c, filtered, sorted }) => 'ABCD'[c] + (r + 1) + (filtered ? ' filtered' : '') + (sorted ? ` ${sorted}` : ''))
const criteria = '<filters><filter val="1"/></filters>'

test('buttons of the filter of a sheet: filtered, sorted, hidden', async () => {
  assert.deepEqual(await filters(''), [])
  assert.deepEqual(await filters('<autoFilter ref="B2:D3"/>'), ['B2', 'C2', 'D2'])
  assert.deepEqual(await filters(`<autoFilter ref="$A$1:$D$3"><filterColumn colId="0">${criteria}</filterColumn><filterColumn colId="1" hiddenButton="1">${criteria}</filterColumn><filterColumn colId="3"><colorFilter dxfId="0"/></filterColumn>
    <sortState ref="A2:D3"><sortCondition ref="C2:C3"/><sortCondition descending="1" ref="D2:D3"/></sortState></autoFilter>`), ['A1 filtered', 'C1 up', 'D1 filtered down'])
  assert.deepEqual(await filters('<autoFilter ref="A1:B3"/><sortState ref="A1:B3"><sortCondition ref="A1:A3"/></sortState>'), ['A1', 'B1'], 'the sort state of another range')
})

test('showButton="0" moves the button to the next column', async () => {
  const moved = c => `<filterColumn colId="${c}" showButton="0"/>`
  assert.deepEqual(await filters(`<autoFilter ref="A1:D3"><filterColumn colId="0" showButton="0">${criteria}</filterColumn>${moved(1)}</autoFilter>`), ['C1 filtered', 'D1'])
  assert.deepEqual(await filters(`<autoFilter ref="A1:C3">${moved(0)}${moved(1)}${moved(2)}</autoFilter>`), [])
})

test('buttons of a table, also of one without a style', async () => {
  const table = (attrs, filter) => filters('', `<table ref="A1:B3" ${attrs}>${filter}</table>`)
  const sort = '<sortState ref="A2:B3"><sortCondition descending="1" ref="B2:B3"/></sortState>'
  assert.deepEqual(await table('', `<autoFilter ref="A1:B3"/>${sort}`), ['A1', 'B1 down'])
  assert.deepEqual(await table('', '<tableStyleInfo name="TableStyleMedium2"/>'), [], 'buttons off')
  assert.deepEqual(await table('headerRowCount="0"', '<autoFilter ref="A1:B3"/>'), [])
})

test('bad input gives no buttons, or those inside the used range', async () => {
  for (const ref of ['', 'ref=""', 'ref="nonsense"', 'ref="A0:B3"', 'ref="A9:B12"', 'ref="ZZZZ1:ZZZZZ2"', 'ref="C1:A3"']) assert.deepEqual(await filters(`<autoFilter ${ref}/>`), [], ref)
  assert.equal((await filters('<autoFilter ref="A1:XFD1048576"/>')).length, 4)
  assert.deepEqual(await filters('<autoFilter ref="A1:A3"><filterColumn/><filterColumn colId="x" hiddenButton="1"/><filterColumn colId="-1"/><sortState><sortCondition/><sortCondition ref=""/><sortCondition ref="?"/></sortState></autoFilter>'), ['A1'])
})

/** Draws one button in cell A1 and returns a function that gives the red part of a pixel. */
const draw = (button, { cols = [40, 40], rows = [20, 20], merges = [] } = {}) => {
  const canvas = renderSheet({ cols, rows, autoRows: rows.map(() => false), cells: [], merges, showGrid: false, defaultCol: 64, filters: [{ r: 0, c: 0, ...button }] }, createCanvas, 1)
  const { width, height } = canvas, { data } = canvas.getContext('2d').getImageData(0, 0, width, height)
  return (x, y) => data[((y + 1) * width + x + 1) * 4] // 1px is left free around the sheet
}
const ink = (at, x, y) => at(x, y) < 160

test('a button of 17 px is at the bottom right of the cell, inside the gridlines', () => {
  const at = draw({})
  for (const [x, y] of [[23, 2], [39, 2], [23, 18], [39, 18]]) assert.equal(at(x, y), 0xab, `${x},${y}`)
  for (const [x, y] of [[22, 10], [40, 10], [30, 1], [30, 19]]) assert.equal(at(x, y), 255, `${x},${y}`)
  assert.equal(draw({}, { rows: [40] })(23, 22), 0xab)
  assert.equal(draw({}, { rows: [20, 20], merges: [{ r: 0, c: 0, r2: 1, c2: 0 }] })(23, 22), 0xab, 'at the bottom of a merge')
})

test('the picture shows filter and sort', () => {
  // Points of the triangle in the middle, the small one, the rim of the funnel, and the heads of the arrows up and down.
  const marks = button => { const at = draw(button); return [[29, 9], [28, 12], [37, 6], [33, 7], [33, 12]].map(([x, y]) => +ink(at, x, y)).join('') }
  assert.deepEqual([{}, { filtered: true }, { sorted: 'up' }, { sorted: 'down' }].map(marks), ['10000', '01111', '01010', '01001'])
  assert.ok(ink(draw({ filtered: true, sorted: 'up' }), 27, 9), 'the arrow is left of the funnel')
})

test('hidden and tiny cells', () => {
  const blank = size => { const at = draw({}, size); for (let x = 0; x < 20; x++) if (at(x, 1) !== 255) return false; return true }
  for (const size of [{ cols: [0, 40] }, { rows: [0, 20] }, { cols: [2, 40] }, { rows: [3, 20] }]) assert.ok(blank(size), JSON.stringify(size))
  assert.equal(draw({}, { cols: [12, 40] })(1, 5), 0xab, 'cut to the width of the cell')
})

test('sample', async () => {
  const { filters } = await (await readWorkbook(await readFile(new URL('samples/filter-buttons.xlsx', import.meta.url)))).sheet(0)
  assert.equal(filters.filter(f => f.r === 2).length, 8)
  assert.equal(filters.length, 8 + 5 + 2 + 3 + 3 + 3 + 3 + 2 + 3)
})
