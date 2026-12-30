import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { fillsCell, formatValue } from '../src/format.js'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const ACCOUNTING = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'

/** Draws one cell of 100 px and returns the horizontal lines at least 15 px long as [y, left, right], and the pixels. */
const draw = (underline, { text = 'gypsy', type = 's', align, merges = [], auto = false, height = 40, ...cell } = {}) => {
  const style = {
    font: { name: 'Arial', size: 11, bold: false, italic: false, underline, strike: false, color: '#000000' }, fill: null,
    border: { left: null, right: null, top: null, bottom: null }, align: { h: 'general', v: 'bottom', wrap: false, indent: 0, ...align }
  }
  const canvas = renderSheet({ cols: [100, 50], rows: [height], autoRows: [auto], cells: [{ r: 0, c: 0, type, text, style, ...cell }], merges, showGrid: false, defaultCol: 64 }, createCanvas, 1)
  const { width, height: h } = canvas, { data } = canvas.getContext('2d').getImageData(0, 0, width, h), lines = []
  for (let y = 0; y < h; y++) {
    for (let x = 0, from = 0; x <= width; x++) {
      if (x < width && data[(y * width + x) * 4] < 60) continue
      if (x - from >= 15) lines.push([y, from, x])
      from = x + 1
    }
  }
  return { lines, height: h, pixels: Buffer.from(data).toString('base64') }
}
const spans = (...args) => draw(...args).lines.map(([, from, to]) => [from, to])
const CELL = [4, 98]

/** The underline of every cell in a file with these <u> elements, the last one also in a conditional format. */
const read = async us => {
  const main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const rels = (type, target) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/${type}" Target="${target}"/></Relationships>`
  const book = await readWorkbook(zip({
    '_rels/.rels': rels('officeDocument', 'xl/workbook.xml'),
    'xl/workbook.xml': `<workbook ${main} xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': rels('worksheet', 'worksheets/sheet1.xml').replace('</Rel', `<Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Rel`),
    'xl/styles.xml': `<styleSheet ${main}><fonts>${us.map(u => `<font><sz val="11"/><name val="Arial"/>${u}</font>`).join('')}</fonts>
      <cellXfs>${us.map((_, i) => `<xf fontId="${i}"/>`).join('')}</cellXfs><dxfs><dxf><font>${us.at(-1)}</font></dxf></dxfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `<worksheet ${main}><sheetData><row r="1">${us.map((_, i) => `<c s="${i}"><v>${i}</v></c>`).join('')}</row><row r="2"><c r="A2"><v>1</v></c></row></sheetData>
      <conditionalFormatting sqref="A2"><cfRule type="expression" dxfId="0" priority="1"><formula>TRUE</formula></cfRule></conditionalFormatting></worksheet>`
  }))
  return (await book.sheet(0)).cells.map(c => c.style.font.underline)
}

test('reads the kinds of underline, in cells and conditional formats', async () => {
  assert.deepEqual(await read(['', '<u val="none"/>', '<u/>', '<u val="single"/>', '<u val="double"/>', '<u val="singleAccounting"/>', '<u val="doubleAccounting"/>']),
    [false, false, true, true, 'double', 'singleAccounting', 'doubleAccounting', 'doubleAccounting'])
})

test('an unknown kind is a single line', async () => {
  assert.deepEqual(await read(['<u val="wavy"/>', '<u val=""/>', '<u val="xdoublex"/>']), [true, true, true, true])
})

test('double: two lines with a gap, as wide as the text', () => {
  const { lines } = draw('double', { text: 'HHHH' })
  assert.equal(lines.length, 2)
  assert.equal(lines[1][0] - lines[0][0], 2)
  assert.ok(lines.every(([, from, to]) => from === 4 && to > 35 && to < 60), JSON.stringify(lines))
})

test('accounting: across the cell for text, booleans and errors, below the descenders', () => {
  assert.deepEqual(spans('singleAccounting'), [CELL])
  assert.deepEqual(spans('doubleAccounting'), [CELL, CELL])
  for (const type of ['b', 'e']) assert.deepEqual(spans('singleAccounting', { type }), [CELL])
  for (const h of ['left', 'center', 'right', 'distributed']) assert.deepEqual(spans('singleAccounting', { align: { h } }), [CELL], h)
  assert.deepEqual(spans('singleAccounting', { align: { h: 'left', indent: 2 } }), [CELL])
  assert.deepEqual(spans('singleAccounting', { align: { h: 'right', indent: 2 } }), [CELL])
})

test('accounting: as wide as a number, unless its format fills the cell', () => {
  for (const align of [{}, { shrink: true }]) {
    const [[from, to]] = spans('singleAccounting', { type: 'n', text: '1234', align })
    assert.ok(from > 55 && to >= 97 && to <= 99, `${from}-${to}`)
  }
  assert.deepEqual(spans('doubleAccounting', { type: 'n', text: ' $1,234.00 ', filled: true }), [CELL, CELL])
})

test('formats that fill the cell', () => {
  assert.deepEqual([[1, ACCOUNTING], [-1, ACCOUNTING], [0, ACCOUNTING], [1, '0.00'], [1, '"*"0'], [1, '\\*0'], [1, '0;* 0'], [-1, '0;* 0'], [1, '0*']].map(a => fillsCell(...a)),
    [true, true, true, false, false, false, false, true, false])
})

// As measured in Excel for Mac 16.94.
test('accounting: the last wrapped line, the width of a merge, not beyond the cell, only the letters of turned text', () => {
  assert.deepEqual(spans('singleAccounting', { text: 'one\n\ntwo', align: { wrap: true }, height: 90 }), [CELL])
  assert.deepEqual(spans('singleAccounting', { merges: [{ r: 0, c: 0, r2: 0, c2: 1 }] }), [[4, 148]])
  assert.deepEqual(spans('singleAccounting', { text: 'H'.repeat(12) }), [CELL])
  assert.deepEqual(spans('doubleAccounting', { type: 'n', text: '1'.repeat(30) }), [])
  assert.deepEqual(spans('singleAccounting', { align: { rotation: 90 }, height: 90 }), [])
})

test('a very long number format does not take long', () => {
  const start = performance.now()
  fillsCell(1, '['.repeat(1e6))
  formatValue(1, '['.repeat(1e6))
  assert.ok(performance.now() - start < 1000)
})

test('accounting underlines make a row without a stored height taller', () => {
  const height = underline => draw(underline, { auto: true, height: 10 }).height
  assert.deepEqual([false, true, 'double', 'singleAccounting', 'doubleAccounting'].map(u => height(u) - height(false)), [0, 0, 0, 3, 3])
})

test('the sample has all kinds', async () => {
  const { cells } = await (await readWorkbook(await readFile(new URL('samples/double-underline.xlsx', import.meta.url)))).sheet(0)
  assert.deepEqual([1, 2, 3, 4].map(r => cells.find(cell => cell.r === r && cell.c === 1).style.font.underline), [true, 'double', 'singleAccounting', 'doubleAccounting'])
  assert.deepEqual([3, 4].map(c => !!cells.find(cell => cell.r === 4 && cell.c === c).filled), [false, true])
})
