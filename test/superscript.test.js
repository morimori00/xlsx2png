import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

/** Draws one cell in a column of 100 px and returns the height of the image and the box around the ink. */
const draw = (script, { text = 'HHH', type = 's', size = 20, row = 60, auto = false, underline = false, ...align } = {}) => {
  const style = {
    font: { name: 'Arial', size, bold: false, italic: false, underline, strike: false, color: '#000000', ...(script && { script }) }, fill: null,
    border: { left: null, right: null, top: null, bottom: null }, align: { h: 'left', v: 'bottom', wrap: false, indent: 0, ...align }
  }
  const sheet = { cols: [100], rows: [row], autoRows: [auto], cells: [{ r: 0, c: 0, type, text, style }], merges: [], showGrid: false, defaultCol: 64 }
  const canvas = renderSheet(sheet, createCanvas, 1), { width, height } = canvas, { data } = canvas.getContext('2d').getImageData(0, 0, width, height)
  let left = width, top = height, right = -1, bottom = -1
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      if (data[(y * width + x) * 4] > 128) continue
      left = Math.min(left, x); right = Math.max(right, x); top = Math.min(top, y); bottom = Math.max(bottom, y)
    }
  }
  return { height, top, bottom, w: right - left + 1, h: bottom - top + 1 }
}
const near = (a, b, by = 1.5) => assert.ok(Math.abs(a - b) <= by, `${a} is not about ${b}`)

test('reads vertAlign of a cell font; anything else is normal text', async () => {
  const fonts = ['<vertAlign val="superscript"/>', '<vertAlign val="subscript"/>', '<vertAlign val="baseline"/>', '<vertAlign val="constructor"/>', '<vertAlign/>', '']
  const main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const book = zip({
    '_rels/.rels': `<Relationships><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook ${main} xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships><Relationship Id="r1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="r2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml': `<styleSheet ${main}><fonts>${fonts.map(f => `<font>${f}<sz val="11"/><name val="Arial"/></font>`).join('')}</fonts><cellXfs>${fonts.map((_, i) => `<xf fontId="${i}"/>`).join('')}</cellXfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `<worksheet ${main}><sheetData><row>${fonts.map((_, i) => `<c s="${i}"><v>1</v></c>`).join('')}</row></sheetData></worksheet>`
  })
  const { cells } = await (await readWorkbook(book)).sheet(0)
  assert.deepEqual(cells.map(c => c.style.font.script), ['superscript', 'subscript', undefined, undefined, undefined, undefined])
  assert.ok(!('script' in cells[5].style.font))
})

test('superscript is smaller and raised, subscript smaller and lowered', () => {
  const normal = draw(), above = draw('superscript'), below = draw('subscript'), em = 20 * 96 / 72
  for (const { w, h } of [above, below]) { near(h, normal.h * 0.65); near(w, normal.w * 0.65, 2.5) }
  near(above.bottom, normal.bottom - 0.477 * em)
  near(below.bottom, normal.bottom + (0.14 - 0.05) * em) // its line needs 0.05 em more below
  assert.ok(above.top < normal.top)
})

test('rows without a stored height leave room for it', () => {
  const [normal, above, below] = [undefined, 'superscript', 'subscript'].map(s => draw(s, { size: 10, row: 5, auto: true }))
  assert.deepEqual([above.height - normal.height, below.height - normal.height], [2, 1])
  assert.ok(above.top > 0 && above.bottom < above.height - 1 && below.bottom < below.height - 1)
  const two = draw('superscript', { text: 'HHH\nHHH', size: 10, row: 5, auto: true, wrap: true })
  assert.equal(two.height - above.height, above.height - 3, 'every line') // 3 px of the image are its border
})

test('the width is that of the small letters', () => {
  const text = '1,234,567.00', width = s => draw(s, { text, type: 'n', size: 14, h: 'right' })
  assert.ok(width('superscript').h > 8 && width('superscript').w < 98, 'not ###')
  assert.ok(draw('subscript', { text: 'HHHH HHHH', size: 13, row: 5, auto: true, wrap: true }).height < draw(undefined, { text: 'HHHH HHHH', size: 13, row: 5, auto: true, wrap: true }).height)
})

test('underlines, alignment and turned text follow the letters', () => {
  const plain = draw('superscript'), lined = draw('superscript', { underline: true })
  assert.ok(lined.bottom > plain.bottom && lined.bottom < draw().bottom)
  for (const v of ['top', 'center', 'bottom']) assert.ok(draw('superscript', { v }).bottom < draw('subscript', { v }).bottom, v)
  const turned = draw('superscript', { rotation: 90 }), normal = draw(undefined, { rotation: 90 })
  near(turned.w, normal.w * 0.65); near(turned.h, normal.h * 0.65, 2.5)
})
