import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'

const file = await readFile(new URL('samples/diagonal-borders.xlsx', import.meta.url))
const sheet = await (await readWorkbook(file)).sheet(0)
const border = (r, c) => sheet.cells.find(cell => cell.r === r && cell.c === c)?.style.border
const line = (style, color = '#ff0000') => ({ style, color })

const draw = (border, { merges = [], scale = 1 } = {}) => {
  const style = {
    font: { name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: '#000000' }, fill: null,
    border: { left: null, right: null, top: null, bottom: null, ...border }, align: { h: 'general', v: 'bottom', wrap: false, indent: 0 }
  }
  const cells = [{ r: 0, c: 0, type: 's', text: '', style }]
  const canvas = renderSheet({ cols: [40, 40], rows: [40, 40], autoRows: [false, false], cells, merges, showGrid: false, defaultCol: 64 }, createCanvas, scale)
  const { data, width, height } = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height)
  /** Is the pixel at least half covered by the red line? */
  const red = (x, y) => data[(y * width + x) * 4 + 1] < 128
  let count = 0
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) if (red(x, y)) count++
  return { red, count }
}

test('reads the diagonals that are switched on, also in empty cells', () => {
  assert.deepEqual(border(1, 1).down, { style: 'thin', color: '#000000' })
  assert.equal(border(1, 1).up, undefined)
  assert.deepEqual(border(1, 2).up, { style: 'thin', color: '#000000' })
  assert.equal(border(1, 2).down, undefined)
  assert.ok(border(1, 3).up && border(1, 3).down)
})

test('a table style keeps the diagonals of its cells', () => {
  assert.ok(border(10, 2).up)
  assert.ok(border(10, 2).bottom, 'line of the table style')
})

test('down starts at the top left corner, up at the bottom left one', () => {
  const down = draw({ down: line('thin') }), up = draw({ up: line('thin') }), both = draw({ up: line('thin'), down: line('thin') })
  assert.deepEqual([[6, 6], [31, 31], [6, 36], [31, 11]].map(p => down.red(...p)), [true, true, false, false])
  assert.deepEqual([[6, 6], [31, 31], [6, 36], [31, 11]].map(p => up.red(...p)), [false, false, true, true])
  assert.ok([[6, 6], [31, 31], [6, 36], [31, 11]].every(p => both.red(...p)))
  assert.ok(!down.red(43, 43), 'stays in its cell')
})

test('line styles', () => {
  const count = style => draw({ down: line(style) }).count
  assert.ok(count('medium') > count('thin') && count('thick') > count('medium'))
  assert.ok(count('dashed') < count('thin'))
  const double = draw({ down: line('double') }, { scale: 4 })
  assert.deepEqual([[86, 86], [89, 83], [83, 89]].map(p => double.red(...p)), [false, true, true])
})

test('a merge has one line from corner to corner', () => {
  const { red } = draw({ down: line('thin') }, { merges: [{ r: 0, c: 0, r2: 0, c2: 1 }] })
  assert.ok(red(41, 21) && red(61, 31))
  assert.ok(!red(21, 21))
})
