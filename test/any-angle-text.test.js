import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { angleOf } from '../src/angle.js'
import { renderSheet } from '../src/render.js'
import { sheetToPng } from '../src/index.js'
import { zip } from './zip.js'

const line = style => ({ style, color: '#ff0000' })
const cell = (c, text, align = {}, { type = 's', fill = null, border = {}, r = 0 } = {}) => ({
  r, c, type, text, style: {
    font: { name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: '#000000' }, fill,
    border: { left: null, right: null, top: null, bottom: null, ...border }, align: { h: 'general', v: 'bottom', wrap: false, indent: 0, ...align }
  }
})
/** Draws cells and returns the size of the image, the box around the black text, and the colour of a pixel of the sheet. */
const draw = (cells, { cols = [60, 100, 60], rows = [80], auto = false, ...rest } = {}) => {
  const canvas = renderSheet({ cols, rows, autoRows: rows.map(() => auto), cells, merges: [], showGrid: false, defaultCol: 64, ...rest }, createCanvas, 1)
  const { width, height } = canvas, { data } = canvas.getContext('2d').getImageData(0, 0, width, height)
  const at = (x, y) => '#' + [0, 1, 2].map(i => data[((y + 1) * width + x + 1) * 4 + i].toString(16).padStart(2, '0')).join('')
  let left = width, top = height, right = -1, bottom = -1
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const i = (y * width + x) * 4
      if (data[i] > 128 || data[i + 1] > 128 || data[i + 2] > 128) continue
      left = Math.min(left, x - 1); right = Math.max(right, x - 1); top = Math.min(top, y - 1); bottom = Math.max(bottom, y - 1)
    }
  }
  return { width, height, at, left, top, right, bottom, x: (left + right) / 2, y: (top + bottom) / 2, w: right - left + 1, h: bottom - top + 1 }
}
const box = { left: line('thin'), right: line('thin'), top: line('thin'), bottom: line('thin') }

test('textRotation: up to 90 rises, above it falls; the rest is not at an angle', () => {
  const degrees = rotation => Math.round(angleOf({ h: 'general', rotation }) * 180 / Math.PI)
  assert.deepEqual([1, 45, 89, 91, 135, 179].map(degrees), [1, 45, 89, -1, -45, -89])
  for (const bad of [undefined, 0, 90, 180, 255, 181, -45, 0.001, 89.99, 1e9, NaN, Infinity]) assert.equal(degrees(bad), 0)
})

test('text rises or falls at its angle', () => {
  const steep = draw([cell(1, 'HHHHHH', { rotation: 60 })]), flat = draw([cell(1, 'HHHHHH', { rotation: 30 })])
  assert.ok(steep.h > steep.w && flat.w > flat.h)
  // The dots lie on the base line, which starts at the left end when it rises and at the upper end when it falls.
  const { at, left, right, top, bottom } = draw([cell(1, '.HHHHH', { rotation: 45 })])
  const dark = (x0, y0) => { let n = 0; for (let x = x0; x < x0 + 8; x++) for (let y = y0; y < y0 + 8; y++) n += at(x, y) < '#808080'; return n }
  assert.ok(dark(right - 7, top) > 0 && dark(right - 7, bottom - 7) === 0 && dark(left, top) === 0)
  const down = draw([cell(1, 'HHHHHH', { rotation: 135 })])
  assert.ok(Math.abs(down.w - down.h) < 3)
})

test('alignment of a cell without borders', () => {
  const at = (h, rotation, type) => draw([cell(1, 'HHH', { h, rotation }, { type })])
  for (const rotation of [45, 135]) {
    const [l, c, r] = ['left', 'center', 'right'].map(h => at(h, rotation))
    assert.ok(l.left >= 60 && l.left < 72 && Math.abs(c.x - 110) < 4 && r.right <= 160 && r.right > 150, `${rotation}: ${l.left} ${c.x} ${r.right}`)
    assert.equal(at('general', rotation, 'n').x, at('general', rotation).x)
    assert.equal(at('centerContinuous', rotation).x, c.x)
    assert.equal(at('general', rotation, 'b').x, c.x)
  }
  assert.equal(at('general', 45).x, at('left', 45).x)
  assert.equal(at('general', 135).x, at('right', 135).x)
  const [t, m, b] = ['top', 'center', 'bottom'].map(v => draw([cell(1, 'HHH', { v, rotation: 45 })]))
  assert.ok(t.top < 10 && Math.abs(m.y - 40) < 4 && b.bottom > 70 && b.bottom < 80)
  assert.ok(draw([cell(1, 'H', { h: 'left', indent: 2, rotation: 45 })]).left > at('left', 45).left + 15)
})

test('a border of a neighbour counts for the place of the text', () => {
  const at = border => draw([cell(1, 'HH', { h: 'left', v: 'top', rotation: 45 }), cell(2, '', {}, { border })], { cols: [60, 100, 160] }).left
  assert.ok(at({ left: line('thin') }) > at({ right: line('thin') }) + 50)
})

test('text at an angle shrinks to its row, and keeps its fonts', () => {
  const at = more => draw([{ ...cell(1, 'H'.repeat(12), { rotation: 45, shrink: true }), ...more }], { cols: [60, 100, 100] })
  assert.ok(at().top > 0 && at().h < 80 && at().h > 50, `${at().top} ${at().h}`)
  const font = { ...cell(0, '').style.font, color: '#ff0000' }, runs = [{ text: 'H'.repeat(6), font }, { text: 'H'.repeat(6), font: null }], { left, top, right, bottom } = at({ runs })
  assert.ok(Math.abs(right - at().right) < 3 && Math.abs(top - at().top) < 3 && left > at().left + 15 && bottom < at().bottom - 15, `the lower half is red: ${JSON.stringify([at(), { left, top, right, bottom }])}`)
})

test('text crosses its neighbours, but not its row', () => {
  const { left, right, bottom, top } = draw([cell(0, 'H'.repeat(20), { rotation: 30 }, { r: 1 }), cell(1, ' ', {}, { r: 1 })], { rows: [30, 40, 30], cols: [40, 60, 60, 60, 60] })
  assert.ok(right > 60 && left < 20)
  assert.ok(top >= 29 && bottom <= 71, `${top} ${bottom}`)
  assert.equal(draw([cell(0, 'H'.repeat(20), { rotation: 30 })], { rows: [80], cols: [40] }).width > 43, true, 'columns are added for it')
  assert.ok(draw([cell(0, 'H'.repeat(32767), { rotation: 1 })], { cols: [60] }).width <= 63 + 20 * 64)
})

test('lines of wrapped text start next to each other', () => {
  const one = draw([cell(1, 'HHHH', { rotation: 45 })]), two = draw([cell(1, 'HHHH\nHHHH', { rotation: 45, wrap: true })])
  assert.ok(Math.abs(two.bottom - one.bottom) < 2 && Math.abs(two.h - one.h) < 2, 'both reach down to the edge of the row')
  assert.ok(two.w - one.w > 20 && two.w - one.w < 32)
  const long = draw([cell(1, 'HHHH HHHH HHHH', { rotation: 60, wrap: true, h: 'left' })])
  assert.ok(long.h < 80 && long.w > 60)
})

test('rows without a stored height grow, up to the limit of Excel', () => {
  const height = (text, rotation, rest) => draw([cell(1, text, { rotation, ...rest })], { rows: [20], auto: true }).height - 3
  assert.ok(height('HHHHHH', 60) > height('HHHHHH', 30) && height('HHHHHH', 30) > 30)
  assert.equal(height('HHHHHH', 45), height('HHHHHH', 135))
  assert.equal(height('HHHHHH\nHHHHHH', 45, { wrap: true }), height('HHHHHH', 45))
  assert.equal(height('H'.repeat(1e4), 45), 546)
  const { top, bottom } = draw([cell(1, 'HHHHHH', { rotation: 45 })], { rows: [20], auto: true })
  assert.ok(top > 0 && bottom < height('HHHHHH', 45), 'and show it all')
})

test('the sides of a cell with a border lean with the text, its lower edge stays', () => {
  for (const [rotation, by] of [[45, 1], [135, -1]]) {
    const { at } = draw([cell(1, '', { rotation }, { border: box, fill: '#00ff00' })], { cols: [90, 60, 90] }), x = 90
    assert.equal(at(x + 30, 80), '#ff0000', 'lower border')
    assert.equal(at(x + 30 + 80 * by, 0), '#ff0000', 'upper border, moved by the height of the row')
    assert.equal(at(x + 30 + 40 * by, 40), '#00ff00', 'fill in the middle')
    assert.equal(at(x + 30 - 40 * by, 40), '#ffffff')
    for (const side of [x, x + 60]) assert.ok([0, 1, -1].some(d => { const p = at(side + 40 * by + d, 40); return p > '#70' && p.slice(3, 5) < 'c0' }), 'side')
  }
})

test('without a border fill and cell stay upright', () => {
  const { at } = draw([cell(1, '', { rotation: 45 }, { fill: '#00ff00' })])
  assert.deepEqual([at(62, 2), at(158, 2), at(170, 2)], ['#00ff00', '#00ff00', '#ffffff'])
})

test('text follows the leaning sides', () => {
  const at = h => draw([cell(1, 'HH', { h, v: 'center', rotation: 45 }, { border: box })], { cols: [60, 100, 100] })
  assert.ok(Math.abs(at('center').x - (110 + 40)) < 4)
  assert.ok(at('left').x < at('center').x - 20 && at('right').x > at('center').x + 20)
})

test('a border at the bottom only moves the text, not the sides', () => {
  const at = border => draw([cell(1, 'H', { rotation: 45 }, { fill: '#00ff00', border })]), { at: pixel, left } = at({ bottom: line('thin') })
  assert.deepEqual([pixel(62, 2), pixel(170, 2)], ['#00ff00', '#ffffff'])
  assert.ok(left > at({}).left + 5)
})

test('the fill of a neighbour ends at the leaning side', () => {
  const next = (c, fill) => cell(c, '', {}, { fill }), tilt = cell(1, '', { rotation: 45 }, { border: { top: line('thin') }, fill: '#00ff00' })
  const { at } = draw([next(0, '#0000ff'), tilt, next(2, '#ffff00')], { cols: [60, 60, 120], rows: [60] })
  assert.deepEqual([at(80, 10), at(140, 10), at(200, 10), at(125, 58)], ['#0000ff', '#00ff00', '#ffff00', '#ffff00'])
})

test('a merge does not lean', () => {
  const cells = [cell(0, 'H', { rotation: 45, h: 'center', v: 'center' }, { border: box, fill: '#00ff00' }), cell(1, '', { rotation: 45 }, { border: box }), cell(0, '', { rotation: 45 }, { border: box, r: 1 }), cell(1, '', { rotation: 45 }, { border: box, r: 1 })]
  const { at } = draw(cells, { cols: [40, 40, 200], rows: [30, 30], merges: [{ r: 0, c: 0, r2: 1, c2: 1 }] })
  assert.deepEqual([at(5, 5), at(70, 5), at(120, 5), at(40, 60)], ['#00ff00', '#00ff00', '#ffffff', '#ff0000'])
})

test('gridlines do not cross a leaning cell', () => {
  const { at } = draw([cell(1, '', { rotation: 45 }, { border: { left: line('thin'), right: line('thin') } })], { cols: [60, 60, 120], rows: [40], showGrid: true })
  assert.deepEqual([at(60, 20), at(120, 20), at(240, 20)], ['#ffffff', '#ffffff', '#d4d4d4'])
})

test('bad values in a file do not stop it', async () => {
  const book = rotation => zip({
    'xl/workbook.xml': '<workbook><sheets><sheet name="A" r:id="rId1"/></sheets></workbook>',
    '_rels/.rels': '<Relationships><Relationship Id="a" Type="x/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="x/styles" Target="styles.xml"/></Relationships>',
    'xl/styles.xml': `<styleSheet><fonts><font><sz val="11"/><name val="Arial"/></font></fonts><fills><fill/></fills><borders><border><left style="thin"/><top style="odd"/></border></borders><cellXfs><xf fontId="0" fillId="0" borderId="0"><alignment textRotation="${rotation}" wrapText="1" vertical="odd" indent="1e9"/></xf></cellXfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1"><c r="A1" t="str" s="0"><v>some text</v></c></row></sheetData></worksheet>'
  })
  for (const rotation of ['1', '45', '91', '179', '45.5', '-45', '1e300', 'x', '']) assert.ok((await sheetToPng(book(rotation), { scale: 1 })).length > 100, rotation)
})

test('the sample book', async () => {
  const png = await sheetToPng(await readFile(new URL('samples/any-angle-text.xlsx', import.meta.url)), { scale: 1 })
  assert.ok(png.length > 1000)
})
