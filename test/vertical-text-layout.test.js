import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { sheetToPng } from '../src/index.js'
import { renderSheet } from '../src/render.js'
import { layoutStacked } from '../src/stacked.js'

const styleOf = align => ({
  font: { name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: '#000000' }, fill: null,
  border: { left: null, right: null, top: null, bottom: null }, align: { h: 'general', v: 'top', wrap: false, indent: 0, rotation: 255, ...align }
})
/** Draws one cell and returns the size of the image and the box around its ink. */
const draw = (text, align, { cols = [100], rows = [100], auto = false } = {}) => {
  const cells = [{ r: 0, c: 0, type: 's', text, style: styleOf(align) }]
  const canvas = renderSheet({ cols, rows, autoRows: rows.map(() => auto), cells, merges: [], showGrid: false, defaultCol: 64 }, createCanvas, 1)
  const { width, height } = canvas, { data } = canvas.getContext('2d').getImageData(0, 0, width, height)
  let left = width, top = height, right = -1, bottom = -1
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      if (data[(y * width + x) * 4] > 128) continue
      left = Math.min(left, x); right = Math.max(right, x); top = Math.min(top, y); bottom = Math.max(bottom, y)
    }
  }
  return { height, left, top, right, bottom, w: right - left + 1, h: bottom - top + 1 }
}
const LINE = 19 // px per letter and per column for Arial 11
const columns = (text, h, align = { wrap: true }, w = 200) => layoutStacked(createCanvas(1, 1).getContext('2d'), { type: 's', text, x: 0, y: 0, w, h, style: styleOf(align) }, 'center').columns.map(c => c.join(''))

test('wrapped stacked text breaks into columns at line breaks, words and the height of the cell', () => {
  assert.deepEqual(columns('HHHH\nHH', 100), ['HHHH', 'HH'])
  assert.deepEqual(columns('H\n\nH', 100), ['H', '', 'H'])
  assert.deepEqual(columns('North sales', 6 * LINE), ['North', 'sales'])
  assert.deepEqual(columns('HHHHHHHH', 3 * LINE), ['HHH', 'HHH', 'HH'])
  assert.deepEqual(columns('春夏秋冬、東', 4 * LINE), ['春夏秋', '冬、東'], 'a comma does not start a column')
  assert.deepEqual(columns('e\u0301e\u0301e\u0301', 2 * LINE), ['e\u0301e\u0301', 'e\u0301'], 'marks stay with their letter')
  assert.deepEqual(columns('HH\nHH', 100, {}), ['HH HH'], 'one column without wrapping, with a gap')
})

test('columns follow each other from right to left, around the middle of the cell', () => {
  const { left, right, h } = draw('H\n.', { wrap: true }), one = draw('H', {})
  assert.ok(right > 50 && left < 50 && right - left > LINE - 5)
  assert.equal(h, one.h, 'side by side')
  // The H is the first column: at the right, where it reaches higher than the dot.
  assert.ok(draw('H\n ', { wrap: true }).left > 50)
  assert.ok(draw('H\nH', { wrap: true, h: 'left' }).left < 10)
  assert.ok(draw('H\nH', { wrap: true, h: 'right' }).right > 90)
})

test('the first column stays visible when the cell is too narrow', () => {
  for (const h of ['general', 'left', 'right']) assert.ok(draw('H\n\n\n\n\n\n\n\n', { wrap: true, h }, { cols: [40] }).right > 20, h)
})

test('each column has its own vertical alignment', () => {
  const at = v => draw('HHH\n.', { wrap: true, v })
  assert.ok(at('top').top < 10 && at('bottom').bottom > 90)
  const short = v => draw(' \nH', { wrap: true, v }).top
  assert.ok(short('top') < short('center') && short('center') < short('bottom'))
})

/** How one character is drawn, whatever fonts there are: its angle, and how far it is moved from a plain one. */
const placed = letter => {
  const calls = []
  const recording = (w, h) => {
    const canvas = createCanvas(w, h), ctx = canvas.getContext('2d'), fillText = ctx.fillText
    ctx.fillText = function (text, x, y) { calls.push({ m: this.getTransform(), x, y }); return fillText.call(this, text, x, y) }
    return canvas
  }
  const cells = [{ r: 0, c: 0, type: 's', text: letter + '\u6771', style: styleOf({}) }] // the same place, then a plain character one line below
  renderSheet({ cols: [100], rows: [100], autoRows: [false], cells, merges: [], showGrid: false, defaultCol: 64 }, recording, 1)
  const [one, plain] = calls
  return { angle: Math.round(Math.atan2(one.m.b, one.m.a) * 180 / Math.PI), right: one.x - plain.x, up: plain.y - one.y - LINE }
}

// As seen in Excel for Mac 16.94.
test('the long vowel mark, dashes, brackets and arrows are turned, hyphens and most half-width characters are not', () => {
  for (const c of 'ー‐―…～＝（）「」【】［］()[]{}→←↑↓') assert.equal(placed(c).angle, 90, c)
  for (const c of '-－=~—–：；＜＞あア漢A') assert.deepEqual(placed(c), { angle: 0, right: 0, up: 0 }, c)
})

test('a turned character stays in the middle of its place', () => {
  const box = draw('ー', {}), plain = draw('東', {})
  assert.ok(Math.abs(box.left + box.right - plain.left - plain.right) <= 4 && box.top >= 0 && box.bottom < 2 * LINE)
})

test('commas and full stops move to the upper right, small kana a little', () => {
  const near = (a, b) => Math.abs(a - b) < 0.01, size = 11 * 96 / 72
  for (const [text, em] of [['、。，．', 0.65], ['ぁっょァッョヶ', 0.1]]) {
    for (const c of text) { const { angle, right, up } = placed(c); assert.ok(angle === 0 && near(right, em * size) && near(up, em * size), c) }
  }
})

test('the indent of vertical text moves it away from the top or bottom', () => {
  const by = (align, side) => draw('HH', { ...align, indent: 2 })[side] - draw('HH', align)[side]
  assert.deepEqual([by({ v: 'top' }, 'top'), by({ v: 'bottom' }, 'bottom'), by({ v: 'center' }, 'top'), by({ v: 'top', h: 'left' }, 'left')], [18, -18, 0, 0])
  // Text on its side moves away from the left or right side instead.
  for (const v of ['top', 'center', 'bottom']) {
    assert.deepEqual([[90, 'general'], [180, 'general'], [90, 'left'], [180, 'right'], [90, 'center']].map(([rotation, h]) => by({ rotation, h, v }, 'left')), [-18, 18, 18, -18, 0], v)
    assert.equal(by({ rotation: 90, v }, 'top'), 0)
  }
  assert.deepEqual(columns('HHHHH', 5 * LINE, { wrap: true, indent: 2 }), ['HHHH', 'H'])
})

test('rows without a stored height fit the longest column and the indent', () => {
  const height = (text, align) => draw(text, { wrap: true, ...align }, { rows: [20], auto: true }).height - 3
  assert.equal(height('HHHHH\nHH'), 5 * LINE)
  assert.equal(height('HHHHH\nHH', { indent: 1 }), 5 * LINE + 9)
  assert.equal(height('HHHHH\nHH', { wrap: false }), 8 * LINE)
  assert.equal(height('HHHHH', { rotation: 90, indent: 2 }) - height('HHHHH', { rotation: 90 }), 0)
})

test('long and broken text is drawn in reasonable time', () => {
  const start = performance.now()
  for (const text of ['H'.repeat(32767), '\n'.repeat(32767), ' '.repeat(32767), '東'.repeat(32767), 'e' + '\u0301'.repeat(32766)]) {
    for (const rows of [[20], [500]]) for (const indent of [0, 250, -3, 1e9]) draw(text, { wrap: true, indent }, { rows })
  }
  assert.ok(performance.now() - start < 10000)
  assert.equal(draw('H'.repeat(1e5), { wrap: true }, { rows: [20], auto: true }).height, 549)
})

test('numbers wrap too', () => {
  const { columns } = layoutStacked(createCanvas(1, 1).getContext('2d'), { type: 'n', text: '12345678', x: 0, y: 0, w: 200, h: 6 * LINE, style: styleOf({ wrap: true }) }, 'center')
  assert.deepEqual(columns.map(c => c.join('')), ['123456', '78'])
})

test('many tall cells with tiny letters are drawn in reasonable time', () => {
  const start = performance.now(), style = styleOf({ wrap: true }), cells = []
  for (let c = 0; c < 2000; c++) cells.push({ r: 0, c, type: 's', text: 'e\u0301'.repeat(16000), style: { ...style, font: { ...style.font, size: 1 } } })
  renderSheet({ cols: cells.map(() => 4), rows: [16000], autoRows: [false], cells, merges: [], showGrid: false, defaultCol: 64 }, createCanvas, 1)
  assert.ok(performance.now() - start < 20000)
})

test('draws the sample', async () => {
  const png = await sheetToPng(await readFile(new URL('samples/vertical-text-layout.xlsx', import.meta.url)))
  assert.ok(png.length > 10000)
})
