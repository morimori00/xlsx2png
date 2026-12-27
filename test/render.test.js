import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'

const line = (style, color = '#ff0000') => ({ style, color })
const cell = (r, c, text, { type = 's', value, fill = null, border = {}, align = {}, font = {} } = {}) => ({
  r, c, text, type, value,
  style: {
    font: { name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: '#000000', ...font }, fill,
    border: { left: null, right: null, top: null, bottom: null, ...border }, align: { h: 'general', v: 'bottom', wrap: false, indent: 0, ...align }
  }
})
const draw = (cells, { cols = [60, 60, 60], rows = [20, 20], scale = 1, auto = false, ...rest } = {}) => {
  const canvas = renderSheet({ cols, rows, autoRows: rows.map(() => auto), cells, merges: [], showGrid: false, defaultCol: 64, ...rest }, createCanvas, scale)
  const { data } = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height)
  const at = (x, y) => '#' + [...data.subarray((y * canvas.width + x) * 4, (y * canvas.width + x) * 4 + 3)].map(v => v.toString(16).padStart(2, '0')).join('')
  /** Leftmost and rightmost dark pixel in a horizontal band, or null. */
  const ink = (y0 = 0, y1 = canvas.height) => {
    let min = Infinity, max = -1
    for (let y = y0; y < y1; y++) for (let x = 0; x < canvas.width; x++) if (data[(y * canvas.width + x) * 4] < 128) { min = Math.min(min, x); max = Math.max(max, x) }
    return max < 0 ? null : [min, max]
  }
  return { canvas, at, ink }
}
const long = 'a long text that does not fit'

test('fill, gridlines and size', () => {
  const { canvas, at } = draw([cell(0, 1, '', { fill: '#00ff00' })], { showGrid: true })
  assert.deepEqual([canvas.width, canvas.height], [183, 43])
  assert.deepEqual([at(90, 10), at(61, 10), at(121, 10), at(1, 10), at(30, 21), at(30, 10)], ['#00ff00', '#00ff00', '#00ff00', '#d4d4d4', '#d4d4d4', '#ffffff'])
  assert.equal(draw([], { scale: 2 }).canvas.width, 366)
})

test('borders: thickness, double, and the heavier neighbour wins', () => {
  const { at } = draw([cell(0, 0, '', { border: { right: line('thin', '#0000ff'), bottom: line('double') } }), cell(0, 1, '', { border: { left: line('thick') } })])
  assert.deepEqual([60, 61, 62].map(x => at(x, 8)), ['#ff0000', '#ff0000', '#ff0000'])
  assert.deepEqual([20, 21, 22].map(y => at(30, y)), ['#ff0000', '#ffffff', '#ff0000'])
})

test('text overflows into empty cells, is clipped by filled ones, and adds columns at the edge', () => {
  assert.ok(draw([cell(0, 0, long)]).ink()[1] > 120)
  assert.ok(draw([cell(0, 0, long), cell(0, 1, ' ')]).ink()[1] <= 61)
  assert.ok(draw([cell(0, 0, long)], { blockers: [{ r: 0, c: 1 }] }).ink()[1] <= 61)
  assert.ok(draw([cell(0, 2, long, { align: { h: 'right' } })]).ink()[0] < 60)
  const edge = draw([cell(0, 0, long)], { cols: [60] }), whole = draw([cell(0, 0, long)], { cols: [600] })
  assert.deepEqual(edge.ink(), whole.ink())
  assert.equal((edge.canvas.width - 63) % 64, 0)
  assert.ok(draw([cell(0, 0, 'x'.repeat(32767))]).canvas.width <= 183 + 20 * 64)
})

test('general alignment', () => {
  assert.ok(draw([cell(0, 0, 'ab')]).ink()[1] < 30)
  assert.ok(draw([cell(0, 0, '12', { type: 'n' })]).ink()[0] > 30)
  const [a, b] = draw([cell(0, 0, 'TRUE', { type: 'b' })]).ink()
  assert.ok(Math.abs((a + b) / 2 - 31) < 2)
})

test('numbers: rounded when General, otherwise ###, never outside the cell', () => {
  const drawn = (c, w) => {
    const seen = [], make = (...a) => { const cv = createCanvas(...a), x = cv.getContext('2d'), f = x.fillText.bind(x); x.fillText = (t, ...r) => { seen.push(t); f(t, ...r) }; return cv }
    renderSheet({ cols: [w], rows: [20], autoRows: [false], cells: [c], merges: [], showGrid: false }, make, 1)
    return seen[0]
  }
  assert.match(drawn(cell(0, 0, '0.333333333', { type: 'n', value: 1 / 3 }), 50), /^0\.33+$/)
  assert.match(drawn(cell(0, 0, '123,456,789', { type: 'n' }), 40), /^#+$/)
  assert.match(drawn(cell(0, 0, '12345678901', { type: 'n', value: 12345678901 }), 60), /^1(\.\d+)?E\+10$/)
  assert.ok(draw([cell(0, 0, '123,456,789', { type: 'n' })]).ink()[1] <= 61)
})

test('wrapping grows automatic rows only, and breaks CJK, words and long units', () => {
  const wrapped = t => cell(0, 0, t, { align: { wrap: true } })
  assert.equal(draw([wrapped(long)]).canvas.height, 43)
  for (const t of [long, '折り返しの長い文章です。', 'x'.repeat(40), 'a\nb\nc']) {
    const { canvas, ink } = draw([wrapped(t)], { auto: true })
    assert.ok(canvas.height >= 19 * 3 + 20 + 3, t)
    assert.ok(ink()[1] <= 61, t)
  }
})

test('merges are one box; hidden rows and columns take no space', () => {
  const red = { left: line('thin'), right: line('thin'), top: line('thin'), bottom: line('thin') }
  const { at } = draw([cell(0, 0, '', { fill: '#00ff00', border: red }), cell(0, 1, 'hidden', { border: red }), cell(1, 1, '', { border: red })], { merges: [{ r: 0, c: 0, r2: 1, c2: 1 }], showGrid: true })
  assert.deepEqual([at(61, 10), at(30, 21), at(100, 30), at(121, 10), at(1, 10)], ['#00ff00', '#00ff00', '#00ff00', '#ff0000', '#ff0000'])
  const hidden = draw([cell(0, 0, 'x'), cell(1, 1, 'y')], { cols: [0, 60], rows: [0, 20], auto: true })
  assert.deepEqual([hidden.canvas.width, hidden.canvas.height], [63, 23])
})

test('oversized images fail before anything is allocated', () => {
  assert.throws(() => draw([], { rows: Array(1048576).fill(20) }), /smaller scale/)
  assert.throws(() => draw([], { scale: 100 }), /18300x4300px/)
})

test('shapes are drawn over cells, with wrapped text and an arrowhead at the end', () => {
  const shape = { kind: 'rect', from: { c: 0, dx: 10, r: 0, dy: 10 }, to: { c: 2, dx: 0, r: 4, dy: 0 }, rotation: 0, radius: 0, fill: '#00ff00', line: '#ff0000', lineWidth: 2, text: [], valign: 'top', wrap: true, clip: true, inset: [5, 5, 5, 5] }
  const font = { name: 'Arial', size: 11, bold: false, italic: false, color: '#000000' }
  const shot = s => draw([cell(0, 0, '', { fill: '#0000ff' })], { rows: [20, 20, 20, 20], shapes: [{ ...shape, ...s }] })
  const { at } = shot({})
  assert.deepEqual([at(5, 5), at(11, 40), at(60, 40), at(130, 40)], ['#0000ff', '#ff0000', '#00ff00', '#ffffff'])
  const [min, max] = shot({ fill: '#ffffff', text: [{ align: 'left', runs: [{ text: long, font }] }] }).ink(25)
  assert.ok(min >= 0 && max <= 121)
  const arrow = shot({ kind: 'line', flipH: true, tail: true, from: { c: 0, dx: 10, r: 2, dy: 0 }, to: { c: 2, dx: 0, r: 2, dy: 0 } })
  assert.deepEqual([arrow.at(17, 43), arrow.at(115, 43), arrow.at(60, 41)], ['#ff0000', '#ffffff', '#ff0000'])
})

test('pictures are cropped and flipped', () => {
  const image = createCanvas(400, 10), x = image.getContext('2d')
  for (const [i, c] of ['#ff0000', '#00ff00', '#0000ff', '#ffffff'].entries()) { x.fillStyle = c; x.fillRect(i * 100, 0, 100, 10) }
  const s = { kind: 'rect', image, crop: [0.25, 0, 0.25, 0], flipH: true, from: { c: 0, dx: 0, r: 0, dy: 0 }, to: { c: 2, dx: 0, r: 2, dy: 0 }, rotation: 0, radius: 0, fill: null, line: null, lineWidth: 1, text: [] }
  const { at } = draw([], { shapes: [s] })
  assert.deepEqual([at(5, 20), at(116, 20), at(130, 20)], ['#0000ff', '#00ff00', '#ffffff'])
})
