import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas, loadImage } from '@napi-rs/canvas'
import { sheetToBase64, sheetToPng } from '../src/index.js'
import { columnName, headingSize } from '../src/headings.js'
import { renderSheet } from '../src/render.js'

const file = await readFile(new URL('fixture.xlsx', import.meta.url))
const W = 26, H = 20, BACK = '#e6e6e6', LINE = '#b4b4b4' // room for the headings in Calibri 11
const font = { name: 'Calibri', size: 11, bold: false, italic: false, underline: false, strike: false, color: '#000000' }
const cell = (r, c, text, { fill = null, border = {} } = {}) => ({
  r, c, text, type: 's', style: { font, fill, border: { left: null, right: null, top: null, bottom: null, ...border }, align: { h: 'general', v: 'bottom', wrap: false, indent: 0 } }
})
const draw = (headings, { cols = [60, 80, 100], rows = [20, 20, 30], cells = [], ...rest } = {}) => {
  const canvas = renderSheet({ cols, rows, autoRows: rows.map(() => false), cells, merges: [], showGrid: true, defaultCol: 64, ...rest }, createCanvas, 1, headings), { width, height } = canvas
  const { data } = canvas.getContext('2d').getImageData(0, 0, width, height)
  const at = (x, y) => '#' + [...data.subarray((y * width + x) * 4, (y * width + x) * 4 + 3)].map(v => v.toString(16).padStart(2, '0')).join('')
  /** Whether there is text in a part of the headings. */
  const ink = (x, y, w, h) => { for (let j = y; j < y + h; j++) for (let i = x; i < x + w; i++) if (data[(j * width + i) * 4] < 120) return true; return false }
  /** The pixels of a part, as one string. */
  const part = (x, y, w, h) => Array.from({ length: h }, (_, j) => Buffer.from(data.subarray(((y + j) * width + x) * 4, ((y + j) * width + x + w) * 4)).toString('hex')).join()
  return { width, height, at, ink, part }
}

test('names of columns', () => {
  assert.deepEqual([0, 25, 26, 51, 52, 701, 702, 16383].map(columnName), ['A', 'Z', 'AA', 'AZ', 'BA', 'ZZ', 'AAA', 'XFD'])
})

test('room for the headings: three digits at least, more for long sheets and larger fonts', () => {
  assert.deepEqual([1, 999, 1000, 10000].map(n => headingSize(font, n)), [[26, 20], [26, 20], [33, 20], [40, 20]])
  const [width, height] = headingSize({ name: 'Calibri', size: 22 }, 1)
  assert.ok(width > 40 && height > 35)
})

test('the option adds the headings, and is off by default', async () => {
  const size = async options => { const { width, height } = await loadImage(Buffer.from(await sheetToPng(file, { sheet: 1, scale: 1, ...options }))); return [width, height] }
  const [plain, off, on] = [await size(), await size({ headings: false }), await size({ headings: true })]
  assert.deepEqual(off, plain)
  assert.ok(on[0] > plain[0] && on[1] > plain[1])
  const options = { sheet: 1, scale: 1, headings: true }
  assert.equal(await sheetToBase64(file, options), Buffer.from(await sheetToPng(file, options)).toString('base64'))
})

test('letters above, numbers at the left, and the cells as without headings', () => {
  const cells = [cell(0, 0, 'Text'), cell(1, 1, 'More', { fill: '#ffff00' }), cell(2, 2, '', { fill: { pattern: 'darkUp', fg: '#ff0000', bg: '#ffffff' } })]
  const plain = draw(false, { cells }), { width, height, at, ink, part } = draw(true, { cells })
  assert.deepEqual([width, height], [plain.width + W, plain.height + H])
  for (const [x, w] of [[0, 60], [60, 80], [140, 100]]) { assert.ok(ink(W + 2 + x, 1, w - 2, H - 1)); assert.equal(at(W + 1 + x + w, 5), LINE); assert.equal(at(W + 3 + x, 3), BACK) }
  for (const [y, h] of [[0, 20], [20, 20], [40, 30]]) { assert.ok(ink(0, H + 2 + y, W, h - 2)); assert.equal(at(5, H + 1 + y + h), LINE) }
  assert.deepEqual([at(W + 1, H + 30), at(W + 30, H + 1)], [LINE, LINE])
  assert.equal(part(W + 2, H + 2, 241, 71), plain.part(2, 2, 241, 71))
})

test('hidden rows and columns have no heading, and the others keep theirs', () => {
  const all = draw(true, { cols: [60, 60, 60], rows: [20, 20, 20] }), some = draw(true, { cols: [60, 0, 60], rows: [20, 0, 20] })
  assert.deepEqual([some.width, some.height], [all.width - 60, all.height - 20])
  assert.equal(some.part(W + 62, 0, 59, H), all.part(W + 122, 0, 59, H)) // C
  assert.equal(some.part(0, H + 22, W, 19), all.part(0, H + 42, W, 19)) // 3
})

test('a right-to-left sheet has its numbers at the right and A next to them', () => {
  const ltr = draw(true, { cols: [60, 60, 60] }), rtl = draw(true, { cols: [60, 60, 60], rtl: true })
  assert.equal(rtl.width, ltr.width)
  assert.equal(rtl.part(122, 0, 59, H), ltr.part(W + 2, 0, 59, H)) // A
  assert.equal(rtl.part(2, 0, 59, H), ltr.part(W + 122, 0, 59, H)) // C
  assert.ok(rtl.ink(183, H + 2, W - 1, 18))
  assert.deepEqual([rtl.at(1, 5), rtl.at(181, H + 30), rtl.at(185, H + 5)], [LINE, LINE, BACK])
})

test('borders of the first cells are drawn, but shapes do not cover the headings', () => {
  const red = { style: 'thin', color: '#ff0000' }, { at } = draw(true, { cells: [cell(0, 0, '', { border: { left: red, top: red } })] })
  assert.deepEqual([at(W + 1, H + 10), at(W + 30, H + 1)], ['#ff0000', '#ff0000'])
  const shape = { kind: 'rect', fill: '#0000ff', from: { r: 0, c: 0, dx: 0, dy: 0 }, shift: [-15, -15], size: [60, 50], text: [], paragraphs: [] }
  const blank = draw(true), over = draw(true, { shapes: [shape] })
  assert.equal(over.at(W + 20, H + 20), '#0000ff')
  assert.equal(over.part(0, 0, over.width, H), blank.part(0, 0, over.width, H))
  assert.equal(over.part(0, 0, W, over.height), blank.part(0, 0, W, over.height))
})

test('the headings count for the limit of the canvas', () => {
  const sheet = { cols: [16384 - 3], rows: [20], defaultCol: undefined }
  assert.equal(draw(false, sheet).width, 16384)
  assert.throws(() => draw(true, sheet), /smaller scale/)
  const long = draw(true, { cols: [64], rows: [20], cells: [cell(0, 0, 'x'.repeat(5000))], defaultCol: 1000 })
  assert.ok(long.width <= 16384)
})
