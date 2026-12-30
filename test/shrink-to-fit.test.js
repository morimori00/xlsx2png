import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'

const file = await readFile(new URL('samples/shrink-to-fit.xlsx', import.meta.url))
const LONG = 'HHHH HHHH HHHH HHHH'

/** Draws one cell of 60x40 px and returns the size of the image, the box around its ink and its pixels. */
const draw = (text, align, { type = 's', value, merges = [], cols = [60, 60] } = {}) => {
  const style = {
    font: { name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: '#000000' }, fill: null,
    border: { left: null, right: null, top: null, bottom: null }, align: { h: 'general', v: 'bottom', wrap: false, indent: 0, ...align }
  }
  const cells = [{ r: 0, c: 0, type, text, value, style }]
  const canvas = renderSheet({ cols, rows: [40], autoRows: [false], cells, merges, showGrid: false, defaultCol: 64 }, createCanvas, 1)
  const { width, height } = canvas, { data } = canvas.getContext('2d').getImageData(0, 0, width, height)
  let left = width, top = height, right = -1, bottom = -1
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      if (data[(y * width + x) * 4] > 200) continue
      left = Math.min(left, x); right = Math.max(right, x); top = Math.min(top, y); bottom = Math.max(bottom, y)
    }
  }
  return { width, left, right, h: bottom - top + 1, pixels: Buffer.from(data).toString('base64') }
}

test('reads shrinkToFit, but not together with wrapText', async () => {
  const { cells } = await (await readWorkbook(file)).sheet(0), at = (r, c) => cells.find(cell => cell.r === r && cell.c === c).style.align.shrink
  assert.deepEqual([at(1, 1), at(1, 2), at(12, 2)], [undefined, true, undefined])
})

test('a long text gets smaller and stays in its cell, at every alignment', () => {
  const normal = draw(LONG, {})
  assert.ok(normal.right > 62, 'overflows without shrinking')
  for (const h of ['general', 'left', 'center', 'right']) {
    const { left, right, h: height } = draw(LONG, { h, shrink: true })
    assert.ok(left >= 3 && left <= 7 && right >= 54 && right <= 59, `${h}: ${left}-${right}`)
    assert.ok(height < normal.h, `${h}: ${height}`)
  }
  assert.ok(draw(LONG, { h: 'left', indent: 2, shrink: true }).left >= 21, 'indent')
})

test('a text that fits keeps its size', () => {
  assert.equal(draw('HHH', { shrink: true }).pixels, draw('HHH', {}).pixels)
})

test('merged cells use the width of the merge', () => {
  const { right, h } = draw(LONG, { shrink: true }, { merges: [{ r: 0, c: 0, r2: 0, c2: 1 }] })
  assert.ok(right > 100 && right <= 119, `${right}`)
  assert.ok(h > draw(LONG, { shrink: true }).h)
})

test('formatted numbers shrink instead of becoming ###', () => {
  const options = { type: 'n' }, hashes = draw('1,234,567,890.00', {}, options), small = draw('1,234,567,890.00', { shrink: true }, options)
  assert.ok(small.h < hashes.h && small.left >= 3 && small.right <= 59)
})

test('General numbers are still rounded to the column', () => {
  const options = { type: 'n', value: 1234.56789012 }
  assert.equal(draw('1234.56789012', { shrink: true }, options).pixels, draw('1234.56789012', {}, options).pixels)
})

test('no columns are added, however long the text', () => {
  assert.equal(draw(LONG, { shrink: true }, { cols: [60] }).width, 63)
  assert.equal(draw('H'.repeat(32767), { shrink: true }, { cols: [60] }).width, 63)
})
