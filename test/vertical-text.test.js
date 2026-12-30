import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'

const file = await readFile(new URL('samples/vertical-text.xlsx', import.meta.url))

/** Draws one cell and returns the size of the image and the box around its ink. */
const draw = (text, align, { cols = [60, 60], rows = [100], auto = false } = {}) => {
  const style = {
    font: { name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: '#000000' }, fill: null,
    border: { left: null, right: null, top: null, bottom: null }, align: { h: 'general', v: 'bottom', wrap: false, indent: 0, rotation: 0, ...align }
  }
  const cells = [{ r: 0, c: 0, type: 's', text, style }]
  const canvas = renderSheet({ cols, rows, autoRows: rows.map(() => auto), cells, merges: [], showGrid: false, defaultCol: 64 }, createCanvas, 1)
  const { width, height } = canvas, { data } = canvas.getContext('2d').getImageData(0, 0, width, height)
  let left = width, top = height, right = -1, bottom = -1
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      if (data[(y * width + x) * 4] > 128) continue
      left = Math.min(left, x); right = Math.max(right, x); top = Math.min(top, y); bottom = Math.max(bottom, y)
    }
  }
  return { width, height, left, top, right, bottom, w: right - left + 1, h: bottom - top + 1 }
}

test('reads textRotation', async () => {
  const { cells } = await (await readWorkbook(file)).sheet(0), at = (r, c) => cells.find(cell => cell.r === r && cell.c === c).style.align.rotation
  assert.deepEqual([at(0, 0), at(0, 1), at(0, 2), at(0, 3)], [255, 90, 180, undefined])
})

test('turned text is tall and narrow, and follows the alignment of the cell', () => {
  for (const rotation of [90, 180]) {
    const a = draw('HHHH', { rotation, h: 'left', v: 'top' }), b = draw('HHHH', { rotation, h: 'right', v: 'bottom' })
    assert.ok(a.h > 2 * a.w, `${rotation}: ${a.w}x${a.h}`)
    assert.ok(a.right < 30 && a.top < 10, 'left, top')
    assert.ok(b.left > 30 && b.right <= 61 && b.bottom > 90, 'right, bottom')
  }
})

test('90 reads upwards, 180 downwards', () => {
  // The row of dots is short of the height of the H on one side only: the base line is at the right, or at the left.
  const at = { h: 'center', v: 'center' }, dots = rotation => { const a = draw('......', { rotation, ...at }), b = draw('HHHH', { rotation, ...at }); return (a.left + a.right - b.left - b.right) / 2 }
  assert.ok(dots(90) > 2, 'base line at the right')
  assert.ok(dots(180) < -2, 'base line at the left')
})

test('wrapped lines lie next to each other', () => {
  for (const rotation of [90, 180]) {
    const one = draw('HHHH', { rotation, h: 'center' }), two = draw('HHHH HHHH HHHH', { rotation, wrap: true, h: 'center' })
    assert.ok(two.w > 2 * one.w && two.h < 100)
  }
})

test('general alignment: up at the right, down at the left, stacked in the middle', () => {
  assert.ok(draw('HHH', { rotation: 90 }).left > 30)
  assert.ok(draw('HHH', { rotation: 180 }).right < 30)
  const { left, right } = draw('HHH', { rotation: 255 })
  assert.ok(Math.abs((left + right) / 2 - 31) < 3)
})

test('stacked text has one upright letter per line', () => {
  const one = draw('H', { rotation: 255 }), three = draw('HHH', { rotation: 255 })
  assert.equal(three.w, one.w)
  assert.ok(three.h > 3 * one.h)
})

test('rows without a stored height grow, up to the limit of Excel', () => {
  for (const rotation of [90, 180, 255]) {
    const { height, h } = draw('HHHHHHHH', { rotation }, { rows: [20], auto: true })
    assert.ok(height > 60 && h > 60, `${rotation}: ${height}`)
    assert.equal(draw('H'.repeat(1e5), { rotation }, { rows: [20], auto: true }).height, 549)
  }
})

test('text that is too long is cut at the cell and adds no columns', () => {
  for (const rotation of [90, 180, 255]) {
    const { width, height, right } = draw('H'.repeat(50), { rotation }, { cols: [60], rows: [50] })
    assert.deepEqual([width, height], [63, 53])
    assert.ok(right <= 61)
  }
})

test('other angles stay level', () => {
  assert.deepEqual(draw('HHHH', { rotation: 45 }), draw('HHHH', {}))
})
