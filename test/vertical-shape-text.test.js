import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { sheetToPng } from '../src/index.js'
import { drawShape, readDrawing, readTheme } from '../src/drawing.js'
import { readWorkbook } from '../src/xlsx.js'
import { parseXml } from '../src/xml.js'

const run = (text, size = 1000) => `<r><rPr sz="${size}"><solidFill><srgbClr val="000000"/></solidFill><latin typeface="Arial"/><ea typeface="Yu Gothic"/></rPr><t>${text}</t></r>`
/**
 * Draws the text of a shape without fill, 100 px from the corner of the canvas, and returns the box around its ink, from
 * the corner of the shape. Paragraphs are separated by "|".
 */
const draw = (body, text = 'HHHH', { w = 120, h = 120, align = 'l', rotation = 0, flip = '', kind = 'rect' } = {}) => {
  const paragraphs = text.split('|').map(t => `<p><pPr algn="${align}"/>${run(t)}</p>`).join('')
  const [shape] = readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/><sp><spPr><xfrm rot="${rotation * 60000}" ${flip}/><prstGeom prst="${kind}"/></spPr>
    <txBody><bodyPr ${body}/>${paragraphs}</txBody></sp></twoCellAnchor></wsDr>`), readTheme(null))
  const canvas = createCanvas(w + 200, h + 200), ctx = canvas.getContext('2d')
  drawShape(ctx, shape, 100, 100, w, h)
  const { data } = ctx.getImageData(0, 0, canvas.width, canvas.height)
  let left = Infinity, top = Infinity, right = -Infinity, bottom = -Infinity
  for (let y = 0; y < canvas.height; y++) {
    for (let x = 0; x < canvas.width; x++) {
      if (data[(y * canvas.width + x) * 4 + 3] < 100) continue
      left = Math.min(left, x - 100); right = Math.max(right, x - 99); top = Math.min(top, y - 100); bottom = Math.max(bottom, y - 99)
    }
  }
  return { left, top, right, bottom, w: right - left, h: bottom - top, x: (left + right) / 2, y: (top + bottom) / 2 }
}
const near = (a, b, tolerance = 3) => assert.ok(Math.abs(a - b) <= tolerance, `${a} is not near ${b}`)

test('vert starts at the top right and reads down, vert270 at the bottom left and reads up', () => {
  const down = draw('vert="vert"'), up = draw('vert="vert270"')
  for (const { w, h } of [down, up]) assert.ok(h > 2 * w, `${w}x${h}`)
  near(down.top, 6); assert.ok(down.left > 90)
  near(up.bottom, 114); assert.ok(up.right < 30)
  // The base line is on the left of vert, on the right of vert270: that side of the H is where the dots are.
  const middle = 'anchor="ctr"', side = vert => draw(`vert="${vert}" ${middle}`, '....').x - draw(`vert="${vert}" ${middle}`).x
  assert.ok(side('vert') < -2 && side('vert270') > 2)
})

test('anchor moves turned text sideways, the alignment moves it up and down', () => {
  assert.ok(draw('vert="vert" anchor="b"').right < 30)
  assert.ok(draw('vert="vert270" anchor="b"').left > 90)
  for (const vert of ['vert', 'vert270', 'eaVert', 'mongolianVert', 'wordArtVert', 'wordArtVertRtl']) {
    const { x, y } = draw(`vert="${vert}" anchor="ctr"`, 'HHH', { align: 'ctr' })
    near(x, 60); near(y, 60)
  }
  near(draw('vert="vert"', 'HHHH', { align: 'r' }).bottom, 114)
  near(draw('vert="vert270"', 'HHHH', { align: 'r' }).top, 6)
})

test('lines are as long as the shape is high', () => {
  const size = { w: 120, h: 60 }, one = draw('vert="vert"', 'HHHH', size), three = draw('vert="vert"', 'HHHH HHHH HHHH', size)
  assert.ok(three.w > 2.5 * one.w && three.h < 60)
  assert.equal(draw('vert="vert"', 'HHHH HHHH', { w: 30, h: 200 }).w, one.w)
})

test('East Asian letters stand upright in eaVert only; Latin ones lie down', () => {
  // 一 is a flat stroke: wide when upright, high when it lies on its side.
  const flat = vert => { const { w, h } = draw(`vert="${vert}"`, '一'); return w > 2 * h }
  assert.deepEqual(['vert', 'vert270', 'eaVert', 'mongolianVert', 'wordArtVert', 'wordArtVertRtl'].map(flat), [false, false, true, true, true, true])
  const { w, h } = draw('vert="eaVert"', 'HHHH')
  assert.ok(h > 2 * w)
  // The long vowel mark follows the line, and the full stop is in the upper right of its square.
  const mark = draw('vert="eaVert"', 'ー'), stop = draw('vert="eaVert"', '。'), square = draw('vert="eaVert"', '口')
  assert.ok(mark.h > 2 * mark.w)
  assert.ok(stop.x > square.x && stop.y < square.y)
})

test('stacked text has upright letters below each other', () => {
  const one = draw('vert="wordArtVert"', 'H'), four = draw('vert="wordArtVert"', 'HHHH')
  assert.ok(one.h > one.w && four.w === one.w && four.h > 4 * one.h)
})

test('the second line is on the left, or on the right for mongolianVert and wordArtVert', () => {
  for (const [vert, step] of [['vert', -1], ['eaVert', -1], ['wordArtVertRtl', -1], ['vert270', 1], ['mongolianVert', 1], ['wordArtVert', 1]]) {
    const one = draw(`vert="${vert}"`, 'H'), two = draw(`vert="${vert}"`, 'H|H')
    assert.ok(step < 0 ? two.left < one.left - 8 && two.right === one.right : two.right > one.right + 8 && two.left === one.left, vert)
    assert.ok(step < 0 ? one.left > 60 : one.right < 60, vert)
  }
})

test('insets stay with the sides of the shape', () => {
  assert.ok(draw('vert="vert" anchor="b" lIns="381000"').left >= 40)
  near(draw('vert="vert" tIns="381000"').top, 41)
  near(draw('vert="vert270" bIns="381000"').bottom, 79)
})

test('rot turns the text around the middle of its box', () => {
  const at = 'anchor="ctr"', options = { align: 'ctr' }, level = draw(at, 'HHHH', options), turned = draw(`${at} rot="5400000"`, 'HHHH', options)
  near(turned.w, level.h, 1); near(turned.h, level.w, 1); near(turned.x, 60); near(turned.y, 60)
  near(draw(`${at} rot="-5400000"`, 'HHHH', { ...options, rotation: 90 }).w, level.w, 1)
  assert.deepEqual(draw('rot="21600000"'), draw(''))
})

test('upright text ignores the turn and the flip of the shape, but not its own turn', () => {
  const at = 'anchor="ctr" upright="1"', options = { align: 'ctr' }, level = draw(at, 'HHHH', options)
  for (const rotation of [30, 90, 200, -80]) {
    const { w, h, x, y } = draw(at, 'HHHH', { ...options, rotation })
    near(w, level.w, 1); near(h, level.h, 1); near(x, 60); near(y, 60)
  }
  // As in Excel for Mac 16.94: insets, rot and vert apply as if the shape were not turned.
  const same = (a, b) => { for (const side of ['left', 'top', 'right', 'bottom']) near(a[side], b[side], 1) }
  for (const more of ['lIns="381000" tIns="190500" rIns="0" bIns="0"', 'rot="5400000"', 'vert="vert"']) {
    for (const turned of [{ rotation: 90 }, { rotation: 180 }, { flip: 'flipV="1"' }]) same(draw(`upright="1" ${more}`, 'HH', turned), draw(more, 'HH'))
  }
  // A shape on its side gives level text its short side to wrap in. The cell anchor holds the turned box.
  const box = { w: 50, h: 160, rotation: 90 }
  assert.ok(draw('upright="1"', 'HHHH HHHH', box).h > 1.5 * draw('upright="1"', 'HHHH', box).h)
})

test('clipped text ends at the edge of the shape', () => {
  const long = 'HHHH '.repeat(40)
  assert.ok(draw('vert="vert"', long).left < 0)
  assert.ok(draw('vert="vert" vertOverflow="clip"', long).left >= 0)
})

test('bad values are level text, and nothing breaks', () => {
  const level = draw('')
  for (const body of ['vert="constructor"', 'vert="__proto__"', 'vert=""', 'rot="x"', 'rot="Infinity"', 'upright="0"', 'vert="horz"']) assert.deepEqual(draw(body), level, body)
  for (const vert of ['vert', 'eaVert', 'wordArtVert']) {
    for (const [w, h] of [[0, 0], [0, 50], [50, 0], [5, 5]]) draw(`vert="${vert}" upright="1" rot="-1e300"`, 'H 日本、ー\ud800', { w, h, rotation: 45 })
    draw(`vert="${vert}"`, 'H日'.repeat(2000), { kind: 'ellipse' })
  }
})

test('draws the sample', async () => {
  const file = await readFile(new URL('samples/vertical-shape-text.xlsx', import.meta.url)), { shapes } = await (await readWorkbook(file)).sheet(0)
  assert.equal(shapes.length, 32)
  assert.equal(shapes[0].turn, null)
  assert.ok((await sheetToPng(file)).length > 1e4)
})
