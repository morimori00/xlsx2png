import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { sheetToPng } from '../src/index.js'
import { renderSheet } from '../src/render.js'
import { visualOrder } from '../src/rtl.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const HEBREW = 'שלום', LONG = 'שלום עולם זה טקסט ארוך', line = color => ({ style: 'medium', color })
const cell = (r, c, text, { type = 's', fill = null, border = {}, align = {}, ...rest } = {}) => ({
  r, c, text, type, ...rest,
  style: {
    font: { name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: '#000000' }, fill,
    border: { left: null, right: null, top: null, bottom: null, ...border }, align: { h: 'general', v: 'bottom', wrap: false, indent: 0, ...align }
  }
})
const draw = (cells, { cols = [60, 80, 100], rows = [20, 20], rtl = true, ...rest } = {}) => {
  const canvas = renderSheet({ cols, rows, autoRows: rows.map(() => false), cells, merges: [], showGrid: false, defaultCol: 64, rtl, ...rest }, createCanvas, 1)
  const { data } = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height)
  const at = (x, y) => '#' + [...data.subarray((y * canvas.width + x) * 4, (y * canvas.width + x) * 4 + 3)].map(v => v.toString(16).padStart(2, '0')).join('')
  /** Leftmost and rightmost pixel that is not white in the first row, or null. */
  const ink = () => {
    const seen = Array.from({ length: canvas.width }, (_, x) => x).filter(x => Array.from({ length: 20 }, (_, y) => at(x, y)).some(p => p !== '#ffffff'))
    return seen.length ? [seen[0], seen.at(-1)] : null
  }
  return { canvas, at, ink }
}
const book = (sheet, xf = '') => zip({
  'xl/workbook.xml': '<workbook><sheets><sheet name="S" r:id="a"/></sheets></workbook>',
  'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="a" Type="x/worksheet" Target="s.xml"/><Relationship Id="b" Type="x/styles" Target="st.xml"/></Relationships>',
  'xl/st.xml': `<styleSheet><cellXfs><xf>${xf}</xf></cellXfs></styleSheet>`,
  'xl/s.xml': `<worksheet>${sheet}<sheetData><row><c t="inlineStr"><is><t>a</t></is></c></row></sheetData></worksheet>`
})
const read = async (...args) => (await readWorkbook(book(...args))).sheet(0)

test('reads rightToLeft and readingOrder; bad values are ignored', async () => {
  const views = attrs => `<sheetViews><sheetView ${attrs}/></sheetViews>`
  assert.deepEqual([(await read(views('rightToLeft="1"'))).rtl, (await read(views('rightToLeft="0"'))).rtl, (await read('')).rtl], [true, false, false])
  const order = async v => (await read('', `<alignment readingOrder="${v}"/>`)).cells[0].style.align.readingOrder
  assert.deepEqual([await order(0), await order(1), await order(2), await order(7), await order('x')], [undefined, 1, 2, undefined, undefined])
})

test('column A is at the right', () => {
  const { at, canvas } = draw([cell(0, 0, '', { fill: '#ff0000' }), cell(0, 2, '', { fill: '#0000ff' })])
  assert.equal(canvas.width, 243)
  assert.deepEqual([at(50, 10), at(140, 10), at(210, 10)], ['#0000ff', '#ffffff', '#ff0000'])
})

test('borders change sides', () => {
  const border = { left: line('#ff0000'), right: line('#0000ff') }
  assert.deepEqual([draw([cell(0, 1, '', { border })]).at(101, 10), draw([cell(0, 1, '', { border })]).at(181, 10)], ['#0000ff', '#ff0000'])
})

test('a merge shows its first cell, now the one at the right', () => {
  const merges = [{ r: 0, c: 0, r2: 0, c2: 1 }], { at, ink } = draw([cell(0, 0, '', { fill: '#ff0000', border: { left: line('#00ff00') } }), cell(0, 1, 'hidden')], { merges, showGrid: true })
  assert.deepEqual([at(110, 10), at(180, 10), at(230, 10), at(241, 10)], ['#ff0000', '#ff0000', '#ff0000', '#00ff00'])
  assert.ok(ink()[0] <= 101)
})

test('general alignment follows the text, not the sheet', () => {
  for (const rtl of [true, false]) {
    const middle = (...args) => { const [a, b] = draw([cell(0, 0, ...args)], { cols: [200], rtl }).ink(); return (a + b) / 2 }
    assert.ok(middle('abc') < 50 && middle(HEBREW) > 150 && middle('مرحبا') > 150)
    assert.ok(middle('12', { type: 'n' }) > 150)
    assert.ok(Math.abs(middle('TRUE', { type: 'b' }) - 101) < 2)
    assert.ok(middle(HEBREW, { align: { h: 'left' } }) < 50 && middle('abc', { align: { h: 'right' } }) > 150)
  }
})

test('reading order: from the style, or by the first letter', () => {
  const order = (text, align, type) => {
    const seen = [], make = (...a) => { const canvas = createCanvas(...a), x = canvas.getContext('2d'), f = x.fillText.bind(x); x.fillText = (...r) => { seen.push(x.direction); f(...r) }; return canvas }
    renderSheet({ cols: [100], rows: [20], autoRows: [false], cells: [cell(0, 0, text, { align, type })], merges: [], showGrid: false }, make, 1)
    return seen[0]
  }
  for (const text of ['abc', `abc ${HEBREW}`, '12 !', `(abc) ${HEBREW}`, `(${HEBREW}) abc`, ` 1. ${HEBREW}`]) assert.equal(order(text), 'ltr', text)
  for (const text of [HEBREW, `${HEBREW} abc`, 'مرحبا']) assert.equal(order(text), 'rtl', text)
  assert.deepEqual([order('abc', { readingOrder: 2 }), order(HEBREW, { readingOrder: 1 }), order('-5', { readingOrder: 2 }, 'n')], ['rtl', 'ltr', 'ltr'])
})

test('pieces with several fonts are put in the order in which they are seen', () => {
  const order = (rtl, ...texts) => visualOrder(texts.map(text => ({ text })), rtl).map(p => p.text).join('|')
  assert.equal(order(false, 'a', 'b'), 'a|b')
  assert.equal(order(false, 'a', 'א', ' - ', 'ב', '!', 'c'), 'a|ב| - |א|!|c')
  assert.equal(order(true, 'א', 'ב'), 'ב|א')
  assert.equal(order(true, 'א', 'a', ' ', 'b', 'ב'), 'ב|a| |b|א')
})

test('text overflows to the left into the next columns, and adds some at the left edge', () => {
  assert.ok(draw([cell(0, 0, LONG)]).ink()[0] < 175)
  assert.ok(draw([cell(0, 0, LONG), cell(0, 1, ' ')]).ink()[0] >= 181)
  assert.equal(draw([cell(0, 0, LONG)], { cols: [60] }).canvas.width, 63 + 2 * 64)
  assert.equal(draw([cell(0, 0, 'a long text that does not fit')], { cols: [60] }).canvas.width, 63)
  assert.equal(draw([cell(0, 0, LONG)], { cols: [60], rtl: false }).canvas.width, 63)
})

test('shapes move to the other side but are not mirrored', () => {
  const shape = { kind: 'rightArrow', adjust: {}, fill: '#ff0000', rotation: 0, text: [], crop: [0, 0, 0, 0] }, rows = [20, 20]
  const box = s => { const { ink, at } = draw([], { rows, shapes: [{ ...shape, ...s }] }), [a, b] = ink(); return [a, b, at(b - 1, 11) === '#ff0000', at(a + 1, 2) === '#ffffff'] }
  // 10 px from the edge of column A, 60 px wide; the arrow still points to the right.
  assert.deepEqual(box({ from: { c: 0, dx: 10, r: 0, dy: 0 }, to: { c: 1, dx: 10, r: 1, dy: 0 } }), [171, 230, true, true])
  assert.deepEqual(box({ from: { c: 0, dx: 10, r: 0, dy: 0 }, shift: [0, 0], size: [60, 20] }), [171, 230, true, true])
  // Ends on the edge after the last column, and anchors outside the sheet.
  assert.deepEqual(box({ from: { c: 2, dx: 0, r: 0, dy: 0 }, to: { c: 3, dx: 0, r: 1, dy: 0 } }).slice(0, 2), [1, 100])
  draw([], { shapes: [{ ...shape, from: { c: 9, dx: 5, r: 0, dy: 0 }, to: { c: 16383, dx: 5, r: 1, dy: 0 } }] })
})

test('data bars start at the right unless they say otherwise', async () => {
  const { cells } = await (await readWorkbook(await readFile(new URL('samples/right-to-left.xlsx', import.meta.url)))).sheet(0)
  const bar = r => { const { from, to } = cells.find(cell => cell.r === r && cell.c === 1).bar; return [from, to] }
  assert.deepEqual([bar(15), bar(16), bar(17)], [[1 - 30 / 80, 1], [0, 30 / 80], [1 - 30 / 80, 1]])
})

test('the sample and an empty sheet are drawn', async () => {
  const data = await readFile(new URL('samples/right-to-left.xlsx', import.meta.url))
  for (const sheet of [0, 1]) assert.ok((await sheetToPng(data, { sheet })).length > 1000)
  assert.equal(draw([]).canvas.width, 243)
})
