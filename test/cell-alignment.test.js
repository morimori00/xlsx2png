import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const style = align => ({
  font: { name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: '#000000' }, fill: null,
  border: { left: null, right: null, top: null, bottom: null }, align: { h: 'general', v: 'bottom', wrap: false, indent: 0, ...align }
})

/** Draws one text and returns the texts drawn as [text, left, top], and the height of the first row. */
const draw = (text, align, { type = 's', cols = [200], rows = [100], autoRows = [false], merges = [], across, others = [], showGrid = false } = {}) => {
  const texts = [], lines = []
  const canvas = (w, h) => {
    const real = createCanvas(w, h), ctx = real.getContext('2d'), fillText = ctx.fillText.bind(ctx), fillRect = ctx.fillRect.bind(ctx)
    ctx.fillText = (t, x, y, max) => {
      const m = ctx.getTransform(), width = ctx.measureText(t).width, left = x - { left: 0, center: width / 2, right: width }[ctx.textAlign]
      texts.push([t, Math.round(m.a * left + m.c * y + m.e - 1), Math.round(m.b * left + m.d * y + m.f - 1), Math.round(width)])
      fillText(t, x, y, ...(max === undefined ? [] : [max]))
    }
    ctx.fillRect = (x, y, w, h) => { lines.push([x, y, w, h]); fillRect(x, y, w, h) }
    return real
  }
  const cells = [{ r: 0, c: 0, type, text, across, style: style(align) }, ...others]
  const { width, height } = renderSheet({ cols, rows, autoRows, cells, merges, showGrid, defaultCol: 64 }, canvas, 1)
  return { texts, lines, width, height: height - 3 }
}
const end = ([, x, , width]) => x + width
const near = (a, b, by = 2) => assert.ok(Math.abs(a - b) <= by, `${a}, not ${b}`)

test('distributed: words and East Asian characters fill the width, one word is centred', () => {
  for (const [text, want] of [['one two six', ['one', 'two', 'six']], ['東京都', ['東', '京', '都']], ['ｶﾞ', ['ｶ', 'ﾞ']], ['第2回 Excel', ['第', '2', '回', 'Excel']], ['データ', ['デ', 'ー', 'タ']]]) {
    const { texts } = draw(text, { h: 'distributed' })
    assert.deepEqual(texts.map(t => t[0]), want)
    near(texts[0][1], 3)
    near(end(texts.at(-1)), 197)
  }
  const [word] = draw('Thanks', { h: 'distributed' }).texts
  near(word[1] + word[3] / 2, 100)
  const [a, b, c] = draw('東京都', { h: 'distributed' }).texts
  near(b[1] - end(a), c[1] - end(b))
})

test('distributed: the indent counts on both sides', () => {
  const { texts } = draw('東京', { h: 'distributed', indent: 2 })
  near(texts[0][1], 21)
  near(end(texts[1]), 179)
})

test('"justify distributed" leaves the same space at the ends, but not around words', () => {
  const [a, b] = draw('東京', { h: 'distributed', lastLine: true }).texts
  near(a[1] - 3, b[1] - end(a))
  near(197 - end(b), b[1] - end(a))
  near(draw('one two', { h: 'distributed', lastLine: true }).texts[0][1], 3)
})

test('justify: every line but the last of a paragraph', () => {
  const { texts } = draw('one two six ten\none two', { h: 'justify' }, { cols: [90] })
  assert.deepEqual(texts.map(t => t[0]), ['one', 'two', 'six', 'ten', 'one two'])
  near(end(texts[2]), 87)
  near(texts[3][1], 3)
  assert.equal(draw('one two six ten', { h: 'justify', lastLine: true }, { cols: [90] }).texts.length, 4, 'a last line of one word stays')
})

test('fill: as many whole copies as fit, also of numbers', () => {
  const count = (text, options) => draw(text, { h: 'fill' }, options).texts[0][0].length / text.length
  const width = draw('abc', {}).texts[0][3]
  near(count('abc'), Math.floor(197 / width), 1)
  assert.ok(count('12', { type: 'n' }) > 5)
  assert.ok(count('abc', { cols: [200, 200], across: 1 }) > 1.8 * count('abc'))
  assert.equal(count('a text that is too long for its cell', { cols: [60, 60] }), 1)
  assert.ok(count('\u200b', {}) <= 200)
  assert.equal(draw('one two three four five', { h: 'fill', wrap: true }, { cols: [60] }).texts.length, 1, 'as in Excel, it does not wrap')
})

test('centre across selection: the empty cells with the same alignment, up to a merge', () => {
  const middle = ({ texts: [[, x, , width]] }) => x + width / 2, options = { cols: [60, 80, 100], across: 2 }
  near(middle(draw('Title', { h: 'centerContinuous' }, options)), 120)
  near(middle(draw('12.00', { h: 'centerContinuous' }, { ...options, type: 'n' })), 120)
  near(middle(draw('Title', { h: 'centerContinuous' }, { ...options, merges: [{ r: 0, c: 2, r2: 1, c2: 2 }] })), 70)
  assert.equal(draw('one two three four', { h: 'centerContinuous', wrap: true }, options).texts.length, 1)
  const inside = across => draw('T', { h: 'centerContinuous' }, { ...options, across, showGrid: true }).lines.some(([x, , w]) => x === 60 && w === 1)
  assert.deepEqual([inside(undefined), inside(2)], [true, false], 'no gridlines inside')
})

test('vertical justify and distributed wrap, and spread the lines over the height', () => {
  for (const v of ['justify', 'distributed']) {
    const { texts } = draw('one two three four five six', { v }, { cols: [80] }), y = texts.map(t => t[2])
    assert.ok(y.length > 2)
    assert.ok(y[0] < 20 && y.at(-1) > 90, `${v}: ${y}`)
    near(y[1] - y[0], y[2] - y[1])
  }
  const y = v => draw('one', { v }).texts[0][2]
  near(y('justify'), y('top'))
  near(y('distributed'), y('center'))
})

test('rows without a height grow for text that these alignments wrap', () => {
  const height = align => draw('one two three four five six', align, { cols: [80], rows: [20], autoRows: [true] }).height
  assert.equal(height({}), 20)
  for (const align of [{ h: 'justify' }, { h: 'distributed' }, { v: 'justify' }, { v: 'distributed' }]) assert.equal(height(align), height({ wrap: true }))
  assert.ok(height({ h: 'distributed', indent: 1 }) > height({ wrap: true }))
  assert.equal(draw('1234567', { h: 'distributed' }, { type: 'n', cols: [30], rows: [20], autoRows: [true] }).height, 20)
})

test('turned and stacked text is spread over the height', () => {
  const up = draw('one two', { v: 'distributed', rotation: 90 }).texts
  assert.deepEqual(up.map(t => t[0]), ['one', 'two'])
  near(up[0][2], 97)
  near(up[1][2] - up[1][3], 3)
  const y = align => draw('東京', { v: 'distributed', rotation: 255, ...align }).texts.map(t => t[2])
  assert.ok(y({})[1] - y({})[0] > 70)
  near(y({ indent: 1 })[0] - y({})[0], 9)
  assert.ok(y({ lastLine: true })[0] > y({})[0] + 5)
})

test('bad values and small cells do no harm', () => {
  for (const h of ['fill', 'justify', 'distributed', 'centerContinuous', 'nonsense']) {
    for (const [v, indent] of [['distributed', 1e9], ['justify', -5], ['nonsense', NaN]]) {
      for (const rotation of [undefined, 90, 255]) draw('東京 one\n\n two\u0301 ', { h, v, indent, rotation, lastLine: true }, { cols: [5], rows: [4], across: 3 })
    }
  }
})

const book = (cells, alignments) => readWorkbook(zip({
  '[Content_Types].xml': '<Types/>', '_rels/.rels': '<Relationships><Relationship Id="r" Type="x/officeDocument" Target="xl/workbook.xml"/></Relationships>',
  'xl/workbook.xml': '<workbook xmlns:r="r"><sheets><sheet name="A" sheetId="1" r:id="s"/></sheets></workbook>',
  'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="s" Type="x/worksheet" Target="s.xml"/><Relationship Id="t" Type="x/styles" Target="styles.xml"/></Relationships>',
  'xl/styles.xml': `<styleSheet><fonts><font><sz val="11"/><name val="Calibri"/></font></fonts><cellXfs><xf/>${alignments.map(a => `<xf><alignment ${a}/></xf>`).join('')}</cellXfs></styleSheet>`,
  'xl/s.xml': `<worksheet><sheetData>${cells}</sheetData></worksheet>`
})).then(b => b.sheet(0))
const text = (r, s, t = 'x') => `<c r="${r}" s="${s}" t="str"><v>${t}</v></c>`

test('reads how far an alignment goes on into empty cells', async () => {
  const { cells, cols } = await book(`
    <row r="1">${text('A1', 1)}<c r="B1" s="1"/><c r="C1" s="1"/><c r="D1" s="2"/></row>
    <row r="2">${text('A2', 2)}<c r="B2" s="2"/><c r="C2" s="2"><f>""</f><v></v></c></row>
    <row r="3">${text('A3', 1)}<c r="B3" s="1"/>${text('C3', 1)}<c r="D3"/><c r="E3" s="1"/></row>`, ['horizontal="centerContinuous"', 'horizontal="fill"'])
  assert.deepEqual(cells.map(c => c.across), [2, 1, 1, undefined])
  assert.equal(cols.length, 3)
})

test('a row formatted from end to end does not make the picture endless', async () => {
  const { cols } = await book(`<row r="1">${text('A1', 1)}${'<c s="1"/>'.repeat(16383)}</row>`, ['horizontal="centerContinuous"'])
  assert.equal(cols.length, 101)
})

test('reads justifyLastLine, but not together with an indent', async () => {
  const { cells } = await book(`<row r="1">${text('A1', 1)}${text('B1', 2)}</row>`, ['horizontal="distributed" justifyLastLine="1"', 'horizontal="distributed" justifyLastLine="1" indent="1"'])
  assert.deepEqual(cells.map(c => c.style.align.lastLine), [true, undefined])
})

test('text that is spread over the height wraps instead of shrinking', async () => {
  const { cells } = await book(`<row r="1">${text('A1', 1)}${text('B1', 2)}</row>`, ['shrinkToFit="1"', 'vertical="distributed" shrinkToFit="1"'])
  assert.deepEqual(cells.map(c => c.style.align.shrink), [true, undefined])
})
