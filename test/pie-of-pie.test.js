import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { drawChart, readChart, wholeShares } from '../src/chart.js'
import { seriesColor } from '../src/color.js'
import { readTheme } from '../src/drawing.js'
import { splitPoints } from '../src/of-pie.js'
import { readWorkbook } from '../src/xlsx.js'
import { parseXml } from '../src/xml.js'

const COLORS = ['FF0000', '00FF00', '0000FF', 'FFFF00']
const point = (i, color, more = '') => `<dPt><idx val="${i}"/>${more}<spPr><solidFill><srgbClr val="${color}"/></solidFill></spPr></dPt>`
const LINES = '<serLines><spPr><ln w="19050"><solidFill><srgbClr val="00FFFF"/></solidFill></ln></spPr></serLines>'
/** Draws a chart that fills 304x104 px: 2 px stay free on each side. Points are red, green, blue and yellow; "Other" is black. */
const chart = (type, options, { lang = 'en-US', values = [30, 30, 20, 20], points = COLORS.map((c, i) => point(i, c)).join('') + point(4, '000000'), labels = '' } = {}) => {
  const data = `<val><numLit><ptCount val="${values.length}"/>${values.map((v, i) => v === null ? '' : `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numLit></val>`
  const warnings = [], [w, h] = [304, 104], canvas = createCanvas(w, h), ctx = canvas.getContext('2d')
  const model = readChart(parseXml(`<chartSpace><lang val="${lang}"/><spPr><noFill/><ln><noFill/></ln></spPr><chart><autoTitleDeleted val="1"/><plotArea><layout><manualLayout><x val="0"/><y val="0"/><w val="1"/><h val="1"/></manualLayout></layout>
    <ofPieChart><ofPieType val="${type}"/><varyColors val="1"/><ser><idx val="0"/>${points}${labels}${data}</ser>${options}</ofPieChart></plotArea></chart></chartSpace>`), readTheme(null), () => null, m => warnings.push(m))
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, w, h)
  // Every text that is drawn, with its place.
  const texts = [], fillText = ctx.fillText.bind(ctx)
  ctx.fillText = (text, x, y) => { const t = ctx.getTransform(); texts.push([text, Math.round(t.e), Math.round(t.f)]); fillText(text, x, y) }
  drawChart(ctx, model, w, h)
  const { data: px } = ctx.getImageData(0, 0, w, h)
  const at = (x, y) => [0, 1, 2].map(k => px[(y * w + x) * 4 + k].toString(16).padStart(2, '0')).join('').toUpperCase()
  const box = color => { let b = [w, h, -1, -1]; for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (at(x, y) === color) b = [Math.min(b[0], x), Math.min(b[1], y), Math.max(b[2], x), Math.max(b[3], y)]; return b }
  return { at, box, texts, warnings }
}
const near = (got, want, slack = 1) => got.forEach((v, i) => assert.ok(Math.abs(v - want[i]) <= slack, `${got} is not near ${want}`))
const setup = (split, size = 100, gap = 100) => `<gapWidth val="${gap}"/>${split}<secondPieSize val="${size}"/>`
const LAST2 = '<splitType val="pos"/><splitPos val="2"/>'

test('which points are in the second part', () => {
  const split = (split, at, values, points = []) => splitPoints({ split, at, points: new Set(points) }, values).map(Number).join('')
  assert.equal(split('auto', undefined, [4, 3, 2, 1]), '0011')
  assert.equal(split('auto', undefined, [1, 1, 1, 1, 1, 1, 1, 1]), '00000111')
  assert.equal(split('auto', undefined, [1, 1, 1, 1, 1, 1, 1, 1, 1, 1]), '0000001111')
  assert.equal(split('pos', 1, [1, 2, 3]), '001')
  assert.equal(split('pos', 0, [1, 2, 3]), '000')
  assert.equal(split('pos', 32000, [1, 2, 3]), '111')
  assert.equal(split('auto', undefined, [1]), '0', 'the first point stays')
  assert.equal(split('val', 10, [10, 9, null, 11, 3]), '01001')
  assert.equal(split('percent', 10, [10, 9, 71, 10]), '0100')
  assert.equal(split('cust', undefined, [1, 2, 3, 4], [0, 2, 99, -1]), '1010')
  assert.equal(split('nonsense', NaN, [1, 2, 3]), '001')
  assert.equal(split('pos', -5, [1, 2, 3]), '000')
  assert.equal(split('percent', 10, []), '')
})

test('pie of pie: two pies, "Other" on the right, the same first angle', () => {
  const { at, box, warnings } = chart('pie', setup(LAST2) + LINES)
  assert.deepEqual(warnings, [])
  // 304 px wide: radius 50, gap 50, radius 50, in the middle. "Other" is 40%: 72 degrees above and below the horizontal.
  near(box('000000'), [77, 5, 126, 98], 2)
  assert.deepEqual([at(75, 85), at(60, 30)], ['FF0000', '00FF00'])
  assert.deepEqual([at(210, 80), at(240, 40)], ['0000FF', 'FFFF00'])
  near([box('0000FF')[0], box('FFFF00')[2]], [177, 276])
  near([box('00FFFF')[1], box('00FFFF')[3]], [2, 101], 3)
})

test('secondPieSize and gapWidth', () => {
  const half = chart('pie', setup(LAST2, 50, 0)), wide = chart('pie', setup(LAST2, '50%', '200%'))
  near([half.box('0000FF')[0], half.box('FFFF00')[2]], [177, 226])
  near([half.box('0000FF')[0] - half.box('000000')[2]], [1], 2)
  near([wide.box('0000FF')[0], wide.box('FFFF00')[2]], [227, 276], 2)
  assert.deepEqual(chart('pie', setup(LAST2, 9999, -5)).box('0000FF'), chart('pie', setup(LAST2, 200, 0)).box('0000FF'))
})

test('bar of pie: half as wide as high, the first point on top', () => {
  const { box } = chart('bar', setup(LAST2))
  near(box('0000FF'), [189, 2, 238, 51]); near(box('FFFF00'), [189, 52, 238, 101])
  near(box('000000'), [115, 5, 163, 98], 2)
})

test('labels: share of the whole, and "Other" has the sum', () => {
  const labels = '<dLbls><dLblPos val="ctr"/><showVal val="1"/><showCatName val="1"/><showSerName val="0"/><showPercent val="1"/></dLbls>'
  for (const type of ['pie', 'bar']) {
    const { texts } = chart(type, setup(LAST2), { labels, values: [60, 60, 40, 40] })
    assert.deepEqual(texts.map(t => t[0]).sort(), ['1, 60, 30%', '2, 60, 30%', '3, 40, 20%', '4, 40, 20%', 'Other, 80, 40%'])
  }
  assert.ok(chart('pie', setup(LAST2), { labels, lang: 'ja-JP' }).texts.some(t => t[0].startsWith('その他')))
  // Room for the labels makes the radius 28; they stand 5 px to the right of the bar.
  const [, x] = chart('bar', setup(LAST2), { labels: labels.replace('ctr', 'outEnd') }).texts.find(t => t[0].startsWith('3'))
  near([x], [206])
})

test('pulling out "Other" keeps the size of the pies', () => {
  const pulled = chart('pie', setup(LAST2), { points: COLORS.map((c, i) => point(i, c)).join('') + point(4, '000000', '<explosion val="20"/>') })
  const plain = chart('pie', setup(LAST2))
  assert.deepEqual(pulled.box('00FF00'), plain.box('00FF00'))
  near([pulled.box('000000')[2] - plain.box('000000')[2]], [10])
})

test('nothing or everything in the second part, and bad input', () => {
  const none = chart('pie', setup('<splitType val="val"/><splitPos val="1"/>') + LINES)
  assert.deepEqual([none.box('000000')[2], none.box('00FFFF')[2]], [-1, -1])
  assert.equal(none.at(60, 80), '00FF00')
  const all = chart('bar', setup('<splitType val="val"/><splitPos val="100"/>') + LINES)
  assert.equal(all.at(110, 52), '000000')
  for (const values of [[], [0, 0], [null, null], [-1, -2]]) assert.equal(chart('pie', LINES, { values }).box('000000')[2], -1)
  chart('nonsense', '<gapWidth val="x"/><splitType/><splitPos val="x"/><custSplit><secondPiePt/></custSplit><secondPieSize val=""/>' + LINES)
})

test('the sample has all its charts', async () => {
  const { shapes } = await (await readWorkbook(await readFile(new URL('samples/pie-of-pie.xlsx', import.meta.url)))).sheet(0)
  assert.equal(shapes.length, 12)
})

test('colours of many points and whole percents, as measured in Excel for Mac 16.94', () => {
  const colors = 'FFFFFF 000000 E7E6E6 44546A 4F81BD C0504D 9BBB59 8064A2 4BACC6 F79646'.split(' ')
  assert.deepEqual([[0, 5], [5, 12], [7, 12], [0, 19], [18, 19]].map(([i, n]) => seriesColor(i, colors, n)), ['#4f81bd', '#cc7b38', '#c0504d', '#3c6494', '#b6c3dc'])
  const percents = values => wholeShares(values).map(v => Math.round(v * 100))
  assert.deepEqual(percents([15, 12, 17, 18, 21, 3, 4, 2]), [16, 13, 19, 20, 23, 3, 4, 2])
  assert.deepEqual([percents([1, 1, 1]), percents([30, 30, 30, 1, 1]), percents([5, 5, 5, 5, 5, 5, 1])], [[34, 33, 33], [32, 33, 33, 1, 1], [16, 16, 16, 16, 16, 16, 4]])
  assert.deepEqual([percents([]), percents([null, 0])], [[], [0, 0]])
})
