import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { drawChart, readChart } from '../src/chart.js'
import { readTheme } from '../src/drawing.js'
import { readTrend, trendCurve, trendName } from '../src/trend.js'
import { readWorkbook } from '../src/xlsx.js'
import { parseXml } from '../src/xml.js'

const theme = Object.assign(readTheme(null), { excel2007: true }), font = { latin: 'Arial', ea: 'Arial', size: 10, color: '#000000' }
const read = (type, more = '', eq = '<dispRSqr val="1"/><dispEq val="1"/>') => readTrend(parseXml(`<trendline><spPr><ln w="28575"><solidFill><srgbClr val="FF0000"/></solidFill></ln></spPr><trendlineType val="${type}"/>${more}${eq}</trendline>`), theme, font)
const X = [1, 2, 3, 4, 5, 6], pairs = f => X.map(x => [x, f(x)])
const lines = (t, data, options) => trendCurve(t, data, options).lines.map(line => line.map(([text, raised]) => raised ? `^${text}^` : text).join(''))
const near = (got, want, slack = 1e-6) => assert.ok(Math.abs(got - want) <= slack, `${got} is not near ${want}`)

test('equation of every type', () => {
  assert.deepEqual(lines(read('linear'), pairs(x => 2 * x - 3)), ['y = 2x - 3', 'R^2^ = 1'])
  assert.deepEqual(lines(read('exp'), pairs(x => 3 * Math.exp(-0.5 * x))), ['y = 3e^-0.5x^', 'R^2^ = 1'])
  assert.deepEqual(lines(read('log'), pairs(x => 1234.56 - 20 * Math.log(x))), ['y = -20ln(x) + 1234.6', 'R^2^ = 1'])
  assert.deepEqual(lines(read('power'), pairs(x => 0.5 * x ** 1.5)), ['y = 0.5x^1.5^', 'R^2^ = 1'])
  assert.deepEqual(lines(read('poly', '<order val="4"/>'), pairs(x => 1.2 * x ** 4 - 3 * x ** 3 - 4 * x * x + 5 * x + 1)), ['y = 1.2x^4^ - 3x^3^ - 4x^2^ + 5x + 1', 'R^2^ = 1'])
  assert.deepEqual(lines(read('poly'), pairs(x => x * x)), ['y = x^2^', 'R^2^ = 1'])
})
test('numbers of the equation: six characters, or the format of the label', () => {
  assert.equal(lines(read('linear'), pairs(x => 0.00002 * x - 123.4567))[0], 'y = 2E-05x - 123.46')
  assert.equal(lines(read('linear'), pairs(x => 2.4e6 * x + 123456))[0], 'y = 2E+06x + 123456')
  const box = '<trendlineLbl><numFmt formatCode="0.00" sourceLinked="0"/></trendlineLbl>'
  assert.deepEqual(lines(read('linear', '', '<dispRSqr val="1"/><dispEq val="1"/>' + box), pairs(x => 2.345 * x + 1)), ['y = 2.35x + 1.00', 'R^2^ = 1.00'])
})
test('dates as x keep their precision', () => {
  const c = trendCurve(read('poly', '<order val="3"/>'), X.map(x => [45000 + x, x ** 3]))
  for (const [x, y] of c.points) near(y, (x - 45000) ** 3)
})
test('fixed intercept and R-squared', () => {
  const data = [[1, 3], [2, 4], [3, 8]]
  assert.deepEqual(lines(read('linear', '<intercept val="0"/>'), data), ['y = 2.5x', 'R^2^ = 0.9831']) // sum(z^2) / sum(y^2) = 87.5 / 89
  assert.deepEqual(lines(read('linear', '<intercept val="1"/>'), data), ['y = 2.0714x + 1', 'R^2^ = 0.8929']) // squared correlation
  assert.match(lines(read('exp', '<intercept val="2"/>'), data)[0], /^y = 2e/)
  assert.match(lines(read('exp', '<intercept val="-2"/>'), data)[0], /^y = 1\.\d+e/)
  // Of y itself, not of its logarithm.
  const [, fit] = lines(read('exp'), data), z = trendCurve(read('exp'), data).points
  assert.equal(z.length, 101)
  assert.equal(fit, 'R^2^ = 0.9622')
})
test('constant data has no R-squared', () => assert.deepEqual(lines(read('linear'), pairs(() => 5)), ['y = 5', 'R^2^ = #N/A']))
test('moving average starts at the end of its first period', () => {
  assert.deepEqual(trendCurve(read('movingAvg', '<period val="3"/>'), [[1, 3], [2, 6], [3, 9], [4, 0]]), { points: [[3, 6], [4, 5]] })
  assert.equal(trendCurve(read('movingAvg', '<period val="9"/>'), pairs(x => x)), null)
})
test('forecasts', () => {
  const t = read('linear', '<forward val="2"/><backward val="3"/>')
  assert.deepEqual(trendCurve(t, pairs(x => x)).points.map(p => p.map(Math.round)), [[-2, -2], [8, 8]])
  assert.equal(trendCurve(t, pairs(x => x), { category: true }).points[0][0], 0.5)
})
test('bad input', () => {
  assert.equal(read('constructor'), null)
  assert.equal(trendCurve(read('exp'), [[1, 2], [2, 0]]), null)
  assert.equal(trendCurve(read('power'), [[-1, 2], [2, 3]]), null)
  assert.equal(trendCurve(read('linear'), [[1, 2]]), null)
  assert.equal(trendCurve(read('linear'), [[1, 2], [1, 3]]), null)
  assert.equal(trendCurve(read('poly'), [[1, 1e308], [2, -1e308], [3, 1e308], [4, 1e308]]), null)
  assert.equal(lines(read('poly', '<order val="600"/>'), [[1, 2], [2, 4], [3, 6]])[0], 'y = 2x')
  for (const [, y] of trendCurve(read('exp', '<forward val="5000"/>'), pairs(x => x)).points) assert.ok(Number.isFinite(y))
})

/** A chart whose plot fills 200 x 100 px; gives the box of the red trendline, and the model. */
const chart = (type, trend, { legend = '', before = '', scaling = '<scaling><min val="0"/><max val="10"/></scaling>', more = '' } = {}) => {
  const cache = values => `<numRef><numCache><ptCount val="${values.length}"/>${values.map((v, i) => `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numCache></numRef>`
  const model = readChart(parseXml(`<chartSpace><spPr><noFill/><ln><noFill/></ln></spPr><chart><autoTitleDeleted val="1"/><plotArea><layout><manualLayout><layoutTarget val="inner"/><x val="0"/><y val="0"/><w val="1"/><h val="1"/></manualLayout></layout>
    <${type}>${before}<ser><idx val="0"/><tx><v>S</v></tx><spPr><noFill/><ln><noFill/></ln></spPr><marker><symbol val="none"/></marker><trendline><spPr><ln w="9525"><solidFill><srgbClr val="FF0000"/></solidFill></ln></spPr>${trend}</trendline><val>${cache([2, 4, 6, 8])}</val></ser><axId val="1"/><axId val="2"/></${type}>
    <catAx><axId val="1"/><axPos val="b"/><delete val="1"/></catAx><valAx><axId val="2"/><axPos val="l"/>${scaling}<delete val="1"/><crossBetween val="between"/></valAx>${more}</plotArea>${legend}</chart></chartSpace>`), theme, () => null, () => {})
  const ctx = createCanvas(200, 100).getContext('2d')
  drawChart(ctx, model, 200, 100)
  const { data } = ctx.getImageData(0, 0, 200, 100), xs = [], ys = []
  for (let i = 0; i < data.length; i += 4) if (data[i] > 128 && data[i + 3] > 128 && data[i + 1] < 64) { xs.push(i / 4 % 200); ys.push(Math.floor(i / 800)) }
  return { model, box: [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)] }
}
const isBox = (got, want) => got.forEach((v, i) => near(v, want[i], 2))

test('columns, lines and areas have trendlines, from the middle of the first category to that of the last', () => {
  for (const type of ['barChart', 'lineChart', 'areaChart']) isBox(chart(type, '<trendlineType val="linear"/>').box, [25, 20, 175, 80])
})
test('forecasts add categories and make room on the value axis', () => {
  isBox(chart('lineChart', '<trendlineType val="linear"/><forward val="1"/>').box, [20, 0, 180, 80])
  assert.ok(chart('lineChart', '<trendlineType val="linear"/><forward val="4"/>', { scaling: '' }).box[1] > 0)
})
test('a forecast keeps a second, hidden category axis in step', () => {
  const second = '<lineChart><ser><idx val="1"/><marker><symbol val="none"/></marker><spPr><ln w="9525"><solidFill><srgbClr val="FF0000"/></solidFill></ln></spPr><val><numLit><ptCount val="2"/><pt idx="0"><v>1</v></pt><pt idx="1"><v>9</v></pt></numLit></val></ser><axId val="3"/><axId val="4"/></lineChart>'
  const more = second + '<catAx><axId val="3"/><axPos val="b"/><delete val="1"/></catAx><valAx><axId val="4"/><axPos val="r"/><delete val="1"/><crossBetween val="between"/></valAx>'
  const white = '<trendlineType val="movingAvg"/><period val="9"/></trendline><trendline><spPr><ln><noFill/></ln></spPr><trendlineType val="linear"/><forward val="4"/>'
  isBox(chart('barChart', white, { more }).box.filter((_, i) => !(i % 2)), [12, 37]) // the first two of eight categories
})
test('an endless forecast is drawn in reasonable time', () => {
  const start = performance.now()
  for (const type of ['linear', 'exp']) chart('barChart', `<trendlineType val="${type}"/><forward val="1e300"/>`)
  assert.ok(performance.now() - start < 5000)
})
test('names and legend', () => {
  const average = read('movingAvg', '<period val="7"/>')
  assert.deepEqual([trendName(average, 'S'), trendName(read('poly'), 'S')], ['7 per. Mov. Avg. (S)', 'Poly. (S)'])
  assert.deepEqual([trendName(average, 'S', true), trendName(read('poly'), 'S', true)], ['7 区間移動平均 (S)', '多項式 (S)'])
  assert.equal(trendName(read('poly', '<name>Mine</name>'), 'S'), 'Mine')
  const key = '<legend><legendPos val="r"/>', hidden = '<trendlineType val="movingAvg"/><period val="9"/>'
  assert.ok(chart('barChart', hidden, { legend: key + '</legend>' }).box[0] < 200, 'the legend shows a line')
  assert.equal(chart('barChart', hidden, { legend: key + '<legendEntry><idx val="1"/><delete val="1"/></legendEntry></legend>' }).box[0], Infinity)
})
test('reads the trendlines of a workbook, with labels edited by hand', async () => {
  const { shapes } = await (await readWorkbook(await readFile(new URL('samples/trendlines.xlsx', import.meta.url)))).sheet(0)
  const trends = shapes.flatMap(s => s.model.groups.flatMap(g => g.series.flatMap(x => x.trends)))
  assert.deepEqual([...new Set(trends.map(t => t.type))].sort(), ['exp', 'linear', 'log', 'movingAvg', 'poly', 'power'])
  assert.deepEqual(trends.at(-1).note.lines, [[['Edited: 2x', false], ['1', true]]])
})
test('the categories of a forecast are outside of the groups of a multi-level axis', () => {
  const trend = '<trendline><trendlineType val="linear"/><forward val="2"/></trendline>', points = list => list.map((v, i) => v === null ? '' : `<pt idx="${i}"><v>${v}</v></pt>`).join('')
  const model = readChart(parseXml(`<chartSpace><chart><autoTitleDeleted val="1"/><plotArea><layout><manualLayout><layoutTarget val="inner"/><x val="0"/><y val="0"/><w val="1"/><h val="0.5"/></manualLayout></layout><barChart><ser><idx val="0"/>${trend}
    <cat><multiLvlStrRef><multiLvlStrCache><ptCount val="4"/><lvl>${points(['a', 'b', 'c', 'd'])}</lvl><lvl>${points(['North', null, null, 'South'])}</lvl></multiLvlStrCache></multiLvlStrRef></cat><val><numLit><ptCount val="4"/>${points([1, 2, 3, 4])}</numLit></val></ser><axId val="1"/><axId val="2"/></barChart>
    <catAx><axId val="1"/><axPos val="b"/></catAx><valAx><axId val="2"/><axPos val="l"/><crossBetween val="between"/></valAx></plotArea></chart></chartSpace>`), theme, () => null, () => {})
  const ctx = createCanvas(600, 200).getContext('2d'), at = {}, { fillText } = ctx
  ctx.fillText = (text, x, y) => { at[text] = ctx.getTransform().e; fillText.call(ctx, text, x, y) }
  drawChart(ctx, model, 600, 200)
  near(at.North, 150, 1) // over three of six categories
  near(at.South, 350, 1) // over one, although it is the last group
})
test('very many trendlines through very many points are not all drawn', () => {
  const values = Array.from({ length: 1e4 }, (_, i) => i % 7), trend = '<trendline><spPr><ln><solidFill><srgbClr val="FF0000"/></solidFill></ln></spPr><trendlineType val="poly"/><order val="6"/></trendline>'
  const drawn = count => {
    const model = readChart(parseXml(`<chartSpace><chart><plotArea><scatterChart><ser>${trend.repeat(count)}<val><f>A</f></val></ser><axId val="1"/><axId val="2"/></scatterChart><valAx><axId val="1"/><axPos val="b"/></valAx><valAx><axId val="2"/></valAx></plotArea></chart></chartSpace>`), theme, () => ({ values, codes: [] }), () => {})
    const ctx = createCanvas(200, 100).getContext('2d'), { stroke } = ctx
    let n = 0
    ctx.stroke = () => { if (ctx.strokeStyle === '#ff0000') n++; stroke.call(ctx) }
    drawChart(ctx, model, 200, 100)
    return n
  }
  assert.equal(drawn(5), 5)
  assert.equal(drawn(50), 20)
})
