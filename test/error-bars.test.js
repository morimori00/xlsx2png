import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas } from '@napi-rs/canvas'
import { drawChart, readChart, uncached } from '../src/chart.js'
import { readTheme } from '../src/drawing.js'
import { readErrorBars } from '../src/errorbars.js'
import { parseXml } from '../src/xml.js'

const cache = (tag, values) => `<${tag}><numRef><f>S!A1</f><numCache><ptCount val="${values.length}"/>${values.map((v, i) => v === null ? '' : `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numCache></numRef></${tag}>`
const HIDDEN = '<spPr><noFill/><ln><noFill/></ln></spPr>', LIMITS = '<min val="0"/><max val="10"/>'
/** 2 px wide red error bars. */
const err = (kind, val, { dir = '', sides = 'both', bare = 1, more = '' } = {}) => `<errBars>${dir && `<errDir val="${dir}"/>`}<errBarType val="${sides}"/><errValType val="${kind}"/><noEndCap val="${bare}"/>${more}${val === null ? '' : `<val val="${val}"/>`}<spPr><ln w="19050"><solidFill><srgbClr val="FF0000"/></solidFill></ln></spPr></errBars>`
const ser = (values, errors = '', xs) => `<ser><idx val="0"/>${HIDDEN}<marker><symbol val="none"/></marker>${errors}${xs ? cache('xVal', xs) + cache('yVal', values) : cache('val', values)}</ser>`
const axis = (kind, id, cross, scale = '') => `<${kind}><axId val="${id}"/><scaling>${scale}</scaling><axPos val="${id === 1 ? 'b' : 'l'}"/><delete val="1"/><crossAx val="${cross}"/></${kind}>`

/** Draws a chart whose plot fills x 0..200, y 0..100 (axes 0..10) and returns the boxes [left, top, right, bottom] of what is red, one for each separate part along x. */
const draw = (type, body, { scale = LIMITS, xAxis = 'catAx', lookup = () => null } = {}) => {
  const root = parseXml(`<chartSpace>${HIDDEN}<chart><autoTitleDeleted val="1"/><plotArea><layout><manualLayout><layoutTarget val="inner"/><x val="0"/><y val="0"/><w val="1"/><h val="1"/></manualLayout></layout><${type}>${body}<axId val="1"/><axId val="2"/></${type}>${axis(xAxis, 1, 2, xAxis === 'valAx' ? LIMITS : '')}${axis('valAx', 2, 1, scale)}</plotArea></chart></chartSpace>`)
  const canvas = createCanvas(200, 100), ctx = canvas.getContext('2d'), parts = []
  drawChart(ctx, readChart(root, Object.assign(readTheme(null), { excel2007: true }), lookup, () => {}), 200, 100)
  const { data } = ctx.getImageData(0, 0, 200, 100)
  for (let x = 0; x < 200; x++) {
    const ys = Array.from({ length: 100 }, (_, y) => y).filter(y => data[(y * 200 + x) * 4 + 3] > 200 && data[(y * 200 + x) * 4] > 200)
    if (!ys.length) continue
    if (parts.at(-1)?.[2] !== x - 1) parts.push([x, 100, x, 0])
    const b = parts.at(-1)
    b[1] = Math.min(b[1], ys[0]); b[2] = x; b[3] = Math.max(b[3], ys.at(-1))
  }
  return parts
}
const near = (got, want) => {
  assert.equal(got.length, want.length, JSON.stringify(got))
  got.forEach((b, k) => b.forEach((v, i) => assert.ok(Math.abs(v - want[k][i]) <= 1, `${JSON.stringify(got)} is not near ${JSON.stringify(want)}`)))
}
const column = (values, errors, options) => draw('barChart', '<barDir val="col"/><grouping val="clustered"/>' + ser(values, errors), options)

test('fixed and percentage lengths, plus and minus', () => {
  near(column([5, 8], err('fixedVal', 2)), [[49, 30, 50, 69], [149, 0, 150, 39]])
  near(column([5, 8], err('percentage', 50, { sides: 'minus' })), [[49, 50, 50, 74], [149, 20, 150, 59]])
  near(column([5], err('fixedVal', 3, { sides: 'plus' })), [[99, 20, 100, 49]])
  near(column([null, 5], err('fixedVal', 2)), [[149, 30, 150, 69]])
})

test('percentages and custom lengths below zero turn round', () => {
  // Minus 100% is the way to draw lines to the axis.
  near(column([-5], err('percentage', 100, { sides: 'minus' }), { scale: '<min val="-10"/><max val="10"/>' }), [[99, 50, 100, 74]])
  near(column([5], err('cust', null, { sides: 'plus', more: cache('plus', [-3]) })), [[99, 50, 100, 79]])
})

test('statistics: deviation around the mean, standard error around each point', () => {
  // Mean 5, standard deviation 2, standard error 2 / sqrt(3).
  near(column([3, 5, 7], err('stdDev', 1)), [[32, 30, 33, 69], [99, 30, 100, 69], [166, 30, 167, 69]])
  near(column([3, 5, 7], err('stdErr', null)), [[32, 58, 33, 81], [99, 38, 100, 61], [166, 18, 167, 41]])
})

test('custom lengths: one for each point, one for all, none', () => {
  near(column([5, 5, 5], err('cust', null, { more: cache('plus', [1, null, 3]) + cache('minus', [2, null, 0]) })), [[32, 40, 33, 69], [166, 20, 167, 49]])
  near(column([5, 5], err('cust', null, { more: cache('plus', [2]) })), [[49, 30, 50, 49], [149, 30, 150, 49]])
  const bare = '<plus><numRef><f>S!B1:B2</f></numRef></plus>', root = parseXml(`<c><errBars>${bare}</errBars></c>`)
  assert.deepEqual(uncached(root), ['S!B1:B2'])
  near(column([5, 5], err('cust', null, { more: bare }), { lookup: f => f === 'S!B1:B2' ? { values: [2, 4], codes: [] } : null }), [[49, 30, 50, 49], [149, 10, 150, 49]])
})

test('end caps are 7 px wide, also on a bar without length', () => {
  near(column([5], err('fixedVal', 2, { bare: 0 })), [[97, 29, 102, 70]])
  near(column([5], err('fixedVal', 0, { bare: 0 })), [[97, 49, 102, 50]])
  assert.deepEqual(column([5], err('fixedVal', 0)), [])
})

test('bars that leave the plot stop at its edge, without a cap', () => {
  near(column([5], err('fixedVal', 20, { bare: 0 })), [[99, 0, 100, 99]])
  near(column([5], err('fixedVal', 1e300, { bare: 0 })), [[99, 0, 100, 99]])
})

test('horizontal bars, lines, areas and scatter charts', () => {
  near(draw('barChart', '<barDir val="bar"/><grouping val="clustered"/>' + ser([5], err('fixedVal', 2))), [[60, 49, 139, 50]])
  near(draw('lineChart', '<grouping val="standard"/>' + ser([5, 5], err('fixedVal', 2, { dir: 'y' }))), [[49, 30, 50, 69], [149, 30, 150, 69]])
  near(draw('areaChart', '<grouping val="standard"/>' + ser([5, 5], err('fixedVal', 2, { dir: 'y' }))), [[49, 30, 50, 69], [149, 30, 150, 69]])
  assert.deepEqual(draw('lineChart', '<grouping val="standard"/>' + ser([5, 5], err('fixedVal', 2, { dir: 'x' }))), [], 'lines have no x error bars')
  const scatter = (type, errors) => draw(type, ser([5], errors, [4]).replace('</ser>', cache('bubbleSize', [1]) + '</ser>'), { xAxis: 'valAx' })
  for (const type of ['scatterChart', 'bubbleChart']) {
    near(scatter(type, err('fixedVal', 2, { dir: 'x' })), [[40, 49, 119, 50]])
    near(scatter(type, err('percentage', 50, { dir: 'x', sides: 'plus' }) + err('fixedVal', 2, { dir: 'y' })), [[79, 30, 119, 69]])
  }
})

test('stacked series have their error bars at the top of their part', () => {
  const stacked = grouping => draw('barChart', `<barDir val="col"/><grouping val="${grouping}"/>${ser([4])}${ser([4], err('fixedVal', 1))}<overlap val="100"/>`, { scale: grouping === 'stacked' ? LIMITS : '<min val="0"/><max val="2"/>' })
  near(stacked('stacked'), [[99, 10, 100, 29]])
  near(stacked('percentStacked'), [[99, 44, 100, 56]])
})

// As measured in Excel for Mac 16.94.
test('in a stack, statistics are about the sums, and bars beyond 100% extend the axis', () => {
  const stacked = (grouping, low, high, errors, scale = LIMITS) => draw('barChart', `<barDir val="col"/><grouping val="${grouping}"/>${ser(low)}${ser(high, errors)}<overlap val="100"/>`, { scale })
  // Sums 4, 6, 8: 6 +/- 2; their standard error is 1.15.
  near(stacked('stacked', [1, 5, 2], [3, 1, 6], err('stdDev', 1)), [[32, 20, 33, 59], [99, 20, 100, 59], [166, 20, 167, 59]])
  near(stacked('stacked', [1, 5, 2], [3, 1, 6], err('stdErr', 1)), [[32, 48, 33, 71], [99, 28, 100, 51], [166, 8, 167, 31]])
  near(stacked('percentStacked', [4], [4], err('percentage', 20), ''), [[99, 27, 100, 39]]) // 90% to 110% of an axis that ends at 150%
})

test('an open axis makes room for the error bars', () => {
  const top = errors => { const [bar] = column([6], errors, { scale: '' }); return bar }
  // 0..14 instead of 0..7: 6 + 6 = 12 is inside.
  assert.ok(top(err('fixedVal', 6))[1] > 5)
})

test('on a logarithmic axis nothing goes below zero', () => {
  near(column([10], err('fixedVal', 20), { scale: '<logBase val="10"/><min val="1"/><max val="100"/>' }), [[99, 26, 100, 49]])
})

test('bad values do not stop the chart', () => {
  for (const e of ['<errBars/>', err('nonsense', 'abc'), err('valueOf', 1), err('__proto__', 1), err('stdDev', 'NaN'), err('stdErr', 1e308), err('percentage', '1e308'), err('cust', 1), err('cust', 1, { more: '<plus><numLit><ptCount val="99999999999"/></numLit></plus><minus/>' }), err('fixedVal', 1, { sides: 'x', dir: 'z' }), err('fixedVal', 1).repeat(1000)]) {
    for (const type of ['barChart', 'lineChart', 'areaChart', 'scatterChart', 'bubbleChart', 'stockChart', 'pieChart', 'radarChart']) for (const scale of ['', LIMITS]) draw(type, ser([5, null], e) + ser([], e), { scale })
  }
  near(column([5], err('nonsense', 'abc')), [[99, 40, 100, 59]])
})

test('without <noEndCap> only files of Excel 2007 mean caps', () => {
  const read = (xml, excel2007) => readErrorBars(parseXml(`<ser><errBars>${xml}</errBars></ser>`), 'barChart', Object.assign(readTheme(null), { excel2007 }), () => null)[0].cap
  assert.deepEqual([read('', true), read('', false), read('<noEndCap/>', true), read('<noEndCap val="0"/>', false)], [true, false, false, true])
})
