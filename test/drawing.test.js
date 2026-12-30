import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas } from '@napi-rs/canvas'
import { drawChart, readChart, uncached } from '../src/chart.js'
import { drawShape, readDrawing, readTheme } from '../src/drawing.js'
import { parseXml } from '../src/xml.js'

const pixels = (w, h, draw) => {
  const canvas = createCanvas(w, h), ctx = canvas.getContext('2d')
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, w, h)
  draw(ctx)
  const { data } = ctx.getImageData(0, 0, w, h)
  const at = (x, y) => '#' + [...data.subarray((y * w + x) * 4, (y * w + x) * 4 + 3)].map(v => v.toString(16).padStart(2, '0')).join('')
  /** Bounding box [left, top, right, bottom] of a colour. */
  const box = color => { let b = [w, h, -1, -1]; for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (at(x, y) === color) b = [Math.min(b[0], x), Math.min(b[1], y), Math.max(b[2], x), Math.max(b[3], y)]; return b }
  return { at, box }
}

// ---- Groups ----

const xfrm = (x, y, w, h, more = '', child = '') => `<a:xfrm ${more}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/>${child}</a:xfrm>`
const sp = (color, ...at) => `<sp><spPr>${xfrm(...at)}<a:prstGeom prst="rect"/><a:solidFill>${color ? `<a:srgbClr val="${color}"/>` : ''}</a:solidFill></spPr></sp>`
const group = (more, kids) => readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/><grpSp><grpSpPr>${xfrm(0, 0, 200, 100, more, '<a:chOff x="1000" y="1000"/><a:chExt cx="400" cy="400"/>')}</grpSpPr>${kids}</grpSp></twoCellAnchor></wsDr>`), readTheme(null))[0]
const kids = sp('FF0000', 1000, 1000, 100, 200) + sp('0000FF', 1300, 1200, 100, 200)
const boxes = (more, inner = kids) => { const { box } = pixels(200, 200, ctx => drawShape(ctx, group(more, inner), 0, 0, 200, 100)); return [box('#ff0000'), box('#0000ff')] }

test('group members are scaled into the box of the group, also when nested', () => {
  assert.deepEqual(boxes(''), [[0, 0, 49, 49], [150, 50, 199, 99]])
  const nested = `<grpSp><grpSpPr>${xfrm(1200, 1000, 200, 400, '', '<a:chOff x="0" y="0"/><a:chExt cx="10" cy="10"/>')}</grpSpPr>${sp('FF0000', 5, 0, 5, 10)}</grpSp>`
  assert.deepEqual(boxes('', nested)[0], [150, 0, 199, 99])
})
test('flipped and turned groups', () => {
  assert.deepEqual(boxes('flipH="1"'), [[150, 0, 199, 49], [0, 50, 49, 99]])
  assert.deepEqual(boxes('flipH="1" flipV="1"'), [[150, 50, 199, 99], [0, 0, 49, 49]])
  assert.deepEqual(boxes('rot="10800000"'), [[150, 50, 199, 99], [0, 0, 49, 49]])
})
test('hidden groups are left out, and members can take the fill of the group', () => {
  const read = inner => readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/><grpSp>${inner}</grpSp></twoCellAnchor></wsDr>`), readTheme(null))
  assert.equal(read('<nvGrpSpPr><cNvPr hidden="1"/></nvGrpSpPr>').length, 0)
  assert.equal(read('<grpSpPr><solidFill><srgbClr val="00FF00"/></solidFill></grpSpPr><sp><spPr><grpFill/></spPr></sp>')[0].kids[0].fill, '#00ff00')
})

// ---- Charts ----

const cache = (tag, values, code = 'General') => `<${tag}><numRef><f>S!A1</f><numCache><formatCode>${code}</formatCode><ptCount val="${values.length}"/>${values.map((v, i) => v === null ? '' : `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numCache></numRef></${tag}>`
const solid = color => `<spPr><solidFill><srgbClr val="${color}"/></solidFill></spPr>`
const ser = (i, color, values, more = '') => `<ser><idx val="${i}"/><order val="${i}"/>${solid(color)}${more}${cache('val', values)}</ser>`
const axes = (more = '') => `<axId val="1"/><axId val="2"/>|<catAx><axId val="1"/><axPos val="b"/><delete val="1"/><crossAx val="2"/></catAx><valAx><axId val="2"/><axPos val="l"/><scaling><min val="0"/><max val="10"/></scaling><delete val="1"/><crossAx val="1"/><crossBetween val="between"/>${more}</valAx>`
/** A chart whose plot fills x 0..200, y 0..100, so that values can be checked as pixels. */
const chart = (type, body, ax = axes()) => {
  const [ids, defs = ''] = ax.split('|'), theme = Object.assign(readTheme(null), { excel2007: true }), warnings = []
  const root = parseXml(`<chartSpace><spPr><noFill/><ln><noFill/></ln></spPr><chart><autoTitleDeleted val="1"/><plotArea><layout><manualLayout><layoutTarget val="inner"/><x val="0"/><y val="0"/><w val="1"/><h val="1"/></manualLayout></layout><${type}>${body}${ids}</${type}>${defs}</plotArea></chart></chartSpace>`)
  const model = readChart(root, theme, () => null, m => warnings.push(m))
  return { model, warnings, ...pixels(200, 100, ctx => model && drawChart(ctx, model, 200, 100)) }
}
const near = (got, want, slack = 1) => got.forEach((v, i) => assert.ok(Math.abs(v - want[i]) <= slack, `${got} is not near ${want}`))

test('columns: position, height, stacking and direction', () => {
  const clustered = chart('barChart', '<barDir val="col"/><grouping val="clustered"/>' + ser(0, 'FF0000', [5, 10]) + ser(1, '0000FF', [2, 4]) + '<gapWidth val="100"/>')
  near(clustered.box('#ff0000'), [17, 0, 150, 99]); near(clustered.box('#0000ff'), [50, 60, 183, 99])
  const stacked = chart('barChart', '<barDir val="col"/><grouping val="stacked"/>' + ser(0, 'FF0000', [5]) + ser(1, '0000FF', [2]) + '<gapWidth val="0"/><overlap val="100"/>')
  near(stacked.box('#ff0000'), [0, 50, 199, 99]); near(stacked.box('#0000ff'), [0, 30, 199, 49])
  const bars = chart('barChart', '<barDir val="bar"/><grouping val="clustered"/>' + ser(0, 'FF0000', [5]) + '<gapWidth val="0"/>', axes().replace('axPos val="b"', 'axPos val="l"').replace('<axId val="2"/><axPos val="l"/>', '<axId val="2"/><axPos val="b"/>'))
  near(bars.box('#ff0000'), [0, 0, 99, 99])
})
test('lines break at gaps, areas reach the axis, pies share the circle', () => {
  const line = `<spPr><ln w="38100"><solidFill><srgbClr val="FF0000"/></solidFill></ln></spPr>`
  const lines = chart('lineChart', `<grouping val="standard"/><ser><idx val="0"/>${line}${cache('val', [5, 5, null, 5])}</ser>`)
  assert.deepEqual([lines.at(50, 50), lines.at(125, 50)], ['#ff0000', '#ffffff'])
  near(chart('areaChart', '<grouping val="standard"/>' + ser(0, 'FF0000', [5, 5])).box('#ff0000'), [50, 50, 150, 99])
  const pie = chart('pieChart', `<varyColors val="1"/><ser><idx val="0"/><dPt><idx val="0"/>${solid('FF0000')}</dPt><dPt><idx val="1"/>${solid('0000FF')}</dPt>${cache('val', [1, 1])}</ser>`, '')
  assert.deepEqual([pie.at(120, 50), pie.at(80, 50)], ['#ff0000', '#0000ff'])
})
test('scatter charts place points by both values', () => {
  const marker = `<marker><symbol val="square"/><size val="6"/>${solid('FF0000').replace('</spPr>', '<ln><noFill/></ln></spPr>')}</marker>`
  const { box } = chart('scatterChart', `<scatterStyle val="lineMarker"/><ser><idx val="0"/><spPr><ln><noFill/></ln></spPr>${marker}${cache('xVal', [5])}${cache('yVal', [5])}</ser>`,
    axes().replace('<catAx>', '<valAx>').replace('</catAx>', '<scaling><min val="0"/><max val="10"/></scaling></valAx>'))
  near(box('#ff0000'), [96, 46, 103, 53])
})
test('files without cached values are read from the cells; unknown charts are reported', () => {
  const root = parseXml('<c><chart><plotArea><barChart><ser><val><numRef><f>S!$B$2:$B$3</f></numRef></val></ser></barChart></plotArea></chart></c>')
  assert.deepEqual(uncached(root), ['S!$B$2:$B$3'])
  assert.deepEqual(readChart(root, readTheme(null), () => ({ values: [3, 4], codes: ['0', '0'] }), () => {}).groups[0].series[0].values, [3, 4])
  const { model, warnings } = chart('unknownChart', '')
  assert.equal(model, null)
  assert.match(warnings[0], /unknownChart/)
})
