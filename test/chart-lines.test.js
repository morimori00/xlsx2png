import test from 'node:test'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { createCanvas } from '@napi-rs/canvas'
import { drawChart, readChart } from '../src/chart.js'
import { readTheme } from '../src/drawing.js'
import { sheetToPng } from '../src/index.js'
import { parseXml } from '../src/xml.js'

const GREEN = '<spPr><ln w="9525"><solidFill><srgbClr val="00FF00"/></solidFill></ln></spPr>'
const DROP = `<dropLines>${GREEN}</dropLines>`, SERIES = `<serLines>${GREEN}</serLines>`

/** A 400 x 300 chart whose plot fills x 100..300, y 50..250, values 0..100: 2 px each. Returns a test for a green pixel near a point. */
function draw({ type = 'line', grouping = 'standard', lines = '', series = [[50, 80]], dir = 'col', min = 0, axis = '', orientation = 'minMax' }) {
  const off = '<delete val="0"/><spPr><ln><noFill/></ln></spPr><tickLblPos val="none"/>', lying = dir === 'bar', bar = type === 'bar'
  const body = series.map((values, k) => `<ser><idx val="${k}"/><order val="${k}"/><spPr>${type === 'line' ? '<ln><noFill/></ln>' : '<solidFill><srgbClr val="0000FF"/></solidFill>'}</spPr><marker><symbol val="none"/></marker>
    <val><numRef><numCache><formatCode>General</formatCode><ptCount val="${values.length}"/>${values.map((v, i) => v === null ? '' : `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numCache></numRef></val></ser>`).join('')
  const root = parseXml(`<chartSpace><spPr><noFill/><ln><noFill/></ln></spPr><chart><autoTitleDeleted val="1"/><plotArea><layout><manualLayout><layoutTarget val="inner"/><x val="0.25"/><y val="${50 / 300}"/><w val="0.5"/><h val="${200 / 300}"/></manualLayout></layout>
    <${type}Chart>${bar ? `<barDir val="${dir}"/>` : ''}<grouping val="${grouping}"/>${body}${bar ? '<gapWidth val="100"/><overlap val="100"/>' : ''}${lines}<axId val="1"/><axId val="2"/></${type}Chart>
    <catAx><axId val="1"/><scaling><orientation val="minMax"/></scaling>${off}<axPos val="${lying ? 'l' : 'b'}"/><crossAx val="2"/>${axis}</catAx>
    <valAx><axId val="2"/><scaling><orientation val="${orientation}"/><min val="${min}"/><max val="${min + 100}"/></scaling>${off}<axPos val="${lying ? 'b' : 'l'}"/><crossAx val="1"/><crossBetween val="between"/></valAx></plotArea><dispBlanksAs val="gap"/></chart></chartSpace>`)
  const ctx = createCanvas(400, 300).getContext('2d')
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, 400, 300)
  drawChart(ctx, readChart(root, readTheme(null), () => null, () => {}), 400, 300)
  const { data } = ctx.getImageData(0, 0, 400, 300)
  return (x, y) => [-1, 0, 1].some(dx => [-1, 0, 1].some(dy => { const p = ((y + dy) * 400 + x + dx) * 4; return data[p + 1] > data[p] + 60 && data[p + 1] > data[p + 2] + 60 }))
}
/** First and last green row of a column. */
const reach = (green, x) => { const rows = Array.from({ length: 298 }, (_, y) => y + 1).filter(y => green(x, y)); return rows.length ? [rows[0], rows.at(-1)] : null }
const near = (found, want) => assert.ok(found && found.every((v, i) => Math.abs(v - want[i]) <= 2), `${found} instead of ${want}`)

test('drop lines run from the highest value of a category to the axis', () => {
  const green = draw({ lines: DROP, series: [[50, 20], [30, 80]] })
  near(reach(green, 150), [150, 250])
  near(reach(green, 250), [90, 250])
  assert.equal(reach(green, 200), null)
})

test('without the elements nothing is drawn', () => {
  assert.equal(reach(draw({}), 150), null)
  assert.equal(reach(draw({ type: 'bar', grouping: 'stacked' }), 200), null)
})

test('drop lines of areas lie on top of them, and start at the top of a stack', () => {
  const green = draw({ type: 'area', grouping: 'stacked', lines: DROP, series: [[50, 20], [30, 40]] })
  near(reach(green, 150), [90, 250])
  near(reach(green, 250), [130, 250])
})

test('drop lines end at the category axis, wherever it crosses', () => {
  near(reach(draw({ lines: DROP, min: -50, series: [[25, -25]] }), 150), [100, 150])
  near(reach(draw({ lines: DROP, min: -50, series: [[25, -25]] }), 250), [150, 200])
  near(reach(draw({ lines: DROP, axis: '<crosses val="max"/>' }), 150), [50, 150])
  near(reach(draw({ lines: DROP, orientation: 'maxMin' }), 150), [50, 150])
})

test('an empty category has no drop line', () => {
  const green = draw({ lines: DROP, series: [[null, 80]] })
  assert.equal(reach(green, 150), null)
  near(reach(green, 250), [90, 250])
})

test('series lines connect the parts of stacked columns', () => {
  const green = draw({ type: 'bar', grouping: 'stacked', lines: SERIES, series: [[20, 40], [30, 50]] })
  // Columns fill x 125..175 and 225..275; halfway between them the lines are halfway too.
  for (const y of [190, 110]) assert.ok(green(200, y))
  assert.ok(green(177, 210) && green(223, 171) && green(177, 149) && green(223, 71))
  assert.ok(!green(150, 210) && !green(110, 210) && !green(290, 170))
})

test('series lines follow bars that lie down, and 100% stacks', () => {
  const green = draw({ type: 'bar', dir: 'bar', grouping: 'stacked', lines: SERIES, series: [[20, 40]] })
  assert.ok(green(160, 150))
  const shares = draw({ type: 'bar', grouping: 'percentStacked', lines: SERIES, min: 0, series: [[1, 1], [1, 1]] })
  assert.ok(shares(200, 249)) // 50% is 0.5 on an axis up to 100
})

test('series lines skip empty cells and clustered columns', () => {
  assert.equal(reach(draw({ type: 'bar', grouping: 'stacked', lines: SERIES, series: [[20, null]] }), 200), null)
  assert.equal(reach(draw({ type: 'bar', grouping: 'clustered', lines: SERIES, series: [[20, 40]] }), 200), null)
})

test('the sample workbook is drawn', async () => {
  const png = await sheetToPng(readFileSync(new URL('./samples/chart-lines.xlsx', import.meta.url)), { scale: 1 })
  assert.deepEqual([...png.subarray(1, 4)], [0x50, 0x4e, 0x47])
})
