import test from 'node:test'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { createCanvas } from '@napi-rs/canvas'
import { drawChart, readChart } from '../src/chart.js'
import { readTheme } from '../src/drawing.js'
import { sheetToPng } from '../src/index.js'
import { parseXml } from '../src/xml.js'

const line = (color, dash = '') => `<spPr><ln w="9525"><solidFill><srgbClr val="${color}"/></solidFill>${dash}</ln></spPr>`
const MINOR = `<minorGridlines>${line('00FF00')}</minorGridlines>`, MAJOR = `<majorGridlines>${line('FF0000')}</majorGridlines>`

/**
 * A 400 x 300 chart whose plot fills x 100..300, y 20..120, with a value axis from 0 to 100 and a major unit of 50.
 * Returns where the green lines cross the plot, as values of the axis.
 */
function minors({ grid = MINOR, unit = '', dir = 'col', scaling = '<min val="0"/><max val="100"/>', orientation = 'minMax', type = 'bar' } = {}) {
  const off = '<delete val="0"/><spPr><ln><noFill/></ln></spPr><tickLblPos val="none"/>', lying = dir === 'bar'
  const cache = (tag, values) => `<${tag}><numRef><numCache><formatCode>General</formatCode><ptCount val="2"/>${values.map((v, i) => `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numCache></numRef></${tag}>`
  const plot = type === 'bar'
    ? `<barChart><barDir val="${dir}"/><grouping val="clustered"/><ser><idx val="0"/><order val="0"/><spPr><solidFill><srgbClr val="0000FF"/></solidFill></spPr>${cache('val', [1, 2])}</ser><axId val="1"/><axId val="2"/></barChart>
      <catAx><axId val="1"/><scaling><orientation val="minMax"/></scaling>${off}<axPos val="${lying ? 'l' : 'b'}"/><crossAx val="2"/></catAx>`
    : `<scatterChart><scatterStyle val="lineMarker"/><ser><idx val="0"/><order val="0"/><spPr><ln><noFill/></ln></spPr><marker><symbol val="none"/></marker>${cache('xVal', [1, 2])}${cache('yVal', [1, 2])}</ser><axId val="1"/><axId val="2"/></scatterChart>
      <valAx><axId val="1"/><scaling><orientation val="minMax"/><min val="0"/><max val="4"/></scaling>${off}<axPos val="b"/><crossAx val="2"/><majorUnit val="2"/></valAx>`
  const root = parseXml(`<chartSpace><spPr><noFill/><ln><noFill/></ln></spPr><chart><autoTitleDeleted val="1"/><plotArea><layout><manualLayout><layoutTarget val="inner"/><x val="0.25"/><y val="${20 / 300}"/><w val="0.5"/><h val="${100 / 300}"/></manualLayout></layout>
    ${plot}<valAx><axId val="2"/><scaling><orientation val="${orientation}"/>${scaling}</scaling>${off}<axPos val="${lying ? 'b' : 'l'}"/>${grid}<crossAx val="1"/><majorUnit val="50"/>${unit}</valAx></plotArea></chart></chartSpace>`)
  const model = readChart(root, readTheme(null), () => null, () => {}), ctx = createCanvas(400, 300).getContext('2d')
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, 400, 300)
  drawChart(ctx, model, 400, 300)
  // Along a line through the plot, away from the bars: up its right side, or along its top when the bars lie down.
  // A line one pixel wide on a pixel boundary colours the pixels on both of its sides.
  const { data } = ctx.getImageData(0, 0, 400, 300), found = []
  const green = (x, y) => { const p = (y * 400 + x) * 4; return data[p + 1] > data[p] + 60 && data[p + 1] > data[p + 2] + 60 }
  for (let i = 0; i <= 100; i++) {
    const [x, y] = lying ? [100 + i * 2, 30] : [290, 120 - i]
    if (green(x, y) && (lying ? green(x - 1, y) : green(x, y - 1))) found.push(i)
  }
  return found
}

test('minor gridlines are drawn every fifth of the major unit', () => {
  assert.deepEqual(minors(), [0, 10, 20, 30, 40, 50, 60, 70, 80, 90, 100])
})

test('without the element there are none', () => {
  assert.deepEqual(minors({ grid: '' }), [])
  assert.deepEqual(minors({ grid: MAJOR }), [])
})

test('the minor unit of the file is used', () => {
  assert.deepEqual(minors({ unit: '<minorUnit val="25"/>' }), [0, 25, 50, 75, 100])
  assert.deepEqual(minors({ unit: '<minorUnit val="40"/>' }), [0, 40, 80]) // counted from the minimum
})

test('major gridlines lie on top of the minor ones', () => {
  assert.deepEqual(minors({ grid: MAJOR + MINOR }), [10, 20, 30, 40, 60, 70, 80, 90])
})

test('they stand upright for bars that lie down, and follow a reversed axis', () => {
  assert.deepEqual(minors({ dir: 'bar', unit: '<minorUnit val="25"/>' }), [0, 25, 50, 75, 100])
  assert.deepEqual(minors({ unit: '<minorUnit val="40"/>', orientation: 'maxMin' }), [20, 60, 100])
})

test('the value axis of a scatter chart has them', () => {
  assert.deepEqual(minors({ type: 'scatter', unit: '<minorUnit val="25"/>' }), [0, 25, 50, 75, 100])
})

test('a minor unit that would give too many lines is not followed', () => {
  assert.deepEqual(minors({ unit: '<minorUnit val="1e-9"/>' }), [0, 10, 20, 30, 40, 50, 60, 70, 80, 90, 100])
  assert.deepEqual(minors({ unit: '<minorUnit val="-5"/>' }), [0, 10, 20, 30, 40, 50, 60, 70, 80, 90, 100])
})

test('a logarithmic axis is drawn without them', () => {
  assert.deepEqual(minors({ scaling: '<logBase val="10"/><min val="1"/><max val="100"/>' }), [])
})

test('the sample workbook is drawn', async () => {
  const png = await sheetToPng(readFileSync(new URL('./samples/minor-gridlines.xlsx', import.meta.url)), { scale: 1 })
  assert.deepEqual([...png.subarray(1, 4)], [0x50, 0x4e, 0x47])
})
