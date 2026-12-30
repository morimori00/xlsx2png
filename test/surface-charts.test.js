import test from 'node:test'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { createCanvas } from '@napi-rs/canvas'
import { drawChart, readChart } from '../src/chart.js'
import { readTheme } from '../src/drawing.js'
import { sheetToPng } from '../src/index.js'
import { parseXml } from '../src/xml.js'

const cache = (tag, values) => `<${tag}><numRef><f>S!A1</f><numCache><ptCount val="${values.length}"/>${values.map((v, i) => v === null ? '' : `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numCache></numRef></${tag}>`
const COLORS = ['FF0000', '00FF00', '0000FF', 'FFFF00']
const bands = (more = '<sp3d prstMaterial="flat"/>') => `<bandFmts>${COLORS.map((c, i) => `<bandFmt><idx val="${i}"/><spPr><solidFill><srgbClr val="${c}"/></solidFill>${more}</spPr></bandFmt>`).join('')}</bandFmts>`
const inner = '<layout><manualLayout><layoutTarget val="inner"/><x val="0"/><y val="0"/><w val="1"/><h val="1"/></manualLayout></layout>'
/** A surface chart without any text; its value axis runs from 0 to 40 in steps of 10. */
function chart(rows, { type = 'surfaceChart', format = bands(), view = '', legend = '', layout = inner, axis = '<scaling><min val="0"/><max val="40"/></scaling><majorUnit val="10"/>', w = 200, h = 100, series = r => cache('val', r) } = {}) {
  const ax = (name, id, more = '') => `<${name}><axId val="${id}"/><delete val="1"/>${more}</${name}>`
  const root = parseXml(`<chartSpace><spPr><noFill/><ln><noFill/></ln></spPr><chart><autoTitleDeleted val="1"/>${view}<plotArea>${layout}<${type}>${rows.map((r, i) => `<ser><idx val="${i}"/><order val="${i}"/>${series(r)}</ser>`).join('')}${format}<axId val="1"/><axId val="2"/><axId val="3"/></${type}>${ax('catAx', 1)}${ax('valAx', 2, axis)}${ax('serAx', 3)}</plotArea>${legend}</chart></chartSpace>`)
  const warnings = [], model = readChart(root, Object.assign(readTheme(null), { excel2007: true }), () => null, m => warnings.push(m)), canvas = createCanvas(w, h), ctx = canvas.getContext('2d'), texts = []
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, w, h)
  const write = ctx.fillText.bind(ctx)
  ctx.fillText = (t, ...at) => { texts.push(t); write(t, ...at) }
  drawChart(ctx, model, w, h)
  const { data } = ctx.getImageData(0, 0, w, h)
  return { warnings, model, texts, at: (x, y) => '#' + [...data.subarray((y * w + x) * 4, (y * w + x) * 4 + 3)].map(v => v.toString(16).padStart(2, '0')).join('') }
}

test('a contour chart shows the bands between major units from above, with the first series at the bottom', () => {
  // 4 categories x 2 series fill 200 x 100: the value rises from 0 at the left to 40 at the right.
  const { at, warnings } = chart([[0, 10, 20, 40], [0, 10, 20, 40]])
  assert.deepEqual(warnings, [])
  assert.deepEqual([at(40, 20), at(100, 20), at(150, 20), at(185, 20)], ['#ff0000', '#00ff00', '#0000ff', '#ffff00'])
  const rising = chart([[5, 5, 5, 5], [35, 35, 35, 35]])
  assert.deepEqual([rising.at(100, 95), rising.at(100, 5)], ['#ff0000', '#ffff00'])
})
test('a cell is folded along its higher diagonal, and a level belongs to the band above it', () => {
  // Corners 0, 10 / 10, 0: the fold joins the two corners of 10, so all of the middle is near 10.
  const saddle = chart([[0, 15], [15, 0]], { w: 100 })
  assert.deepEqual([saddle.at(50, 50), saddle.at(20, 20), saddle.at(80, 80), saddle.at(10, 90), saddle.at(90, 10)], ['#00ff00', '#00ff00', '#00ff00', '#ff0000', '#ff0000'])
  assert.equal(chart([[10, 10], [10, 10]], { w: 100 }).at(50, 50), '#00ff00')
  assert.equal(chart([[40, 40], [40, 40]], { w: 100 }).at(50, 50), '#ffff00')
})
test('sides that face the upper right are lit, unless the material is flat', () => {
  const lit = rows => parseInt(chart(rows, { format: bands(''), w: 100 }).at(50, 50).slice(1, 3), 16)
  assert.ok(lit([[9, 5], [5, 1]]) > lit([[5, 5], [5, 5]]))
  assert.ok(lit([[5, 5], [5, 5]]) > lit([[1, 5], [5, 9]]))
})
test('a wireframe has coloured lines and no areas', () => {
  const { at } = chart([[0, 20], [0, 20]], { w: 101, h: 101, format: '<wireframe val="1"/>' + bands('<ln w="28575"><solidFill><srgbClr val="FF00FF"/></solidFill></ln>') })
  assert.deepEqual([at(25, 50), at(75, 30), at(50, 50)], ['#ffffff', '#ffffff', '#ff00ff'])
})
test('the legend lists the bands, the highest one first beside the chart and last below it', () => {
  const legend = side => `<legend><legendPos val="${side}"/></legend>`, names = ['0-10', '10-20', '20-30', '30-40']
  assert.deepEqual(chart([[0, 40], [0, 40]], { legend: legend('b'), w: 400 }).texts, names)
  assert.deepEqual(chart([[0, 40], [0, 40]], { legend: legend('r'), w: 400 }).texts, names.toReversed())
  // The automatic axis has no free room beyond the data.
  assert.equal(chart([[0, 245], [100, 50]], { legend: legend('b'), axis: '', w: 400, h: 200 }).texts.at(-1), '200-250')
})
test('a 3-D surface: near faces cover far ones', () => {
  const options = { type: 'surface3DChart', w: 200, h: 200, view: '<view3D><rotX val="0"/><rotY val="0"/><rAngAx val="0"/><perspective val="0"/></view3D>' }
  const front = chart([[35, 35], [5, 5]], options), back = chart([[5, 5], [35, 35]], options)
  assert.deepEqual(front.warnings, [])
  // Seen level from the front, both show the same slope; the colours stay in their heights.
  for (const c of [front, back]) assert.ok([...Array(200).keys()].some(y => c.at(100, y) === '#ffff00') && [...Array(200).keys()].some(y => c.at(100, y) === '#ff0000'))
  const wall = (near, far) => { const c = chart([near, far, [0, 0]], { ...options, view: '<view3D><rotX val="20"/><rotY val="0"/><rAngAx val="1"/></view3D>' }); return [...Array(200).keys()].filter(y => c.at(100, y) === '#0000ff').length }
  assert.ok(wall([0, 0], [30, 30]) > wall([40, 40], [25, 25]))
})
test('bad and huge input ends in a picture', { timeout: 30000 }, () => {
  chart([])
  chart([[1]]); chart([[1, 2, 3]]); chart([[], []]); chart([[null, null], [null, 1]])
  for (const type of ['surfaceChart', 'surface3DChart']) {
    chart([[1, 2], [3, 'x']], { type, axis: '<scaling><min val="5"/><max val="-5"/></scaling><majorUnit val="-1"/>', format: '<bandFmts><bandFmt/><bandFmt><idx val="x"/></bandFmt></bandFmts>', legend: '<legend/>' })
    chart([[1, 1e300], [-1e300, 3]], { type, axis: '', layout: '', view: '<view3D><rotX val="999"/><hPercent val="x"/><rotY val="-1e9"/><depthPercent val="0"/><rAngAx val="0"/><perspective val="1e9"/></view3D>' })
    chart([[0, 999], [999, 0], [0, 999]], { type, axis: '<scaling><min val="0"/><max val="999"/></scaling><majorUnit val="1"/>' })
  }
  const row = Array.from({ length: 5000 }, (_, i) => i % 40)
  chart(Array(200).fill(row), { type: 'surface3DChart' })
})
test('the sample is drawn', async () => {
  const png = await sheetToPng(readFileSync(new URL('samples/surface-charts.xlsx', import.meta.url)))
  assert.ok(png.length > 20000)
})
