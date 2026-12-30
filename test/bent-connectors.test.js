import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { drawShape, readDrawing, readTheme } from '../src/drawing.js'
import { readWorkbook } from '../src/xlsx.js'
import { parseXml } from '../src/xml.js'

/** Draws a red connector of w x h px, 100 px from the corner of the canvas, and tells whether a point given in fractions of its box is red. */
const draw = (kind, { w = 200, h = 100, adjust = [], xfrm = '', ln = '', width = 3, group = '' } = {}) => {
  const guides = adjust.map((value, i) => `<gd name="adj${i + 1}" fmla="val ${value}"/>`).join('')
  const box = '<off x="0" y="0"/><ext cx="100" cy="100"/>'
  const line = `<cxnSp><spPr><xfrm ${xfrm}>${box}</xfrm><prstGeom prst="${kind}"><avLst>${guides}</avLst></prstGeom>
    <ln w="${width * 9525}"><solidFill><srgbClr val="FF0000"/></solidFill>${ln}</ln></spPr></cxnSp>`
  const node = group ? `<grpSp><grpSpPr><xfrm ${group}>${box}<chOff x="0" y="0"/><chExt cx="100" cy="100"/></xfrm></grpSpPr>${line}</grpSp>` : line
  const [shape] = readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/>${node}</twoCellAnchor></wsDr>`), readTheme(null))
  const canvas = createCanvas(w + 200, h + 200), ctx = canvas.getContext('2d')
  drawShape(ctx, shape, 100, 100, w, h)
  const { data } = ctx.getImageData(0, 0, canvas.width, canvas.height)
  return (x, y) => data[(Math.floor(100 + y * h) * canvas.width + Math.floor(100 + x * w)) * 4 + 3] > 128
}
const check = (kind, on, off, options) => {
  const red = draw(kind, options)
  for (const p of on) assert.ok(red(...p), `${kind}: ${p} is on the line`)
  for (const p of off) assert.ok(!red(...p), `${kind}: ${p} is not on the line`)
}
const TAIL = '<tailEnd type="triangle"/>', HEAD = '<headEnd type="triangle"/>'

test('bent connectors turn at their adjustments', () => {
  check('bentConnector2', [[0.5, 0], [1, 0.5]], [[0.5, 0.5], [0, 0.5]])
  check('bentConnector3', [[0.25, 0], [0.5, 0.5], [0.75, 1]], [[0.75, 0], [0.25, 0.25]])
  check('bentConnector3', [[0.1, 0], [0.2, 0.5], [0.5, 1]], [[0.5, 0.5]], { adjust: [20000] })
  check('bentConnector3', [[-0.1, 0], [-0.2, 0.5]], [[0.5, 0.5]], { adjust: [-20000] })
  check('bentConnector4', [[0.2, 0], [0.25, 0.5], [0.6, 0.7], [1, 0.85]], [[0.5, 0.5], [1, 0.5]], { adjust: [25000, 70000] })
  check('bentConnector5', [[0.3, 0.2], [0.5, 0.5], [0.7, 0.8], [0.9, 1]], [[0.5, 0.2], [0.3, 0.8]], { adjust: [30000, 50000, 70000] })
})

test('curved connectors are curves', () => {
  check('curvedConnector2', [[0, 0], [0.6875, 0.3125], [1, 0.99]], [[0.5, 0.5], [0.98, 0.02]])
  check('curvedConnector3', [[0.5, 0.5], [0.34375, 0.15625], [0.65625, 0.84375]], [[0.25, 0.25], [0.48, 0.02]])
  check('curvedConnector3', [[0.2, 0.5]], [[0.5, 0.5]], { adjust: [20000] })
  check('curvedConnector4', [[0.25, 0.35], [0.625, 0.7]], [[0.5, 0.5]], { adjust: [25000, 70000] })
  check('curvedConnector5', [[0.3, 0.25], [0.5, 0.5], [0.7, 0.75]], [[0.25, 0.5]], { adjust: [30000, 50000, 70000] })
})

test('flips, also of a group, and rotation turn the course', () => {
  check('bentConnector2', [[0.5, 0], [0, 0.5]], [[1, 0.5]], { xfrm: 'flipH="1"' })
  check('bentConnector2', [[0.5, 1], [1, 0.5]], [[0.5, 0]], { xfrm: 'flipV="1"' })
  check('bentConnector3', [[0.8, 0.5], [0.5, 1]], [[0.2, 0.5]], { adjust: [20000], group: 'flipH="1"' })
  check('bentConnector3', [[1, 0.1], [0.5, 0.2], [0, 0.6]], [[0.5, 0.5]], { adjust: [20000], xfrm: 'rot="5400000"' })
  check('bentConnector3', [[0, 0.1], [0.5, 0.2], [1, 0.6]], [[0.5, 0.5]], { adjust: [20000], xfrm: 'rot="16200000" flipH="1"' })
})

test('arrowheads point along the piece they end', () => {
  // 9 px long and wide: 7 px behind the tip it is 3.5 px wide to each side, the line only 1.5 px.
  check('bentConnector2', [[1.01, 0.93], [0.985, 0.93]], [[0.965, 0.98]], { ln: TAIL })
  check('bentConnector3', [[0.965, 0.975], [0.965, 1.025], [0.035, 0.025]], [[0.985, 0.93]], { ln: HEAD + TAIL })
  // The last piece has no length: the one before it counts.
  check('bentConnector3', [[1.01, 0.93], [0.985, 0.93]], [[0.965, 1.02], [1, 1.01]], { ln: TAIL, adjust: [100000] })
  // The last piece is shorter than the arrowhead, which then comes around the corner, as in Excel for Mac 16.94.
  check('bentConnector3', [[0.985, 0.92], [0.97, 0.5]], [[0.95, 1.04], [0.95, 0.97]], { ln: TAIL, adjust: [97000], width: 4 })
  // Turned with the curve, which comes from the upper left.
  const curve = draw('curvedConnector2', { w: 40, h: 40, ln: TAIL })
  assert.ok(curve(0.88, 0.81) && !curve(1.08, 0.78))
})

test('dashes go on around the corners', () => {
  const red = draw('bentConnector2', { ln: '<prstDash val="dash"/>' }), row = [], column = []
  for (let x = 0; x < 190; x++) row.push(red(x / 200, 0))
  for (let y = 5; y < 95; y++) column.push(red(1, y / 100))
  for (const run of [row, column]) assert.ok(run.includes(true) && run.includes(false))
})

test('bad adjustments, sizes and names do no harm', () => {
  for (const kind of ['bentConnector3', 'bentConnector5', 'curvedConnector3', 'curvedConnector5']) {
    for (const value of [-1e9, 1e9, '9'.repeat(400), 'x']) draw(kind, { adjust: [value, value, value], ln: HEAD + TAIL + '<prstDash val="sysDot"/>' })
    for (const [w, h] of [[0, 50], [50, 0], [0, 0], [2, 1]]) draw(kind, { w, h, ln: HEAD + TAIL })
  }
  check('bentConnector3', [[0.5, 0.5]], [[0.25, 0.25]], { adjust: ['x'] })
  for (const kind of ['bentConnector9', 'straightConnector1', 'triangle', '__proto__']) check(kind, [[0.25, 0.25], [0.75, 0.75]], [[0.75, 0]])
})

test('reads the connectors of a workbook', async () => {
  const { shapes } = await (await readWorkbook(await readFile(new URL('samples/bent-connectors.xlsx', import.meta.url)))).sheet(0)
  assert.equal(shapes.filter(s => s.kind === 'line').length, 35)
  assert.deepEqual(shapes.find(s => s.preset === 'curvedConnector4').adjust, { adj1: 25000, adj2: 70000 })
})
