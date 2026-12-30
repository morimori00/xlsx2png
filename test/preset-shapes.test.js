import test from 'node:test'
import assert from 'node:assert/strict'
import { readdir, readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { allShapes, drawShape, readDrawing, readTheme } from '../src/drawing.js'
import presets from '../src/presets.js'
import { readWorkbook } from '../src/xlsx.js'
import { parseXml } from '../src/xml.js'

/** Draws a red shape of w x h px, 100 px from the corner of the canvas, and tells whether a point given in fractions of the shape is red. */
const draw = (kind, { w = 200, h = 100, adjust = {}, flip = '', text = '', size = 10 } = {}) => {
  const guides = Object.entries(adjust).map(([name, value]) => `<gd name="${name}" fmla="val ${value}"/>`).join('')
  const body = text && `<txBody><bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><p><pPr algn="ctr"/><r><rPr sz="${size * 100}"><solidFill><srgbClr val="0000FF"/></solidFill></rPr><t>${text}</t></r></p></txBody>`
  const [shape] = readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/><sp><spPr><xfrm ${flip}/><prstGeom prst="${kind}"><avLst>${guides}</avLst></prstGeom>
    <solidFill><srgbClr val="FF0000"/></solidFill></spPr>${body}</sp></twoCellAnchor></wsDr>`), readTheme(null))
  const canvas = createCanvas(w + 200, h + 200), ctx = canvas.getContext('2d')
  drawShape(ctx, shape, 100, 100, w, h)
  const { data } = ctx.getImageData(0, 0, canvas.width, canvas.height)
  const pixel = (x, y) => data.subarray((y * canvas.width + x) * 4, (y * canvas.width + x) * 4 + 4)
  const red = (x, y) => { const [r, , , a] = pixel(Math.floor(100 + x * w), Math.floor(100 + y * h)); return r > 128 && a > 128 }
  const blue = []
  for (let y = 0; y < canvas.height; y++) for (let x = 0; x < canvas.width; x++) if (pixel(x, y)[2] > 200) blue.push([x, y])
  /** Middle of the blue text, in fractions of the shape. */
  const middle = () => {
    const xs = blue.map(p => p[0]), ys = blue.map(p => p[1])
    return [((Math.min(...xs) + Math.max(...xs)) / 2 - 100) / w, ((Math.min(...ys) + Math.max(...ys)) / 2 - 100) / h]
  }
  return { red, blue, middle }
}
const check = (kind, inside, outside, options) => {
  const { red } = draw(kind, options)
  for (const p of inside) assert.ok(red(...p), `${kind}: ${p} is inside`)
  for (const p of outside) assert.ok(!red(...p), `${kind}: ${p} is outside`)
}

test('triangles, diamonds and other polygons', () => {
  check('triangle', [[0.5, 0.1], [0.1, 0.95]], [[0.1, 0.1], [0.9, 0.1]])
  check('triangle', [[0.02, 0.1]], [[0.5, 0.1]], { adjust: { adj: 0 } })
  check('rtTriangle', [[0.05, 0.2], [0.8, 0.95]], [[0.8, 0.2]])
  for (const kind of ['diamond', 'flowChartDecision']) check(kind, [[0.5, 0.05], [0.05, 0.5]], [[0.2, 0.2], [0.8, 0.8]])
  check('parallelogram', [[0.15, 0.1], [0.05, 0.9]], [[0.05, 0.1], [0.95, 0.9]])
  check('trapezoid', [[0.15, 0.1], [0.05, 0.9]], [[0.05, 0.1], [0.95, 0.1]])
  check('hexagon', [[0.15, 0.1], [0.02, 0.5]], [[0.05, 0.1], [0.95, 0.9]])
})

test('block arrows, whose head is measured by the shorter side', () => {
  check('rightArrow', [[0.05, 0.5], [0.77, 0.1], [0.97, 0.5]], [[0.05, 0.2], [0.72, 0.1], [0.97, 0.2]])
  check('leftArrow', [[0.95, 0.5], [0.23, 0.1]], [[0.95, 0.2], [0.28, 0.1]])
  check('downArrow', [[0.5, 0.05], [0.1, 0.77]], [[0.2, 0.05], [0.1, 0.72]], { w: 100, h: 200 })
  check('upArrow', [[0.5, 0.95], [0.1, 0.23]], [[0.2, 0.95], [0.1, 0.28]], { w: 100, h: 200 })
  check('leftRightArrow', [[0.03, 0.5], [0.97, 0.5], [0.23, 0.1]], [[0.5, 0.2], [0.03, 0.2]])
  check('upDownArrow', [[0.5, 0.03], [0.5, 0.97], [0.1, 0.23]], [[0.2, 0.5], [0.2, 0.03]], { w: 100, h: 200 })
  check('rightArrow', [[0.05, 0.12], [0.855, 0.05]], [[0.82, 0.05]], { adjust: { adj1: 80000, adj2: 30000 } })
  check('homePlate', [[0.02, 0.05], [0.7, 0.05]], [[0.95, 0.1]])
  check('chevron', [[0.02, 0.02], [0.3, 0.5]], [[0.1, 0.5], [0.95, 0.1]])
})

test('flowchart symbols and callouts', () => {
  check('flowChartTerminator', [[0.02, 0.5], [0.17, 0.02], [0.98, 0.5]], [[0.02, 0.1], [0.98, 0.9]])
  check('flowChartInputOutput', [[0.25, 0.05]], [[0.05, 0.1]])
  check('flowChartPreparation', [[0.02, 0.5]], [[0.05, 0.1]])
  check('flowChartManualInput', [[0.9, 0.1]], [[0.1, 0.1]])
  check('flowChartManualOperation', [[0.02, 0.02]], [[0.05, 0.9]])
  check('flowChartOffpageConnector', [[0.5, 0.95]], [[0.05, 0.95]])
  check('flowChartConnector', [[0.5, 0.05]], [[0.05, 0.05]])
  check('flowChartAlternateProcess', [[0.1, 0.02]], [[0.005, 0.01]])
  check('wedgeRectCallout', [[0.02, 0.02], [0.3, 1.05]], [[0.7, 1.05], [0.3, -0.05]])
  check('wedgeRectCallout', [[1.1, 0.4]], [[0.3, 1.05], [-0.1, 0.5]], { adjust: { adj1: 70000, adj2: 0 } })
})

test('flips turn the outline', () => {
  check('homePlate', [[0.95, 0.1]], [[0.02, 0.1]], { flip: 'flipH="1"' })
  check('triangle', [[0.1, 0.05]], [[0.1, 0.9]], { flip: 'flipV="1"' })
})

test('text goes into the text box of the shape', () => {
  const near = (got, want) => got.forEach((v, i) => assert.ok(Math.abs(v - want[i]) < 0.06, `${got} is not near ${want}`))
  near(draw('triangle', { text: 'HHH' }).middle(), [0.5, 0.75])
  near(draw('homePlate', { text: 'HHH' }).middle(), [0.4375, 0.5])
  near(draw('homePlate', { text: 'HHH', flip: 'flipH="1"' }).middle(), [0.5625, 0.5])
})

// As drawn by Excel for Mac 16.94, see samples/flipped-text.xlsx.
test('a vertical flip turns the text upside down, a horizontal one does not', () => {
  // The bar of an L is at its bottom left: more blue below the middle, and left of it.
  const L = (kind, flip) => { const { blue } = draw(kind, { text: 'L', size: 30, flip }), xs = blue.map(p => p[0]), ys = blue.map(p => p[1])
    const lean = v => Math.sign(v.reduce((a, b) => a + b) / v.length - (Math.min(...v) + Math.max(...v)) / 2)
    return [lean(xs), lean(ys)] }
  for (const kind of ['rect', 'ellipse', 'roundRect', 'triangle']) {
    for (const flip of ['', 'flipH="1"']) assert.deepEqual(L(kind, flip), [-1, 1], `${kind} ${flip}`)
    for (const flip of ['flipV="1"', 'flipH="1" flipV="1"']) assert.deepEqual(L(kind, flip), [1, -1], `${kind} ${flip}`)
  }
  const near = (got, want) => got.forEach((v, i) => assert.ok(Math.abs(v - want[i]) < 0.06, `${got} is not near ${want}`))
  near(draw('rtTriangle', { text: 'HHH', flip: 'flipV="1"' }).middle(), [1 / 3, 0.25])
  near(draw('rtTriangle', { text: 'HHH', flip: 'flipH="1" flipV="1"' }).middle(), [2 / 3, 0.25])
})

test('bad adjustments and sizes do no harm; unknown shapes stay rectangles', () => {
  for (const kind of ['rightArrow', 'chevron', 'wedgeRectCallout', 'hexagon']) {
    for (const value of [-1e9, '9'.repeat(400), 'x']) draw(kind, { adjust: { adj: value, adj1: value, adj2: value } })
    for (const [w, h] of [[0, 50], [50, 0], [0, 0]]) draw(kind, { w, h })
  }
  for (const kind of ['constructor', '__proto__', 'madeUp']) check(kind, [[0.02, 0.02], [0.98, 0.98]], [])
})

test('reads the shapes of a workbook', async () => {
  const { shapes } = await (await readWorkbook(await readFile(new URL('samples/preset-shapes.xlsx', import.meta.url)))).sheet(0)
  assert.equal(shapes.length, 30)
  assert.deepEqual(shapes.find(s => s.adjust.adj1 === 80000).adjust, { adj1: 80000, adj2: 30000 })
})

// Excel takes a workbook for damaged if a shape has only some of its adjustments.
test('shapes in the samples have all of their adjustments, or none', async () => {
  const folder = new URL('samples/', import.meta.url)
  for (const file of (await readdir(folder)).filter(f => f.endsWith('.xlsx'))) {
    for (const { kind, adjust } of allShapes((await (await readWorkbook(await readFile(new URL(file, folder)))).sheet(0)).shapes)) {
      const names = presets.split('\n').find(line => line.startsWith(kind + '|'))?.split('|')[1].split(',').map(a => a.split(' ')[0])
      if (names && Object.keys(adjust).length) assert.deepEqual(Object.keys(adjust), names, `${file}: ${kind}`)
    }
  }
})
