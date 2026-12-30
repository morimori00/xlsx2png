import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { drawShape, readDrawing, readTheme } from '../src/drawing.js'
import { outline } from '../src/outline.js'
import presets from '../src/presets.js'
import { readWorkbook } from '../src/xlsx.js'
import { parseXml } from '../src/xml.js'

const KINDS = presets.trim().split('\n').map(line => line.split('|')[0])

/** Draws a red shape of 200 x 100 px without a line; gives the red, green and blue at a point in fractions of it, or null where nothing is. */
const draw = (kind, { adjust = {}, flip = '' } = {}) => {
  const guides = Object.entries(adjust).map(([name, value]) => `<gd name="${name}" fmla="val ${value}"/>`).join('')
  const [shape] = readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/><sp><spPr><xfrm ${flip}/><prstGeom prst="${kind}"><avLst>${guides}</avLst></prstGeom>
    <solidFill><srgbClr val="FF0000"/></solidFill></spPr></sp></twoCellAnchor></wsDr>`), readTheme(null))
  const ctx = createCanvas(400, 300).getContext('2d')
  drawShape(ctx, shape, 100, 100, 200, 100)
  return (x, y) => { const [r, g, b, a] = ctx.getImageData(Math.floor(100 + x * 200), Math.floor(100 + y * 100), 1, 1).data; return a > 128 ? [r, g, b] : null }
}
const check = (kind, inside, outside, options) => {
  const at = draw(kind, options)
  for (const p of inside) assert.ok(at(...p), `${kind}: ${p} is inside`)
  for (const p of outside) assert.ok(!at(...p), `${kind}: ${p} is outside`)
}

test('shapes with curves', () => {
  check('can', [[0.5, 0.02], [0.02, 0.5], [0.5, 0.98]], [[0.02, 0.02], [0.02, 0.98]])
  check('flowChartDocument', [[0.02, 0.9], [0.9, 0.75]], [[0.9, 0.95]])
  check('cloud', [[0.5, 0.5], [0.5, 0.1]], [[0.02, 0.02], [0.98, 0.98]])
  check('wedgeRoundRectCallout', [[0.3, 1.05], [0.5, 0.02]], [[0.005, 0.01], [0.7, 1.05]])
  check('wedgeEllipseCallout', [[1.05, 0.03]], [[0.02, 0.05]], { adjust: { adj1: 60000, adj2: -50000 } })
  check('pie', [[0.25, 0.5], [0.75, 0.75]], [[0.75, 0.25]])
  check('star5', [[0.5, 0.05], [0.5, 0.5]], [[0.1, 0.1], [0.5, 0.95]])
})

test('holes stay open', () => {
  check('donut', [[0.05, 0.5], [0.5, 0.05]], [[0.5, 0.5], [0.02, 0.02]])
  check('frame', [[0.02, 0.5]], [[0.5, 0.5]])
})

test('parts of a shape are lighter or darker', () => {
  const can = draw('can'), cube = draw('cube')
  assert.deepEqual(can(0.5, 0.6), [255, 0, 0])
  assert.ok(can(0.5, 0.1)[1] > 80, 'the lid is lighter')
  assert.ok(cube(0.97, 0.4)[0] < 230, 'the right side is darker')
})

test('flips', () => check('wedgeRoundRectCallout', [[0.7, 1.05]], [[0.3, 1.05]], { flip: 'flipH="1"' }))

test('every preset can be calculated, whatever its size and adjustments', () => {
  assert.equal(new Set(KINDS).size, 173)
  const numbers = [], ctx = new Proxy({}, { get: (_, name) => (...args) => { if (name === 'ellipse') args.pop(); numbers.push(...args) } })
  for (const kind of KINDS) {
    const names = presets.split(`\n${kind}|`)[1].split('|')[0].split(',').map(g => g.split(' ')[0])
    for (const [w, h] of [[200, 100], [100, 200], [0, 50], [50, 0], [0, 0]]) {
      for (const value of [undefined, 0, -1e9, 1e9, 1e300]) {
        const { box, paths } = outline(kind, Object.fromEntries(names.map(name => [name, value])), w, h)
        numbers.push(...box)
        for (const p of paths) p.trace(ctx)
      }
    }
    // With its own adjustments, a text box lies the right way round.
    const [l, t, r, b] = outline(kind, {}, 200, 100).box
    assert.ok(l <= r && t <= b, kind)
  }
  assert.ok(numbers.every(Number.isFinite))
  for (const kind of ['constructor', 'can|', '', 'madeUp']) assert.equal(outline(kind, {}, 10, 10), null)
})

test('reads the shapes of a workbook', async () => {
  const { shapes } = await (await readWorkbook(await readFile(new URL('samples/more-preset-shapes.xlsx', import.meta.url)))).sheet(0)
  assert.equal(shapes.length, 42)
  assert.ok(shapes.every(s => KINDS.includes(s.kind)))
})
