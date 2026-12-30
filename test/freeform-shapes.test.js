import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { drawShape, readDrawing, readTheme } from '../src/drawing.js'
import { readWorkbook } from '../src/xlsx.js'
import { parseXml } from '../src/xml.js'

const NAMES = { M: 'moveTo', L: 'lnTo', Q: 'quadBezTo', C: 'cubicBezTo' }
/** A path from "M x y L x y Z"; "A" takes wR hR stAng swAng. */
const path = (text, attrs = 'w="100" h="100"') => `<path ${attrs}>${text.trim().split(/ (?=[MLQCAZ]\b)/).map(command => {
  const [letter, ...n] = command.split(' ')
  if (letter === 'Z') return '<close/>'
  if (letter === 'A') return `<arcTo wR="${n[0]}" hR="${n[1]}" stAng="${n[2]}" swAng="${n[3]}"/>`
  return `<${NAMES[letter]}>${n.flatMap((x, i) => i % 2 ? [] : [`<pt x="${x}" y="${n[i + 1]}"/>`]).join('')}</${NAMES[letter]}>`
}).join('')}</path>`

/** Draws a red shape of 200 x 100 px; gives the red, green and blue at a point in fractions of it, or null where nothing is. */
const draw = (paths, { guides = '', rect = '', flip = '', line = '', fill = '<solidFill><srgbClr val="FF0000"/></solidFill>', text = '', geometry } = {}) => {
  const body = text && `<txBody><bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><p><pPr algn="ctr"/><r><rPr sz="1000"><solidFill><srgbClr val="0000FF"/></solidFill></rPr><t>${text}</t></r></p></txBody>`
  const [shape] = readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/><sp><spPr><xfrm ${flip}/>${geometry ?? `<custGeom><gdLst>${guides}</gdLst>${rect}<pathLst>${paths}</pathLst></custGeom>`}
    ${fill}${line}</spPr>${body}</sp></twoCellAnchor></wsDr>`), readTheme(null))
  const ctx = createCanvas(400, 300).getContext('2d')
  drawShape(ctx, shape, 100, 100, 200, 100)
  const { data } = ctx.getImageData(0, 0, 400, 300)
  const at = (x, y) => { const i = (Math.floor(100 + y * 100) * 400 + Math.floor(100 + x * 200)) * 4; return data[i + 3] > 128 ? [...data.subarray(i, i + 3)] : null }
  /** Middle of the blue text, in fractions of the shape. */
  at.text = () => {
    const xs = [], ys = []
    for (let i = 0; i < data.length; i += 4) if (data[i + 2] > 200) { xs.push(i / 4 % 400); ys.push(Math.floor(i / 1600)) }
    return [((Math.min(...xs) + Math.max(...xs)) / 2 - 100) / 200, ((Math.min(...ys) + Math.max(...ys)) / 2 - 100) / 100]
  }
  return at
}
const check = (at, inside, outside) => {
  for (const p of inside) assert.ok(at(...p), `${p} is inside`)
  for (const p of outside) assert.ok(!at(...p), `${p} is outside`)
}
const near = (got, want) => got.forEach((v, i) => assert.ok(Math.abs(v - want[i]) < 0.06, `${got} is not near ${want}`))

test('lines, curves and arcs in the size of the path', () => {
  check(draw(path('M 0 0 L 100 0 L 0 100 Z')), [[0.1, 0.1], [0.45, 0.45]], [[0.55, 0.55], [0.9, 0.9]])
  check(draw(path('M 0 100 Q 50 -100 100 100 Z')), [[0.5, 0.05], [0.5, 0.9]], [[0.1, 0.1], [0.9, 0.1]])
  check(draw(path('M 0 50 C 0 -20 100 -20 100 50 Z')), [[0.5, 0.05], [0.1, 0.3]], [[0.02, 0.02], [0.5, 0.55]])
  check(draw(path('M 100 50 A 50 50 0 10800000 Z')), [[0.5, 0.95], [0.1, 0.6]], [[0.5, 0.45], [0.02, 0.98]])
  // Half the width, and coordinates outside the size of the path
  check(draw(path('M 0 0 L 2 0 L 2 2 L 0 2 Z', 'w="4" h="2"')), [[0.45, 0.9]], [[0.55, 0.1]])
  check(draw(path('M 50 0 L 120 0 L 120 100 L 50 100 Z')), [[1.15, 0.5]], [[0.45, 0.5]])
})

test('guides, and paths without a size of their own, are in EMU', () => {
  const guides = '<gd name="x1" fmla="*/ w 1 4"/><gd name="x2" fmla="+- r 0 x1"/>'
  check(draw(path('M x1 t L x2 t L x2 b L x1 b Z', ''), { guides }), [[0.3, 0.1], [0.7, 0.9]], [[0.2, 0.1], [0.8, 0.9]])
  check(draw(path('M 0 0 L 952500 0 L 952500 476250 L 0 476250 Z', '')), [[0.45, 0.45]], [[0.55, 0.1], [0.1, 0.55]])
})

test('what overlaps in one path is a hole, but not in two', () => {
  const inner = 'M 30 30 L 70 30 L 70 70 L 30 70 Z', outer = 'M 0 0 L 100 0 L 100 100 L 0 100 Z'
  check(draw(path(`${outer} ${inner}`)), [[0.1, 0.1]], [[0.5, 0.5]])
  check(draw(path(outer) + path(inner)), [[0.1, 0.1], [0.5, 0.5]], [])
})

const line = more => `<ln w="28575"><solidFill><srgbClr val="00FF00"/></solidFill>${more}</ln>`
const GREEN = [0, 255, 0]

test('paths without fill or line, and lighter or darker ones', () => {
  const bar = (x, attrs) => path(`M ${x} 10 L ${x + 20} 10 L ${x + 20} 90 L ${x} 90 Z`, `w="100" h="100" ${attrs}`)
  const at = draw(bar(0, 'fill="none"') + bar(25, 'stroke="0"') + bar(50, 'fill="darken"') + bar(75, 'fill="lighten"'), { line: line('') })
  assert.deepEqual([at(0.1, 0.1), at(0.1, 0.5)], [GREEN, null])
  assert.deepEqual([at(0.35, 0.105), at(0.35, 0.5)], [[255, 0, 0], [255, 0, 0]])
  assert.ok(at(0.6, 0.5)[0] < 200)
  assert.ok(at(0.85, 0.5)[1] > 60)
})

test('open paths can be filled, without a line along the gap', () => {
  const at = draw(path('M 0 100 L 0 0 L 100 0 L 100 100'), { line: line('') })
  assert.deepEqual([at(0.5, 0), at(0.5, 0.5), at(0.5, 0.99)], [GREEN, [255, 0, 0], [255, 0, 0]])
})

test('open paths have arrowheads, closed ones do not', () => {
  // The line is 3 px, so an arrowhead is 9 px long and wide.
  const heads = '<headEnd type="triangle"/><tailEnd type="triangle"/>', stroke = (text, more, flip) => draw(path(text), { fill: '<noFill/>', line: line(more), flip })
  const back = [0.04, 0.53], front = [0.96, 0.53]
  check(stroke('M 0 50 L 100 50', heads), [back, front], [])
  check(stroke('M 0 50 L 100 50', '<tailEnd type="triangle"/>'), [front], [back])
  check(stroke('M 0 50 L 100 50', '<tailEnd type="triangle"/>', 'flipH="1"'), [back], [front])
  check(stroke('M 0 50 L 100 50', '<tailEnd type="none"/>'), [], [back, front])
  check(stroke('M 0 50 L 100 50 L 100 90 L 0 90 Z', heads), [], [back])
  check(stroke('M 0 50 L 100 50 L 100 90 L 0 90 L 0 50', heads), [], [back])
  // Along the end of a curve: down, not sideways
  const curve = stroke('M 0 0 C 100 0 100 0 100 100', '<tailEnd type="triangle"/>')
  check(curve, [[0.985, 0.93], [1.01, 0.93]], [[0.985, 0.8], [1.01, 0.8]])
  // Two parts of one path
  check(stroke('M 0 20 L 100 20 M 0 80 L 100 80', '<tailEnd type="triangle"/>'), [[0.96, 0.23], [0.96, 0.83]], [])
})

test('text goes into the text rectangle', () => {
  const square = path('M 0 0 L 100 0 L 100 100 L 0 100 Z'), guides = '<gd name="m" fmla="*/ w 1 2"/>', rect = '<rect l="0" t="0" r="m" b="b"/>'
  near(draw(square, { text: 'HHH' }).text(), [0.5, 0.5])
  near(draw(square, { text: 'HHH', rect: '<rect l="0" t="0" r="0" b="0"/>' }).text(), [0, 0]) // as in Excel for Mac 16.94
  near(draw(square, { text: 'HHH', guides, rect }).text(), [0.25, 0.5])
  near(draw(square, { text: 'HHH', guides, rect, flip: 'flipH="1"' }).text(), [0.75, 0.5])
})

test('bad geometry does no harm', () => {
  const empty = [[0.1, 0.1], [0.5, 0.5]]
  check(draw(''), [], empty)
  check(draw('', { geometry: '<custGeom/>' }), [], empty)
  check(draw(path('L 100 0 L 100 100 Z')), [], empty) // without a move to start with
  check(draw(path('M 0 0 L 100 0 L 100 100 L 0 100 Z L 9 9')), [], empty) // nor after a close
  check(draw(path('M 0 0 L 100 0 L 100 100 L 0 100 Z').replace('</path>', '<constructor/></path>')), empty, [])
  check(draw(path('M 0 0 L 100 0').replace('</path>', '<lnTo/><cubicBezTo><pt x="1" y="1"/></cubicBezTo><what/></path>')), [], [[0.5, 0.5]])
  const guides = ['__defineGetter__ w h', 'constructor 1', 'nothing', '', '*/ w', 'sqrt -4', '*/ 1 1 0', 'val x9'].map((f, i) => `<gd name="g${i}" fmla="${f}"/>`).join('') + '<gd/>'
  for (const attrs of ['w="100" h="100"', 'w="-1" h="x"', 'w="0" h="1e400"', '']) {
    for (let i = 0; i < 9; i++) {
      draw(path(`M g${i} 1e300 L 5 g${i} A g${i} -5 1e300 g${i} C x y 1 1 g${i} 1 Z A 1 1 0 g${i} L 9 9`, attrs), { guides, rect: `<rect l="g${i}" t="x" r="1e400"/>`, line: line('<headEnd type="oval"/><tailEnd type="arrow"/>'), text: 'x' })
    }
  }
  const started = performance.now(), many = 'C 1 90 50 -90 99 50 '.repeat(5000)
  draw(path(`M 0 0 ${many}`), { line: line('<tailEnd type="arrow"/>') })
  assert.ok(performance.now() - started < 10000)
})

test('reads the shapes of a workbook', async () => {
  const { shapes } = await (await readWorkbook(await readFile(new URL('samples/freeform-shapes.xlsx', import.meta.url)))).sheet(0)
  assert.equal(shapes.length, 30)
  assert.ok(shapes.every(s => s.freeform || s.kind === 'group' && s.kids.every(k => k.freeform)))
})
