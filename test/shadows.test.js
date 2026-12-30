import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { allShapes, drawShape, readDrawing, readTheme } from '../src/drawing.js'
import { readWorkbook } from '../src/xlsx.js'
import { parseXml } from '../src/xml.js'

const theme = effects => readTheme(parseXml(`<theme><themeElements><fmtScheme><effectStyleLst>${effects}</effectStyleLst></fmtScheme></themeElements></theme>`))
const RED = '<solidFill><srgbClr val="FF0000"/></solidFill>', BLUE = '<srgbClr val="0000FF"/>'
const sp = (effects, { fill = RED, xfrm = '', kind = 'rect', style = '', body = '' } = {}) =>
  `<sp><spPr><xfrm ${xfrm}><off x="0" y="0"/><ext cx="100" cy="100"/></xfrm><prstGeom prst="${kind}"/>${fill}${effects}</spPr>${style}${body}</sp>`
const outer = (attrs, color = BLUE) => `<effectLst><outerShdw ${attrs}>${color}</outerShdw></effectLst>`
const inner = (attrs, color = BLUE) => `<effectLst><innerShdw ${attrs}>${color}</innerShdw></effectLst>`
const preset = (name, attrs = '') => `<effectLst><prstShdw prst="${name}" ${attrs}>${BLUE}</prstShdw></effectLst>`
const PX = 9525

/** Draws one object of 100 x 100 px at 100, 100; gives the [r, g, b, a] at a point. */
const draw = (xml, { of = readTheme(null), scale = 1, w = 100, h = 100 } = {}) => {
  const [shape] = readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/>${xml}</twoCellAnchor></wsDr>`), of), ctx = createCanvas(300 * scale, 300 * scale).getContext('2d')
  ctx.scale(scale, scale)
  drawShape(ctx, shape, 100, 100, w, h)
  return (x, y) => [...ctx.getImageData(x * scale, y * scale, 1, 1).data]
}
const NOTHING = [0, 0, 0, 0], FILL = [255, 0, 0, 255], SHADOW = [0, 0, 255, 255]
const check = (at, points) => { for (const [x, y, color] of points) assert.deepEqual(at(x, y), color, `${x}, ${y}`) }

test('an outer shadow is moved by its distance and lies behind the shape, at every scale', () => {
  for (const scale of [1, 2]) {
    check(draw(sp(outer(`dist="${20 * PX}" dir="0"`)), { scale }), [[150, 150, FILL], [205, 150, SHADOW], [218, 102, SHADOW], [222, 150, NOTHING], [150, 205, NOTHING], [97, 150, NOTHING]])
    check(draw(sp(outer(`dist="${20 * PX}" dir="5400000"`)), { scale }), [[150, 215, SHADOW], [205, 150, NOTHING]])
  }
})

test('blur, and the alpha of the colour', () => {
  const at = draw(sp(outer(`blurRad="${30 * PX}" dist="${50 * PX}"`, '<srgbClr val="0000FF"><alpha val="50000"/></srgbClr>')))
  const alpha = [205, 240, 250, 260, 285].map(x => at(x, 150)[3])
  assert.ok(Math.abs(alpha[0] - 128) < 3 && Math.abs(alpha[2] - 64) < 6 && alpha[4] < 3, `${alpha}`)
  assert.ok(alpha[1] > alpha[2] && alpha[2] > alpha[3])
  // One standard deviation, a third of the radius, outside the edge: 16%.
  assert.ok(Math.abs(alpha[3] - 128 * 0.16) < 6, `${alpha}`)
})

test('scale and skew start from the aligned side', () => {
  check(draw(sp(outer('sx="150000" sy="150000" algn="tl"'))), [[245, 245, SHADOW], [95, 95, NOTHING]])
  check(draw(sp(outer('sx="150000" sy="150000" algn="br"'))), [[55, 55, SHADOW], [205, 205, NOTHING]])
  check(draw(sp(outer('sx="150000" sy="150000" algn="ctr"'))), [[80, 80, SHADOW], [220, 220, SHADOW], [230, 230, NOTHING], [70, 70, NOTHING]])
  check(draw(sp(outer('sy="-50000"'))), [[150, 245, SHADOW], [150, 255, NOTHING], [150, 95, NOTHING]])
  check(draw(sp(outer('sy="50000" kx="2700000" algn="b"'))), [[60, 155, SHADOW], [60, 190, NOTHING], [205, 155, NOTHING]])
})

test('the shadow of a turned shape turns with it, unless rotWithShape is off', () => {
  const attrs = `dist="${20 * PX}" dir="0"`, xfrm = 'rot="10800000"'
  check(draw(sp(outer(attrs), { xfrm })), [[90, 150, SHADOW], [210, 150, NOTHING]])
  check(draw(sp(outer(`${attrs} rotWithShape="0"`), { xfrm })), [[90, 150, NOTHING], [210, 150, SHADOW]])
})

// This and the flips, the half-transparent fill and the line below: as measured in Excel for Mac 16.94.
test('an inner shadow stays in the shape, on the side it points to', () => {
  check(draw(sp(inner(`dist="${20 * PX}" dir="0"`))), [[195, 150, SHADOW], [175, 150, FILL], [105, 150, FILL], [95, 150, NOTHING], [205, 150, NOTHING]])
  const at = draw(sp(inner(`blurRad="${30 * PX}"`), { kind: 'ellipse' }))
  assert.ok(at(102, 150)[2] > 80 && at(150, 150)[2] < 5)
  check(at, [[103, 103, NOTHING]])
  // It lies below the line, which casts none, and shows through as far as the fill does.
  const line = '<ln w="190500"><solidFill><srgbClr val="00FF00"/></solidFill></ln>', half = '<solidFill><srgbClr val="FF0000"><alpha val="50000"/></srgbClr></solidFill>'
  check(draw(sp(inner(`dist="${20 * PX}"`), { fill: RED + line })), [[195, 150, [0, 255, 0, 255]], [185, 150, SHADOW], [175, 150, FILL]])
  check(draw(sp(inner(`dist="${20 * PX}"`), { fill: '<noFill/>' + line })), [[150, 150, NOTHING], [185, 150, NOTHING]])
  const through = draw(sp(inner(`dist="${20 * PX}"`), { fill: half })), blue = x => { const [r, , b] = through(x, 150); return b / (r + b) }
  assert.ok(Math.abs(blue(150) - 0.4) < 0.02 && Math.abs(blue(195) - 2 / 3) < 0.02, `${blue(150)} ${blue(195)}`)
})

test('a shadow that turns with the shape is flipped with it, another one is not', () => {
  const attrs = `dist="${20 * PX}" dir="0"`, H = { xfrm: 'flipH="1"' }, V = { xfrm: 'flipV="1"' }, down = `dist="${20 * PX}" dir="5400000"`
  check(draw(sp(outer(attrs), H)), [[90, 150, SHADOW], [210, 150, NOTHING]])
  check(draw(sp(outer(`${attrs} rotWithShape="0"`), H)), [[90, 150, NOTHING], [210, 150, SHADOW]])
  check(draw(sp(outer(down), V)), [[150, 90, SHADOW], [150, 210, NOTHING]])
  check(draw(sp(inner(attrs), H)), [[105, 150, SHADOW], [195, 150, FILL]])
  check(draw(sp(inner(down), V)), [[150, 105, SHADOW], [150, 195, FILL]])
})

test('many large shadows get coarser, so that they end', () => {
  const xml = sp(`<effectLst><outerShdw blurRad="47625" dist="38100">${BLUE}</outerShdw><innerShdw blurRad="47625" dist="38100">${BLUE}</innerShdw></effectLst>`)
  const [shape] = readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/>${xml}</twoCellAnchor></wsDr>`), readTheme(null)), canvas = createCanvas(1000, 1000)
  let pixels = 0
  const counted = canvas.getContext('2d')
  // The layers are made with the constructor of the canvas.
  Object.defineProperty(canvas, 'constructor', { value: function (w, h) { pixels += w * h; return createCanvas(w, h) } })
  for (let i = 0; i < 300; i++) drawShape(counted, shape, 0, 0, 1000, 1000)
  assert.ok(pixels > 5e7 && pixels < 2e8, `${pixels}`) // 7e8 or more without a limit
})

test('presets are outer shadows, some of them double', () => {
  check(draw(sp(preset('shdw1', `dist="${20 * PX}"`))), [[210, 150, SHADOW]])
  check(draw(sp(preset('shdw20'))), [[150, 295, SHADOW]])
  check(draw(sp(preset('shdw9', `dist="${20 * PX}" dir="10800000"`))), [[85, 150, SHADOW], [85, 180, NOTHING]])
  check(draw(sp(preset('shdw13', `dist="${20 * PX}"`))), [[210, 150, SHADOW], [230, 150, [102, 102, 255, 255]]])
  check(draw(sp(preset('shdw17', `dist="${20 * PX}"`))), [[210, 150, SHADOW], [90, 150, [102, 102, 255, 255]]])
})

test('without a fill, the line and the text cast it', () => {
  const at = draw(sp(outer(`dist="${20 * PX}"`), { fill: '<noFill/><ln w="95250"><solidFill><srgbClr val="FF0000"/></solidFill></ln>' }))
  check(at, [[100, 150, FILL], [120, 150, SHADOW], [150, 150, NOTHING], [220, 150, SHADOW]])
  const body = '<txBody><bodyPr lIns="0" tIns="0"/><p><r><rPr sz="6000"><solidFill><srgbClr val="FF0000"/></solidFill></rPr><t>H</t></r></p></txBody>'
  const blue = fill => { const at = draw(sp(outer(`dist="${100 * PX}"`), { fill, body })); let n = 0; for (let x = 200; x < 300; x += 2) for (let y = 100; y < 200; y += 2) if (at(x, y)[3] > 200) n++; return n }
  assert.ok(blue('<noFill/>') > 50 && blue('<noFill/>') < 1500)
  assert.equal(blue(RED), 2500)
})

test('the theme gives the shadow that effectRef names, in its colour; an own list replaces it', () => {
  const of = theme(`<effectStyle><effectLst/></effectStyle><effectStyle>${outer(`dist="${20 * PX}"`, '<schemeClr val="phClr"/>')}</effectStyle>`)
  const style = idx => `<style><effectRef idx="${idx}">${BLUE}</effectRef></style>`
  check(draw(sp('', { style: style(2) }), { of }), [[210, 150, SHADOW]])
  for (const idx of [0, 1, 3, -1, 'x']) check(draw(sp('', { style: style(idx) }), { of }), [[210, 150, NOTHING]])
  check(draw(sp('<effectLst/>', { style: style(2) }), { of }), [[210, 150, NOTHING]])
})

test('a group casts one shadow, also on its members', () => {
  const group = effects => `<grpSp><grpSpPr><xfrm><off x="0" y="0"/><ext cx="100" cy="100"/><chOff x="0" y="0"/><chExt cx="200" cy="100"/></xfrm>${effects}</grpSpPr>${sp('')}</grpSp>`
  check(draw(group(outer(`dist="${20 * PX}"`))), [[125, 150, FILL], [160, 150, SHADOW], [175, 150, NOTHING]])
  check(draw(group(inner(`dist="${20 * PX}"`))), [[140, 150, SHADOW], [120, 150, FILL], [160, 150, NOTHING]])
})

test('a point far outside the box of its shape has its shadow too', () => {
  const callout = `<sp><spPr><prstGeom prst="wedgeRectCallout"><avLst><gd name="adj1" fmla="val 0"/><gd name="adj2" fmla="val 150000"/></avLst></prstGeom>${RED}${outer(`dist="${60 * PX}"`)}</spPr></sp>`
  check(draw(callout), [[200, 250, SHADOW]])
})

test('bad and huge values', () => {
  const plain = [[150, 150, FILL], [210, 150, NOTHING]]
  check(draw(sp('<effectLst><outerShdw dist="190500"/></effectLst>')), plain)
  check(draw(sp(outer('dist="-190500" blurRad="x" dir="x" sx="x" algn="x" kx="x"'))), plain)
  check(draw(sp(outer('sx="0" sy="0"'))), plain)
  check(draw(sp(preset('constructor'))), plain)
  for (const v of ['1e300', '-1e300', '5400000']) {
    for (const effect of [outer, inner]) assert.deepEqual(draw(sp(effect(`blurRad="${v}" dist="${v}" dir="${v}" sx="${v}" sy="${v}" kx="${v}" ky="${v}"`), { fill: '' }))(150, 150), NOTHING)
  }
  // An outline of many times the canvas is drawn on a small one of its own.
  check(draw(sp(outer(`dist="${20 * PX}" dir="10800000"`)), { w: 1e5, h: 1e5 }), [[85, 150, SHADOW], [150, 150, FILL]])
  check(draw(sp(outer(`dist="${20 * PX}"`)), { w: 0, h: 0 }), [[150, 150, NOTHING]])
})

test('reads the shadows of a workbook', async () => {
  const { shapes } = await (await readWorkbook(await readFile(new URL('samples/shadows.xlsx', import.meta.url)))).sheet(0)
  assert.equal(shapes.length, 49)
  assert.equal(allShapes(shapes).filter(s => s.shadows.length).length, 47)
})
