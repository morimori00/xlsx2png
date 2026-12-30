import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas, loadImage } from '@napi-rs/canvas'
import { fillPath } from '../src/fill.js'
import { drawChart, readChart } from '../src/chart.js'
import { drawShape, readDrawing, readTheme } from '../src/drawing.js'
import { sheetToPng } from '../src/index.js'
import { parseXml } from '../src/xml.js'
import { zip } from './zip.js'

const near = (got, want, slack = 6) => assert.ok(got.every((v, i) => Math.abs(v - want[i]) <= slack), `${got} is not near ${want}`)
/** Draws on white and gives [r, g, b] of a point. */
const picture = (w, h, draw) => {
  const ctx = createCanvas(w, h).getContext('2d')
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, w, h)
  draw(ctx)
  return (x, y) => [...ctx.getImageData(Math.floor(x), Math.floor(y), 1, 1).data.subarray(0, 3)]
}
/** A shape of 200 x 100 px at (100, 100). */
const draw = (fill, { kind = 'rect', at = '', style = '', theme = readTheme(null), body } = {}) => {
  const xml = body ?? `<sp><spPr><xfrm ${at}/><prstGeom prst="${kind}"/>${fill}</spPr>${style}</sp>`
  const [shape] = readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/>${xml}</twoCellAnchor></wsDr>`), theme)
  const at2 = picture(400, 300, ctx => drawShape(ctx, shape, 100, 100, 200, 100))
  return (x, y) => at2(100 + x, 100 + y)
}
const stops = (...list) => `<gsLst>${list.map(([pos, color, more = '']) => `<gs pos="${pos}"><srgbClr val="${color}">${more}</srgbClr></gs>`).join('')}</gsLst>`
const grad = (kind, list = stops([0, 'FF0000'], [50000, '00FF00'], [100000, '0000FF']), attrs = '') => `<gradFill ${attrs}>${list}${kind}</gradFill>`
const RED = [255, 0, 0], GREEN = [0, 255, 0], BLUE = [0, 0, 255], WHITE = [255, 255, 255]

test('linear gradients run from corner to corner in their direction', () => {
  const right = draw(grad('<lin ang="0"/>'))
  near(right(1, 50), RED); near(right(50, 20), [128, 128, 0]); near(right(100, 50), GREEN); near(right(199, 50), BLUE)
  const down = draw(grad('<lin ang="5400000"/>'))
  near(down(20, 1), RED, 8); near(down(180, 50), GREEN, 8); near(down(20, 99), BLUE, 8)
  const turned = draw(grad('<lin ang="2700000"/>'))
  near(turned(1, 1), RED, 8); near(turned(199, 99), BLUE, 8); near(turned(100, 50), GREEN); near(turned(150, 1), GREEN, 8)
  // scaled, as in Excel for Mac 16.94: one colour runs along the diagonal
  const scaled = draw(grad('<lin ang="2700000" scaled="1"/>'))
  near(scaled(198, 1), GREEN, 8); near(scaled(150, 25), GREEN, 8); near(scaled(1, 1), RED, 8)
  near(draw(grad(''))(199, 50), BLUE)
})
test('two colours, and three with equal ends, are mixed in favour of the brighter one', () => {
  const two = stops([0, '000000'], [100000, 'FFFFFF'])
  near(draw(grad('<lin ang="0"/>', two))(100, 50), Array(3).fill(255 * (1 - 0.5 ** 1.875)))
  near(draw(grad('<lin ang="0"/>', two.replace('100000', '99000')))(100, 50), Array(3).fill(129))
  const three = draw(grad('<lin ang="0"/>', stops([0, '000000'], [50000, 'FFFF00'], [100000, '000000'])))
  near(three(50, 50), [185, 185, 0]); near(three(150, 50), [185, 185, 0])
})
test('hard stops and transparent ones', () => {
  const hard = draw(grad('<lin ang="0"/>', stops([0, 'FF0000'], [50000, 'FF0000'], [50000, '0000FF'], [100000, '0000FF'])))
  assert.deepEqual([hard(98, 50), hard(102, 50)], [RED, BLUE])
  const fading = draw(grad('<lin ang="0"/>', stops([0, 'FF0000'], [100000, 'FF0000', '<alpha val="0"/>'])))
  near(fading(1, 50), RED); near(fading(100, 50), [255, 128, 128]); near(fading(199, 50), WHITE)
})
test('path gradients: circle through the corners, rectangle, focus', () => {
  const circle = draw(grad('<path path="circle"><fillToRect l="50000" t="50000" r="50000" b="50000"/></path>'))
  near(circle(100, 50), RED, 20); near(circle(156, 50), GREEN, 20); near(circle(1, 1), BLUE, 20); near(circle(199, 50), [0, 56, 199], 20)
  const corner = draw(grad('<path path="circle"><fillToRect l="100000" t="100000"/></path><tileRect r="-100000" b="-100000"/>'))
  near(corner(199, 99), RED, 20); near(corner(1, 1), BLUE, 20)
  const rect = draw(grad('<path path="rect"><fillToRect l="50000" t="50000" r="50000" b="50000"/></path>'))
  near(rect(100, 50), RED, 20); near(rect(150, 50), GREEN, 20); near(rect(100, 75), GREEN, 20); near(rect(199, 50), BLUE, 20); near(rect(100, 1), BLUE, 20)
  const focus = draw(grad('<path path="rect"><fillToRect l="10000" t="30000" r="80000" b="20000"/></path>'))
  near(focus(21, 31), RED, 20); near(focus(39, 79), RED, 20); near(focus(120, 60), GREEN, 20)
  // As measured in Excel: circles move from a point, here at 1/9 and 3/5 of the shape, to the one through the corners.
  const moved = draw(grad('<path path="circle"><fillToRect l="10000" t="30000" r="80000" b="20000"/></path>'))
  near(moved(22, 60), RED, 20); near(moved(109, 50), GREEN, 25); near(moved(199, 50), [0, 35, 220], 20)
  const triangle = draw(grad('<path path="shape"><fillToRect l="50000" t="50000" r="50000" b="50000"/></path>'), { kind: 'triangle' })
  near(triangle(100, 50), RED, 25); near(triangle(100, 75), GREEN, 25); near(triangle(60, 75), GREEN, 25); near(triangle(100, 98), BLUE, 25)
  // along the shape: an ellipse has its colours on its own outline
  const ellipse = draw(grad('<path path="shape"/>'), { kind: 'ellipse' })
  near(ellipse(150, 50), GREEN, 20); near(ellipse(100, 75), GREEN, 20); near(ellipse(1, 1), WHITE)
})
test('a tile smaller than the shape goes on mirrored', () => {
  const half = draw(grad('<lin ang="0"/><tileRect l="50000"/>'))
  near(half(101, 50), RED, 12); near(half(199, 50), BLUE, 12); near(half(50, 50), GREEN, 12); near(half(1, 50), BLUE, 12)
})
test('gradients turn and flip with the shape, or not', () => {
  const flipped = draw(grad('<lin ang="0"/>'), { at: 'flipH="1"' }), fixed = draw(grad('<lin ang="0"/>', undefined, 'rotWithShape="0"'), { at: 'flipH="1"' })
  near(flipped(1, 50), BLUE); near(fixed(1, 50), RED)
  // turned by 90 degrees; the anchor holds the turned box, so the shape is drawn 100 x 200 before it is turned
  const turned = draw(grad('<lin ang="0"/>'), { at: 'rot="5400000"' }), level = draw(grad('<lin ang="0"/>', undefined, 'rotWithShape="0"'), { at: 'rot="5400000"' })
  near(turned(100, 2), RED, 16); near(turned(100, 98), BLUE, 16)
  near(level(2, 50), RED, 12); near(level(198, 50), BLUE, 12)
})
test('members of a group share its gradient', () => {
  const xfrm = (x, w, more = '') => `<xfrm><off x="${x}" y="0"/><ext cx="${w}" cy="100"/>${more}</xfrm>`, member = x => `<sp><spPr>${xfrm(x, 50)}<prstGeom prst="rect"/><grpFill/></spPr></sp>`
  const at = draw('', { body: `<grpSp><grpSpPr>${xfrm(0, 200, '<chOff x="0" y="0"/><chExt cx="200" cy="100"/>')}${grad('<lin ang="0"/>')}</grpSpPr>${member(0)}${member(150)}</grpSp>` })
  near(at(1, 50), RED); near(at(49, 50), [130, 125, 0], 8); near(at(100, 50), WHITE); near(at(199, 50), BLUE)
})
test('fills of the theme take the colour of fillRef', () => {
  const themed = '<theme><themeElements><fmtScheme><fillStyleLst><solidFill><schemeClr val="phClr"/></solidFill><gradFill><gsLst><gs pos="0"><schemeClr val="phClr"><shade val="51000"/><satMod val="130000"/></schemeClr></gs><gs pos="50000"><schemeClr val="phClr"/></gs><gs pos="100000"><schemeClr val="phClr"><tint val="50000"/><satMod val="300000"/></schemeClr></gs></gsLst><lin ang="0"/></gradFill></fillStyleLst></fmtScheme></themeElements></theme>'
  const at = (idx, own = '') => draw(own, { theme: readTheme(parseXml(themed)), style: `<style><fillRef idx="${idx}"><srgbClr val="4F81BD"/></fillRef></style>` })
  near(at(1)(100, 50), [79, 129, 189], 0)
  near(at(2)(1, 50), [44, 93, 152]); near(at(2)(100, 50), [79, 129, 189]); near(at(2)(199, 50), [163, 196, 255])
  for (const idx of [0, 1000, 'x']) near(at(idx)(100, 50), WHITE)
  for (const idx of [9, 1001, 1.5]) near(at(idx)(100, 50), [79, 129, 189], 0)
  near(at(2, '<solidFill><srgbClr val="FF0000"/></solidFill>')(100, 50), RED)
})
test('patterns are 8 x 8 px, whole pixels, and never turn', () => {
  const patt = prst => `<pattFill prst="${prst}"><fgClr><srgbClr val="FF0000"/></fgClr><bgClr><srgbClr val="0000FF"/></bgClr></pattFill>`
  const row = (at, n) => Array.from({ length: n }, (_, i) => at(8 + i, 8).join() === '255,0,0' ? '#' : '.').join('')
  assert.equal(row(draw(patt('ltVert')), 8), '#...#...')
  assert.equal(row(draw(patt('pct50')), 8), '#.#.#.#.')
  assert.equal(row(draw(patt('lgCheck')), 16), '####....####....')
  const [a, b] = ['wdDnDiag', 'wdUpDiag'].map(p => draw(patt(p)))
  assert.deepEqual([a(8, 8), a(9, 9), a(12, 12), b(15, 8), b(12, 11)], [RED, RED, RED, RED, RED])
  assert.deepEqual([a(11, 8), b(11, 8)], [BLUE, BLUE])
  const turned = draw(patt('horz'), { at: 'rot="1800000"' })
  assert.ok([0, 1, 2, 3, 4, 5, 6, 7].some(y => [80, 90, 100, 110, 120].every(x => turned(x, 40 + y).join() === '255,0,0')))
  for (const prst of ['nonsense', 'constructor']) near(draw(`<pattFill prst="${prst}"/>`)(9, 9), WHITE)
})
test('bad fills end in a colour, and never in an endless loop', () => {
  for (const kind of ['<path path="circle"><fillToRect l="x" t="1e99" r="-1e99" b="NaN"/></path><tileRect l="1e9" r="99999"/>', '<path/><tileRect l="99999.99" t="99999.99"/>', '<lin ang="1e999" scaled="1"/>', '<lin ang="x"/><tileRect l="100000"/>']) assert.notDeepEqual(draw(grad(kind))(100, 50), WHITE)
  near(draw(grad('<lin ang="0"/>', stops([0, 'FF0000'], [100000, 'nonsense'])))(100, 50), RED)
  near(draw(grad('<lin ang="0"/>', '<gsLst/>'))(100, 50), WHITE)
  near(draw(grad('<lin ang="0"/>', stops([-5, 'FF0000'], [9e9, '0000FF'])))(1, 50), RED)
  const [flat] = readDrawing(parseXml(`<wsDr><twoCellAnchor><from/><to/><sp><spPr>${grad('<path/>')}</spPr></sp></twoCellAnchor></wsDr>`), readTheme(null))
  near(picture(50, 50, ctx => { drawShape(ctx, flat, 10, 10, 0, 20); drawShape(ctx, flat, 10, 10, 20, 0) })(10, 10), WHITE)
})
test('chart elements have such fills too', () => {
  const cache = values => `<val><numRef><numCache><ptCount val="${values.length}"/>${values.map((v, i) => `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numCache></numRef></val>`
  const root = parseXml(`<chartSpace><spPr><noFill/><ln><noFill/></ln></spPr><chart><autoTitleDeleted val="1"/><plotArea><layout><manualLayout><layoutTarget val="inner"/><x val="0"/><y val="0"/><w val="1"/><h val="1"/></manualLayout></layout>
    <barChart><barDir val="col"/><ser><idx val="0"/><spPr>${grad('<lin ang="5400000"/>')}</spPr>${cache([10, 5])}</ser><gapWidth val="0"/><axId val="1"/><axId val="2"/></barChart>
    <catAx><axId val="1"/><delete val="1"/></catAx><valAx><axId val="2"/><scaling><min val="0"/><max val="10"/></scaling><delete val="1"/></valAx><spPr><pattFill prst="ltVert"><fgClr><srgbClr val="FF0000"/></fgClr></pattFill></spPr></plotArea></chart></chartSpace>`)
  const at = picture(200, 100, ctx => drawChart(ctx, readChart(root, Object.assign(readTheme(null), { excel2007: true }), () => null, () => {}), 200, 100))
  near(at(50, 1), RED, 15); near(at(50, 50), GREEN, 12); near(at(150, 51), RED, 20); near(at(150, 98), BLUE, 20) // every column has its own gradient
  assert.deepEqual([at(160, 10), at(161, 10)], [RED, WHITE])
})

// ---- Pictures ----

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', rels = list => `<Relationships>${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`).join('')}</Relationships>`
/** 20 x 10 px: red on the left, blue on the right. */
const image = () => {
  const canvas = createCanvas(20, 10), ctx = canvas.getContext('2d')
  ctx.fillStyle = '#ff0000'; ctx.fillRect(0, 0, 10, 10)
  ctx.fillStyle = '#0000ff'; ctx.fillRect(10, 0, 10, 10)
  return canvas.toBuffer('image/png')
}
/** The same with a pHYs chunk; its checksum is right, since decoders check it. */
const withDpi = (png, perMetre) => {
  const chunk = Buffer.alloc(21)
  chunk.writeUInt32BE(9); chunk.write('pHYs', 4); chunk.writeUInt32BE(perMetre, 8); chunk.writeUInt32BE(perMetre, 12); chunk[16] = 1
  let crc = -1
  for (const byte of chunk.subarray(4, 17)) { crc ^= byte; for (let k = 0; k < 8; k++) crc = crc & 1 ? crc >>> 1 ^ 0xedb88320 : crc >>> 1 }
  chunk.writeUInt32BE(~crc >>> 0, 17)
  return Buffer.concat([png.subarray(0, 33), chunk, png.subarray(33)])
}
/** A book with a shape of 200 x 100 px in A1, filled with the picture. */
const book = async (mode, png = image(), blip = '<blip embed="p"/>') => {
  const data = zip({
    '_rels/.rels': rels([['w', 'officeDocument', 'xl/workbook.xml']]), 'xl/workbook.xml': '<workbook><sheets><sheet name="S" sheetId="1" r:id="s"/></sheets></workbook>', 'xl/_rels/workbook.xml.rels': rels([['s', 'worksheet', 'sheet.xml']]),
    'xl/sheet.xml': '<worksheet><sheetViews><sheetView showGridLines="0"/></sheetViews><sheetData/><drawing r:id="d"/></worksheet>', 'xl/_rels/sheet.xml.rels': rels([['d', 'drawing', 'drawing.xml']]),
    'xl/drawing.xml': `<wsDr><absoluteAnchor><pos x="0" y="0"/><ext cx="1905000" cy="952500"/><sp><spPr><prstGeom prst="rect"/><blipFill>${blip}${mode}</blipFill></spPr></sp></absoluteAnchor></wsDr>`,
    'xl/_rels/drawing.xml.rels': rels([['p', 'image', 'image.png']]), 'xl/image.png': png
  })
  const drawn = await loadImage(await sheetToPng(data, { scale: 1 }))
  return picture(200, 100, ctx => ctx.drawImage(drawn, 0, 0))
}

test('pictures are stretched over a shape', async () => {
  const plain = await book('<stretch><fillRect/></stretch>')
  near(plain(20, 50), RED); near(plain(180, 50), BLUE)
  const inset = await book('<stretch><fillRect l="25000" r="25000"/></stretch>')
  near(inset(20, 50), WHITE); near(inset(60, 50), RED); near(inset(140, 50), BLUE)
  near((await book('<srcRect l="50000"/><stretch><fillRect/></stretch>'))(20, 50), BLUE)
  near((await book('<srcRect l="-100000"/><stretch><fillRect/></stretch>'))(50, 50), WHITE)
  near((await book('<stretch/>', image(), '<blip embed="p"><alphaModFix amt="50000"/></blip>'))(20, 50), [255, 128, 128])
})
test('pictures are tiled in their own size', async () => {
  const tiles = await book('<tile/>')
  for (const x of [5, 25, 185]) near(tiles(x, 55), RED)
  for (const x of [15, 35, 195]) near(tiles(x, 5), BLUE)
  const flipped = await book('<tile flip="x"/>')
  near(flipped(5, 5), RED); near(flipped(25, 5), BLUE); near(flipped(35, 5), RED)
  const moved = await book('<tile tx="95250" sx="200000" sy="200000" algn="tl"/>')
  near(moved(5, 5), BLUE); near(moved(15, 5), RED); near(moved(40, 5), BLUE)
  near((await book('<tile algn="ctr" sx="500000"/>'))(75, 50), RED) // 100 px wide, in the middle
  const fine = await book('<tile/>', withDpi(image(), 7559)) // 192 dpi: half the size
  near(fine(2, 5), RED); near(fine(7, 5), BLUE); near(fine(12, 5), RED)
  near((await book('<tile sx="0" sy="x"/>'))(50, 50), WHITE)
})
test('a missing or broken picture leaves the shape without a fill', async () => {
  near((await book('<tile/>', Buffer.from('nonsense')))(50, 50), WHITE)
  near((await book('<tile/>', image(), '<blip embed="other"/>'))(50, 50), WHITE)
  near((await book('<tile/>', image(), ''))(50, 50), WHITE)
})
test('very many different gradients are drawn in reasonable time', () => {
  const start = performance.now(), ctx = createCanvas(300, 300).getContext('2d')
  const stop = (pos, hex) => ({ pos, hex, rgba: [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16)).concat(255) })
  for (let i = 0; i < 5000; i++) {
    ctx.beginPath()
    ctx.rect(0, 0, 256, 256)
    fillPath(ctx, { kind: 'gradient', stops: [stop(0, '#ff0000'), stop(1, '#0000ff')], path: 'circle', focus: [0.5, 0.5, 0.5, 0.5], angle: 0 }, [0, 0, 256, 256])
  }
  assert.ok(performance.now() - start < 20000)
})
