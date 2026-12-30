import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas, loadImage } from '@napi-rs/canvas'
import { metafileBudget, readMetafile } from '../src/metafile.js'
import { sheetToPng } from '../src/index.js'
import { zip } from './zip.js'

// ---- Records ----

const ints = (size, method) => (...n) => { const b = Buffer.alloc(n.length * size); n.forEach((v, i) => b[method](v, i * size)); return b }
const i32 = ints(4, 'writeInt32LE'), u32 = ints(4, 'writeUInt32LE'), i16 = ints(2, 'writeInt16LE'), u16 = ints(2, 'writeUInt16LE'), f32 = ints(4, 'writeFloatLE')
const rgb = hex => Buffer.from(hex + '00', 'hex')
const rec = (type, ...parts) => { const body = Buffer.concat(parts); return Buffer.concat([u32(type, body.length + 8), body]) }
/** An EMF of 100 x 100 px on a device of 100 dpi (px = 0.254 mm). */
const emf = (...records) => {
  const body = Buffer.concat([...records, rec(14, u32(0, 16, 20))])
  return Buffer.concat([rec(1, i32(0, 0, 99, 99, 0, 0, 2540, 2540), u32(0x464d4520, 0x10000, body.length + 108, records.length + 2), u16(9, 0), u32(0, 0, 0), i32(1000, 1000, 254, 254), Buffer.alloc(20)), body])
}
const bounds = Buffer.alloc(16), select = n => rec(37, u32(n)), noPen = select(0x80000008), noBrush = select(0x80000005)
const brush = (n, color) => Buffer.concat([rec(39, u32(n, 0), rgb(color), u32(0)), select(n)])
const pen = (n, color, width = 1, style = 0) => Buffer.concat([rec(38, u32(n, style), i32(width, 0), rgb(color)), select(n)])
const rect = (...n) => rec(43, i32(...n)), polygon = (...n) => rec(86, bounds, u32(n.length / 2), i16(...n))
const dib = (w, h, depth, bits, table = []) => [Buffer.concat([u32(40), i32(w, h), u16(1, depth), u32(0, 0, 0, 0, table.length, 0), ...table.map(c => Buffer.from(c.match(/../g).reverse().join('') + '00', 'hex'))]), Buffer.from(bits, 'hex')]
const stretch = ([head, bits], w, h, x, y, dw, dh, rop = 0xcc0020) => rec(81, bounds, i32(x, y, 0, 0, w, h), u32(80, head.length, 80 + head.length, bits.length, 0, rop), i32(dw, dh), head, bits)
const text = (x, y, string, advance, options = 0, box = [0, 0, 0, 0]) => rec(84, bounds, u32(1), f32(1, 1), i32(x, y), u32(string.length, 76, options), i32(...box), u32(76 + string.length * 2), Buffer.from(string, 'utf16le'), i32(...Array(string.length).fill(advance)))
const font = (n, height, angle = 0) => Buffer.concat([rec(82, u32(n), i32(height, 0, angle, angle, 400), Buffer.alloc(8), Buffer.alloc(64, Buffer.from('Arial\0', 'utf16le')), Buffer.alloc(228)), select(n)])

const wrec = (type, ...parts) => { const body = Buffer.concat(parts); return Buffer.concat([u32(3 + body.length / 2), u16(type), body]) }
const wmf = (box, ...records) => {
  const body = Buffer.concat([...records, wrec(0)]), head = Buffer.concat([u16(1, 9, 0x300), u32(9 + body.length / 2), u16(9), u32(100), u16(0)])
  return Buffer.concat([...box ? [u32(0x9ac6cdd7), i16(0, ...box, 96, 0, 0, 0)] : [], head, body])
}

/** Draws a metafile on white: at(x, y) as '#rrggbb', box(color) as [left, top, right, bottom], box() that of everything. */
function draw(file, w = 100, h = 100, budget = metafileBudget()) {
  const canvas = createCanvas(w, h), ctx = canvas.getContext('2d')
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, w, h)
  readMetafile(file, createCanvas, budget).play(ctx, w, h)
  const { data } = ctx.getImageData(0, 0, w, h), at = (x, y) => '#' + Buffer.from(data.subarray((y * w + x) * 4, (y * w + x) * 4 + 3)).toString('hex')
  return { at, box: color => { let b = null; for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (color ? at(x, y) === color : at(x, y) !== WHITE) b = b ? [Math.min(b[0], x), b[1], Math.max(b[2], x), y] : [x, y, x, y]; return b } }
}
const RED = '#ff0000', BLUE = '#0000ff', WHITE = '#ffffff'

// ---- EMF ----

test('EMF: shapes with pens and brushes, stretched to the box', () => {
  const file = emf(noPen, brush(1, 'ff0000'), rect(10, 20, 30, 50), noBrush, pen(2, '0000ff'), rect(60, 60, 90, 80))
  assert.deepEqual([draw(file).box(RED), draw(file).box(BLUE)], [[10, 20, 29, 49], [60, 60, 90, 80]])
  assert.deepEqual(draw(file, 200, 100).box(RED), [20, 20, 59, 49])
  assert.deepEqual(draw(emf(pen(1, 'ff0000', 9, 0x10200), rec(27, i32(10, 50)), rec(54, i32(90, 50)))).at(50, 53), RED) // MOVETOEX, LINETO
  assert.equal(draw(emf(pen(1, 'ff0000', 1, 5), rect(10, 10, 90, 90))).box(RED), null) // PS_NULL
})
test('EMF: fill modes, curves and arcs', () => {
  const twice = Buffer.concat([noPen, brush(1, 'ff0000'), rec(91, bounds, u32(2, 8, 4, 4), i16(10, 10, 90, 10, 90, 90, 10, 90, 30, 30, 70, 30, 70, 70, 30, 70))])
  assert.deepEqual([draw(emf(twice)).at(50, 50), draw(emf(rec(19, u32(2)), twice)).at(50, 50)], [WHITE, RED])
  const pie = (...more) => draw(emf(noPen, brush(1, 'ff0000'), ...more, rec(47, i32(0, 0, 100, 100, 100, 50, 50, 0)))) // from the right counterclockwise to the top
  assert.deepEqual([pie().at(70, 30), pie().at(30, 70), pie(rec(57, u32(2))).at(70, 30), pie(rec(57, u32(2))).at(30, 70)], [RED, WHITE, WHITE, RED])
  assert.deepEqual([pie(rec(17, u32(8)), rec(9, i32(1, -1)), rec(11, i32(1, 1)), rec(12, i32(0, 100))).at(70, 70), pie(rec(17, u32(8)), rec(9, i32(1, -1)), rec(11, i32(1, 1)), rec(12, i32(0, 100))).at(70, 30)], [RED, WHITE]) // flipped with the axes
})
test('EMF: windows, map modes and world transforms', () => {
  const paint = Buffer.concat([noPen, brush(1, 'ff0000')])
  assert.deepEqual(draw(emf(paint, rec(17, u32(8)), rec(9, i32(10, 10)), rec(11, i32(50, 50)), rec(12, i32(50, 0)), rect(0, 0, 4, 10))).box(RED), [50, 0, 69, 49])
  assert.deepEqual(draw(emf(paint, rec(17, u32(3)), rec(12, i32(0, 100)), rect(0, 254, 508, 1270))).box(RED), [0, 50, 19, 89]) // 0.01 mm, y up
  assert.deepEqual(draw(emf(paint, rec(35, f32(2, 0, 0, 1, 10, 0)), rect(0, 0, 20, 10))).box(RED), [10, 0, 49, 9])
  assert.deepEqual(draw(emf(paint, rec(33), rec(36, f32(0, 1, -1, 0, 50, 0), u32(2)), rect(0, 0, 40, 20), rec(34, i32(-1)))).box(RED), [30, 0, 49, 39]) // by 90 degrees
})
test('EMF: paths are filled, and clip until the state is restored', () => {
  const path = Buffer.concat([rec(59), rect(20, 20, 80, 80), rect(40, 40, 60, 60), rec(60)])
  const filled = draw(emf(noPen, brush(1, 'ff0000'), path, rec(62, bounds)))
  assert.deepEqual([filled.box(RED), filled.at(50, 50)], [[20, 20, 79, 79], WHITE])
  const clipped = draw(emf(noPen, brush(1, 'ff0000'), rec(33), path, rec(67, u32(1)), rect(0, 0, 100, 50), rec(34, i32(-1)), brush(2, '0000ff'), rect(0, 90, 100, 100)))
  assert.deepEqual([clipped.box(RED), clipped.box(BLUE)], [[20, 20, 79, 49], [0, 90, 99, 99]])
})
test('EMF: text keeps its spacing, box and angle', () => {
  const file = more => emf(font(1, -20), rec(24, rgb('ff0000')), rec(25, rgb('0000ff')), more)
  assert.deepEqual(draw(file(text(10, 10, '  ', 15))).box(BLUE)?.filter((_, i) => i % 2 === 0), [10, 39]) // the background is as wide as the advances
  assert.deepEqual(draw(file(Buffer.concat([rec(18, u32(1)), text(10, 10, '  ', 15, 2, [50, 60, 70, 80])]))).box(BLUE), [50, 60, 69, 79]) // ETO_OPAQUE
  const letters = (...more) => draw(emf(rec(18, u32(1)), rec(24, rgb('ff0000')), ...more)).box(RED)
  const [l, t, r, b] = letters(font(1, -20), text(10, 30, 'HHH', 20)), up = letters(font(1, -20, 900), text(30, 90, 'HHH', 20))
  assert.ok(l >= 10 && l < 14 && r > 60 && r < 70 && t > 30 && b < 52, `${[l, t, r, b]}`)
  assert.ok(up[3] - up[1] > 48 && up[2] - up[0] < 20 && up[3] < 90, `${up}`)
})
test('EMF: bitmaps, masks and transparency', () => {
  const two = dib(1, 2, 24, 'ff000000' + '0000ff00') // bottom row blue, top row red
  assert.deepEqual([draw(emf(stretch(two, 1, 2, 10, 10, 20, 20))).box(RED), draw(emf(stretch(two, 1, 2, 10, 10, 20, 20))).box(BLUE)], [[10, 10, 29, 19], [10, 20, 29, 29]])
  const mask = dib(2, 1, 1, '40000000', ['000000', 'ffffff']), image = dib(2, 1, 4, '10000000', ['000000', 'ff0000']) // left half opaque
  const masked = draw(emf(noPen, brush(1, '0000ff'), rect(0, 0, 100, 100), stretch(mask, 2, 1, 0, 0, 100, 50, 0x8800c6), stretch(image, 2, 1, 0, 0, 100, 50, 0xee0086)))
  assert.deepEqual([masked.at(20, 20), masked.at(80, 20)], [RED, BLUE])
  const [head, bits] = dib(1, 1, 32, '00007f7f'), blend = draw(emf(rec(114, bounds, i32(0, 0, 100, 100), Buffer.from([0, 0, 255, 1]), i32(0, 0), f32(1, 0, 0, 1, 0, 0), u32(0, 0, 108, head.length, 108 + head.length, 4), i32(1, 1), head, bits)))
  assert.match(blend.at(50, 50), /^#ff(7f|80|81)(7f|80|81)$/)
})
test('EMF: hatched and bitmap brushes', () => {
  const hatch = draw(emf(noPen, rec(25, rgb('0000ff')), rec(39, u32(1, 2), rgb('ff0000'), u32(0)), select(1), rect(0, 0, 80, 80)))
  assert.deepEqual([hatch.at(5, 3), hatch.at(5, 4), hatch.at(5, 11)], [RED, BLUE, RED])
  const [head, bits] = dib(2, 1, 1, '80000000', ['123456', '654321']) // a monochrome brush takes the text and background colours
  const mono = draw(emf(noPen, rec(24, rgb('ff0000')), rec(25, rgb('0000ff')), rec(93, u32(1, 0, 32, head.length, 32 + head.length, 4), head, bits), select(1), rect(0, 0, 80, 80)))
  assert.deepEqual([mono.at(10, 10), mono.at(11, 10)], [BLUE, RED])
})

// ---- WMF ----

test('WMF: placeable or not, y up, and the lowest free object number', () => {
  const window = [wrec(0x20b, i16(100, 0)), wrec(0x20c, i16(-100, 100))] // origin and extent, y before x
  const records = [...window, wrec(0x2fa, i16(5, 0, 0), rgb('000000')), wrec(0x12d, i16(0)), wrec(0x2fc, i16(0), rgb('0000ff'), i16(0)), wrec(0x1f0, i16(1)), wrec(0x2fc, i16(0), rgb('ff0000'), i16(0)), wrec(0x12d, i16(1)),
    wrec(0x324, i16(4, 10, 90, 30, 90, 30, 50, 10, 50))]
  for (const box of [[0, 0, 50, 50], null]) assert.deepEqual(draw(wmf(box, ...records)).box(RED), [10, 10, 29, 49])
})
test('WMF: text in a code page', () => {
  const body = Buffer.concat([wrec(0x20b, i16(0, 0)), wrec(0x20c, i16(100, 100)), wrec(0x102, i16(1)), wrec(0x209, rgb('ff0000')), wrec(0x2fb, i16(-20, 0, 0, 0, 400), Buffer.from([0, 0, 0, 128, 0, 0, 0, 0]), Buffer.alloc(32, 'Arial\0')), wrec(0x12d, i16(0)), wrec(0xa32, i16(20, 10, 4, 0), Buffer.from([0x93, 0xfa, 0x96, 0x7b]), i16(10, 20, 10, 20))])
  const [l, , r] = draw(wmf([0, 0, 100, 100], body)).box() // thin strokes may have no pixel in the pure colour
  assert.ok(l >= 10 && l < 20 && r > 45 && r < 62, `${l} ${r}`) // two characters, 30 px apart
})

// ---- Bad input ----

test('bad metafiles are left out or drawn in part, in a bounded time', () => {
  for (const bytes of [Buffer.alloc(0), Buffer.from('hello, this is not a picture at all'), wmf(null), wmf([0, 0, 0, 0]), emf().subarray(0, 60)]) assert.equal(readMetafile(bytes, createCanvas, metafileBudget()), null)
  const red = Buffer.concat([noPen, brush(1, 'ff0000'), rect(0, 0, 50, 50)]), wrong = [
    rec(86, bounds, u32(0xffffffff), i16(1, 2)), rec(91, bounds, u32(0xffffffff, 0xffffffff, 0xffffffff)), rec(84, bounds, u32(1), f32(1, 1), i32(0, 0), u32(0xffffffff, 0xfffffff0, 0), bounds, u32(0xfffffff0)), rec(37), rec(34, i32(-9)),
    rec(35, f32(NaN, Infinity, 0, 0, 0, 0)), stretch(dib(0x7fffffff, 0x7fffffff, 32, '00'), 1, 1, 0, 0, 9, 9), stretch(dib(30000, 30000, 1, '00'), 1, 1, 0, 0, 9, 9), rec(75, u32(0xffffffff, 1)), rec(118, bounds, u32(9, 0xffffffff, 0)), rec(0x7fffffff)
  ]
  assert.deepEqual(draw(emf(...wrong, red)).box(RED), [0, 0, 49, 49])
  const whole = emf(red, rect(50, 50, 100, 100))
  assert.deepEqual(draw(whole.subarray(0, whole.length - 30)).box(RED), [0, 0, 49, 49])
  assert.deepEqual(draw(emf(red, u32(43, 0), red)).box(RED), [0, 0, 49, 49]) // a record without a size
  const budget = { left: 1000 }
  draw(emf(red, ...Array(5000).fill(rect(0, 0, 100, 100))), 100, 100, budget)
  assert.ok(budget.left < 0 && budget.left > -10)
})

test('wide pens, large letters and clipping count as much as they cost', () => {
  const zigzag = polygon(...Array.from({ length: 2000 }, (_, i) => [i % 2 ? 100 : 0, i % 100]).flat())
  const clip = Buffer.concat([rec(33), rec(59), rect(0, 0, 99, 99), rec(60), rec(67, u32(1)), rect(0, 0, 9, 9), rec(34, i32(-1))])
  for (const [name, records] of Object.entries({
    pens: [noBrush, pen(1, 'ff0000', 60), ...Array(3000).fill(zigzag)], letters: [font(1, -100), ...Array(3000).fill(text(0, 0, 'W'.repeat(200), 1))], clips: Array(30000).fill(clip)
  })) {
    const start = performance.now()
    draw(emf(...records), 1500, 1500)
    assert.ok(performance.now() - start < 20000, `${name}: ${Math.round(performance.now() - start)} ms`)
  }
})

test('a workbook with an EMF picture', async () => {
  const xml = (name, body) => `<${name} xmlns:r="r">${body}</${name}>`, rels = (type, target) => `<Relationships><Relationship Id="rId1" Type="x/${type}" Target="${target}"/></Relationships>`
  const book = zip({
    '_rels/.rels': rels('officeDocument', 'xl/workbook.xml'), 'xl/workbook.xml': xml('workbook', '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>'), 'xl/_rels/workbook.xml.rels': rels('worksheet', 'worksheets/sheet1.xml'),
    'xl/worksheets/sheet1.xml': xml('worksheet', '<sheetData/><drawing r:id="rId1"/>'), 'xl/worksheets/_rels/sheet1.xml.rels': rels('drawing', '../drawings/drawing1.xml'),
    'xl/drawings/drawing1.xml': xml('wsDr', '<oneCellAnchor><from><col>0</col><colOff>0</colOff><row>0</row><rowOff>0</rowOff></from><ext cx="952500" cy="952500"/><pic><blipFill><blip r:embed="rId1"/><srcRect l="50000"/></blipFill><spPr><prstGeom prst="rect"/></spPr></pic></oneCellAnchor>'),
    'xl/drawings/_rels/drawing1.xml.rels': rels('image', '../media/image1.emf'), 'xl/media/image1.emf': emf(noPen, brush(1, 'ff0000'), rect(75, 0, 100, 100))
  })
  const image = await loadImage(await sheetToPng(book, { scale: 1 })), ctx = createCanvas(image.width, image.height).getContext('2d')
  ctx.drawImage(image, 0, 0)
  assert.deepEqual([25, 75].map(x => [...ctx.getImageData(x, 30, 1, 1).data.subarray(0, 3)].join()), ['255,255,255', '255,0,0']) // the left half is cropped
})
