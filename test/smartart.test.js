import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas, loadImage } from '@napi-rs/canvas'
import { shapeColor } from '../src/color.js'
import { sheetToPng } from '../src/index.js'
import { readWorkbook } from '../src/xlsx.js'
import { parseXml } from '../src/xml.js'
import { zip } from './zip.js'

const rels = list => `<Relationships>${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="t/${type}" Target="${target}"/>`).join('')}</Relationships>`
const at = (tag, c, r) => `<x:${tag}><x:col>${c}</x:col><x:row>${r}</x:row></x:${tag}>`
const frame = (id = 'data') => `<x:twoCellAnchor>${at('from', 0, 0)}${at('to', 4, 5)}<x:graphicFrame><x:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></x:xfrm><a:graphic><a:graphicData uri="u/diagram"><g:relIds r:dm="${id}" r:lo="lo"/></a:graphicData></a:graphic></x:graphicFrame></x:twoCellAnchor>`
const xfrm = (x, y, w, h, more = '') => `<a:xfrm ${more}><a:off x="${x * 9525}" y="${y * 9525}"/><a:ext cx="${w * 9525}" cy="${h * 9525}"/></a:xfrm>`
const RED = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>', BLUE = RED.replace('FF0000', '0000FF')
const shape = (place, props, more = '') => `<s:sp><s:spPr>${place}<a:prstGeom prst="rect"/>${props}</s:spPr>${more}</s:sp>`
const text = (t, place = '') => `<s:txBody><a:bodyPr/><a:p><a:r><a:t>${t}</a:t></a:r></a:p></s:txBody>${place && place.replaceAll('a:xfrm', 's:txXfrm')}`

/** A book with one diagram whose stored drawing has these shapes. The sheet is 256x100 px and shows no gridlines. */
const book = (shapes, { data = '<g:bg/><g:whole/>', relId = 'dr', frames = frame(), parts = {} } = {}) => zip({
  '_rels/.rels': rels([['w', 'officeDocument', 'wb.xml']]), '_rels/wb.xml.rels': rels([['s', 'worksheet', 's.xml']]),
  'wb.xml': '<workbook><sheets><sheet name="S" r:id="s"/></sheets></workbook>',
  's.xml': '<worksheet><sheetViews><sheetView showGridLines="0"/></sheetViews><sheetData/></worksheet>',
  '_rels/s.xml.rels': rels([['d', 'drawing', 'drawings/d.xml']]), 'drawings/d.xml': `<x:wsDr>${frames}</x:wsDr>`,
  'drawings/_rels/d.xml.rels': rels([['data', 'diagramData', '../diagrams/data.xml'], ['dr', 'diagramDrawing', '../diagrams/drawing.xml']]),
  'diagrams/data.xml': `<g:dataModel><g:ptLst/>${data}<g:extLst><a:ext uri="other"/><a:ext uri="u"><s:dataModelExt relId="${relId}"/></a:ext></g:extLst></g:dataModel>`,
  'diagrams/drawing.xml': `<s:drawing><s:spTree><s:nvGrpSpPr/><s:grpSpPr/>${shapes}</s:spTree></s:drawing>`, ...parts
})
const read = async (...args) => (await (await readWorkbook(book(...args))).sheet(0)).shapes[0]
async function pixels(data) {
  const image = await loadImage(Buffer.from(await sheetToPng(data, { scale: 1 }))), ctx = createCanvas(image.width, image.height).getContext('2d')
  ctx.drawImage(image, 0, 0)
  return (x, y) => [...ctx.getImageData(x, y, 1, 1).data.subarray(0, 3)].map(n => n.toString(16).padStart(2, '0')).join('')
}
async function warnings(run) {
  const { warn } = console, list = []
  console.warn = message => list.push(message)
  try { await run() } finally { console.warn = warn }
  return list
}

test('draws the stored drawing at its own size, on the background of the diagram', async () => {
  const data = `<g:bg>${BLUE}</g:bg><g:whole><a:ln w="38100">${RED}</a:ln></g:whole>`
  const at = await pixels(book(shape(xfrm(20, 30, 40, 20), RED) + shape(xfrm(-5, 80, 400, 10), RED), { data }))
  assert.deepEqual([at(21, 31), at(59, 49), at(19, 40), at(61, 40), at(40, 28), at(40, 52), at(3, 85)], ['ff0000', 'ff0000', '0000ff', '0000ff', '0000ff', '0000ff', 'ff0000'])
  assert.deepEqual([at(0, 50), at(100, 0), at(100, 5)], ['ff0000', 'ff0000', '0000ff'], 'outline of the whole diagram')
})

test('text has a box of its own, and its angle is added to that of the shape', async () => {
  const s = await read(shape(xfrm(0, 0, 40, 80, 'rot="16200000"'), RED, `<s:style><a:lnRef idx="1"><a:srgbClr val="00FF00"/></a:lnRef><a:fontRef idx="minor"><a:srgbClr val="00FF00"/></a:fontRef></s:style>${text('level', xfrm(-20, 20, 80, 30, 'rot="5400000"'))}`)
    + shape(xfrm(0, 0, 40, 80, 'flipV="1"'), RED, text('flipped', xfrm(1, 2, 3, 4, 'rot="10800000"'))) + shape(xfrm(10, 0, 40, 80, 'rot="600000"'), RED, text('plain')))
  assert.deepEqual(s.kids.map(k => [k.box, k.rotation % 360, k.fill, k.text[0]?.runs[0].text]), [
    [[0, 0, 40, 80], 270, '#ff0000', undefined], [[-20, 20, 80, 30], 0, null, 'level'],
    [[0, 0, 40, 80], 0, '#ff0000', undefined], [[1, 2, 3, 4], 180, null, 'flipped'], [[10, 0, 40, 80], 10, '#ff0000', 'plain']
  ])
  assert.deepEqual([s.kids[1].line, s.kids[1].text[0].runs[0].font.color], [null, '#00ff00'])
})

test('a picture as the fill of a shape', async () => {
  const canvas = createCanvas(40, 20), ctx = canvas.getContext('2d')
  ctx.fillStyle = '#ff0000'
  ctx.fillRect(0, 0, 20, 20)
  const fill = inner => `<a:blipFill><a:blip r:embed="p"/>${inner}</a:blipFill>`
  const parts = { 'diagrams/_rels/drawing.xml.rels': rels([['p', 'image', '../media/p.png']]), 'media/p.png': canvas.toBuffer('image/png') }
  const shapes = shape(xfrm(0, 0, 40, 40), fill('')) + shape(xfrm(50, 0, 40, 40), fill('<a:srcRect l="50000"/>')) + shape(xfrm(100, 0, 40, 40), fill('<a:stretch><a:fillRect l="-50000" r="-50000"/></a:stretch>'))
  const s = await read(shapes, { parts })
  assert.deepEqual(s.kids.map(k => k.crop), [[0, 0, 0, 0], [0.5, 0, 0, 0], [0.25, 0, 0.25, 0]])
  const at = await pixels(book(shapes, { parts }))
  assert.deepEqual([at(10, 20), at(30, 20), at(60, 20), at(105, 20), at(130, 20)], ['ff0000', 'ffffff', 'ffffff', 'ff0000', 'ffffff'])
})

test('without a stored drawing a diagram is left out with one warning', async () => {
  for (const options of [{ relId: 'gone' }, { relId: 'lo' }, { frames: frame('gone') + frame() + frame('gone'), relId: '' }, { data: '', parts: { 'diagrams/drawing.xml': '<other/>' } }]) {
    const list = await warnings(async () => assert.equal((await pixels(book(shape(xfrm(0, 0, 90, 90), RED), options)))(40, 40), 'ffffff'))
    assert.deepEqual(list, ['xlsx2png: a SmartArt diagram without a stored drawing is not drawn'])
  }
})

test('a damaged diagram, and more shapes than anyone can see, are left out', async () => {
  const list = await warnings(async () => assert.equal((await pixels(book('', { parts: { 'diagrams/drawing.xml': '<s:drawing><s:spTree>' } })))(40, 40), 'ffffff'))
  assert.deepEqual(list, ['xlsx2png: a damaged SmartArt diagram is not drawn'])
  const many = shape(xfrm(0, 0, 9, 9), RED).repeat(1500), counts = []
  await warnings(async () => { const { shapes } = await (await readWorkbook(book(many, { frames: frame().repeat(20) }))).sheet(0); counts.push(shapes.filter(s => s.kids).length) })
  assert.deepEqual(counts, [13])
})

test('bad values end in a sane default', async () => {
  const bad = '<s:sp/><s:sp><s:spPr/><s:txBody/><s:txXfrm/></s:sp><s:grpSp/><s:unknown/>' + shape('<a:xfrm rot="x"><a:off x="y"/><a:ext cx="1e999" cy="-5"/></a:xfrm>', '<a:blipFill/>', text('t', '<a:xfrm rot="NaN"/>'))
  const at = await pixels(book(`${bad}<s:grpSp><s:grpSpPr>${xfrm(0, 0, 50, 50).replace('</a:xfrm>', '<a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm>')}</s:grpSpPr><s:sp><s:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="50" cy="100"/></a:xfrm>${RED}</s:spPr></s:sp></s:grpSp>`))
  assert.deepEqual([at(10, 40), at(30, 40)], ['ff0000', 'ffffff'])
})

test('colours in steps: offsets of hue and saturation', () => {
  const color = (hex, more) => shapeColor(parseXml(`<f><a:srgbClr val="${hex}">${more}</a:srgbClr></f>`), [])
  const off = (h, s, l) => `<a:hueOff val="${h}"/><a:satOff val="${s}"/><a:lumOff val="${l}"/><a:alphaOff val="0"/>`
  assert.equal(color('00FF00', '<a:satOff val="-20000"/>'), '#19e619') // example of ECMA-376, 20.1.2.3.28, which rounds down
  const near = (a, b) => assert.ok([1, 3, 5].every(i => Math.abs(parseInt(a.slice(i, i + 2), 16) - parseInt(b.slice(i, i + 2), 16)) <= 1), `${a} ${b}`)
  near(color('5B9BD5', off(-6758543, -17419, -11765)), '#70ad47')
  assert.deepEqual([color('ED7D31', off(0, 0, 0)), color('FF0000', off('x', 'y', 0)), color('FFFFFF', off(9e99, 9e99, 0))], ['#ed7d31', '#ff0000', '#ffffff'])
  // As measured in Excel for Mac 16.94: the hue goes all round, and channels end at 0 and 255 before the next step.
  near(color('C04040', '<a:hueOff val="-7200000"/>'), '#4040c0'); near(color('4040C0', '<a:hueMod val="50000"/>'), '#40c040')
  near(color('C04040', '<a:satMod val="150000"/>'), '#e02020'); near(color('C04040', '<a:satMod val="50000"/>'), '#a06060')
  near(color('A5A5A5', off(301176, 11111, -1634)), '#ac976e'); near(color('A5A5A5', off(1204706, 44444, -6536)), '#ac6900') // a grey
  near(color('C04040', '<a:satOff val="-80000"/>'), '#5aa6a6')
  near(color('9BBB59', off(2710599, 100000, -14706)), '#00b400')
})

test('the sample draws all of its diagrams', async () => {
  const data = await readFile(new URL('samples/smartart.xlsx', import.meta.url)), { shapes } = await (await readWorkbook(data)).sheet(0)
  assert.deepEqual(shapes.map(s => [s.kind, s.kids.filter(k => k.text.length).length]), [3, 4, 3, 10, 2, 3, 3, 3, 5].map(n => ['diagram', n]))
  const at = await pixels(data)
  assert.deepEqual([at(40, 80), at(470, 300)], ['4472c4', 'fff2cc'])
})
