import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas, loadImage } from '@napi-rs/canvas'
import { sheetToPng } from '../src/index.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const rels = list => `<Relationships>${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="t/${type}" Target="${target}"/>`).join('')}</Relationships>`
const RED = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>', GREEN = RED.replace('FF0000', '00FF00')
const xy = (tag, x, y) => `<cdr:${tag}><cdr:x>${x}</cdr:x><cdr:y>${y}</cdr:y></cdr:${tag}>`
const rel = (x, y, x2, y2, body) => `<cdr:relSizeAnchor>${xy('from', x, y)}${xy('to', x2, y2)}${body}</cdr:relSizeAnchor>`
const abs = (x, y, w, h, body) => `<cdr:absSizeAnchor>${xy('from', x, y)}<cdr:ext cx="${w * 9525}" cy="${h * 9525}"/>${body}</cdr:absSizeAnchor>`
const sp = (fill, { xfrm = '', id = 2, more = '' } = {}) => `<cdr:sp><cdr:nvSpPr><cdr:cNvPr id="${id}" name="s"/></cdr:nvSpPr><cdr:spPr><a:xfrm ${xfrm}/><a:prstGeom prst="rect"/>${fill}</cdr:spPr>${more}</cdr:sp>`
const frame = (c, id) => `<x:twoCellAnchor><x:from><x:col>${c}</x:col><x:row>0</x:row></x:from><x:to><x:col>${c + 4}</x:col><x:row>5</x:row></x:to><x:graphicFrame><a:graphic><a:graphicData uri="u/chart"><c:chart r:id="${id}"/></a:graphicData></a:graphic></x:graphicFrame></x:twoCellAnchor>`
const chart = '<c:chartSpace><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:pieChart><c:ser><c:idx val="0"/><c:spPr><a:noFill/></c:spPr></c:ser></c:pieChart></c:plotArea></c:chart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:userShapes r:id="us"/></c:chartSpace>'
const picture = (() => { const c = createCanvas(4, 4), ctx = c.getContext('2d'); ctx.fillStyle = '#0000ff'; ctx.fillRect(0, 0, 4, 4); return c.toBuffer('image/png') })()

/** A book with a chart of 256x100 px that has these shapes inside. */
const book = (shapes, { frames = frame(0, 'c'), parts = {} } = {}) => zip({
  '_rels/.rels': rels([['w', 'officeDocument', 'wb.xml']]), '_rels/wb.xml.rels': rels([['s', 'worksheet', 's.xml']]),
  'wb.xml': '<workbook><sheets><sheet name="S" r:id="s"/></sheets></workbook>',
  's.xml': '<worksheet><sheetViews><sheetView showGridLines="0"/></sheetViews><sheetData/></worksheet>',
  '_rels/s.xml.rels': rels([['d', 'drawing', 'd.xml']]), 'd.xml': `<x:wsDr>${frames}</x:wsDr>`, '_rels/d.xml.rels': rels([['c', 'chart', 'c/c.xml'], ['c2', 'chart', 'c/c2.xml']]),
  'c/c.xml': chart, 'c/_rels/c.xml.rels': rels([['us', 'chartUserShapes', '../u/u.xml']]), 'c/c2.xml': chart, 'c/_rels/c2.xml.rels': rels([['us', 'chartUserShapes', '../u/u.xml']]),
  'u/u.xml': `<c:userShapes>${shapes}</c:userShapes>`, 'u/_rels/u.xml.rels': rels([['p', 'image', '../p.png']]), 'p.png': picture, ...parts
})
/** Colours of the picture, and the warnings. */
async function pixels(...args) {
  const { warn } = console, warnings = []
  console.warn = message => warnings.push(message)
  try {
    const image = await loadImage(Buffer.from(await sheetToPng(book(...args), { scale: 1 }))), ctx = createCanvas(image.width, image.height).getContext('2d')
    ctx.drawImage(image, 0, 0)
    return { warnings, at: (x, y) => [...ctx.getImageData(x, y, 1, 1).data.subarray(0, 3)].map(n => n.toString(16).padStart(2, '0')).join('') }
  } finally { console.warn = warn }
}

test('a relative anchor gives both corners as fractions of the chart', async () => {
  const { at, warnings } = await pixels(rel(0.25, 0.2, 0.5, 0.6, sp(RED)))
  assert.deepEqual([at(65, 21), at(126, 58), at(62, 40), at(130, 40), at(100, 18), at(100, 62)], ['ff0000', 'ff0000', 'ffffff', 'ffffff', 'ffffff', 'ffffff'])
  assert.deepEqual(warnings, [])
})

test('an absolute anchor gives a corner and a size; later shapes lie on top', async () => {
  const { at } = await pixels(abs(0.5, 0.5, 40, 20, sp(RED)) + abs(0.5, 0.5, 20, 20, sp(GREEN)))
  assert.deepEqual([at(129, 51), at(150, 51), at(166, 68), at(170, 60), at(150, 72)], ['00ff00', 'ff0000', 'ff0000', 'ffffff', 'ffffff'])
})

test('groups, and shapes that Excel wraps in alternate content', async () => {
  const xfrm = (x, w, more = '') => `<a:xfrm><a:off x="${x}" y="0"/><a:ext cx="${w}" cy="10"/>${more}</a:xfrm>`
  const member = (x, fill) => `<cdr:sp><cdr:spPr>${xfrm(x, 10)}<a:prstGeom prst="rect"/>${fill}</cdr:spPr></cdr:sp>`
  const group = `<cdr:grpSp><cdr:grpSpPr>${xfrm(0, 40, '<a:chOff x="0" y="0"/><a:chExt cx="40" cy="10"/>')}</cdr:grpSpPr>${member(0, RED)}${member(30, GREEN)}</cdr:grpSp>`
  const { at } = await pixels(rel(0, 0, 1, 0.5, group) + `<mc:AlternateContent><mc:Choice>${rel(0, 0.6, 0.5, 1, sp(RED))}</mc:Choice><mc:Fallback>${rel(0.5, 0.6, 1, 1, sp(RED))}</mc:Fallback></mc:AlternateContent>`)
  assert.deepEqual([at(32, 25), at(128, 25), at(224, 25), at(64, 80), at(192, 80)], ['ff0000', 'ffffff', '00ff00', 'ff0000', 'ffffff'])
})

test('pictures, and pictures as fills, come from the relationships of the drawing in the chart', async () => {
  const pic = '<cdr:pic><cdr:blipFill><a:blip r:embed="p"/></cdr:blipFill><cdr:spPr><a:prstGeom prst="rect"/></cdr:spPr></cdr:pic>'
  const { at } = await pixels(rel(0, 0, 0.25, 0.5, pic) + rel(0.5, 0, 0.75, 0.5, sp('<a:blipFill><a:blip r:embed="p"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>')))
  assert.deepEqual([at(32, 25), at(96, 25), at(160, 25)], ['0000ff', 'ffffff', '0000ff'])
})

test('text of a text box, with its fonts among those of the sheet', async () => {
  const more = '<cdr:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1100"><a:latin typeface="Some Font"/></a:rPr><a:t>Peak</a:t></a:r></a:p></cdr:txBody>'
  const sheet = await (await readWorkbook(book(rel(0, 0, 1, 1, sp(RED, { more }))))).sheet(0), [shape] = sheet.shapes[0].kids
  assert.deepEqual([shape.text[0].runs[0].text, shape.text[0].runs[0].font.size], ['Peak', 11])
  assert.ok(sheet.fonts.has('Some Font'))
})

test('a drawing is drawn once, however many charts name it', async () => {
  const { at } = await pixels(rel(0, 0, 1, 1, sp(RED)), { frames: frame(0, 'c') + frame(4, 'c') + frame(8, 'c2') })
  assert.deepEqual([at(128, 50), at(384, 50), at(640, 50)], ['ff0000', 'ffffff', 'ffffff'])
})

test('missing and broken data does no harm', async () => {
  const odd = rel('x', -5, 1e9, 0.5, sp(RED)) + '<cdr:relSizeAnchor/>' + `<cdr:relSizeAnchor>${xy('from', 0, 0)}${sp(GREEN)}</cdr:relSizeAnchor>` + rel(0, 0, 1, 1, '') + '<cdr:other/>'
  const { at, warnings } = await pixels(odd)
  assert.deepEqual([at(5, 5), at(250, 45), at(128, 55), warnings], ['ff0000', 'ff0000', 'ffffff', []])
  const damaged = await pixels('', { parts: { 'u/u.xml': '<c:userShapes><broken' } })
  assert.deepEqual(damaged.warnings, ['xlsx2png: damaged shapes in a chart are not drawn'])
  assert.deepEqual((await pixels('', { parts: { 'c/_rels/c.xml.rels': rels([]) } })).warnings, [])
})

test('the sample book has a text box, an arrow, an ellipse, a group and a picture in its chart', async () => {
  const sheet = await (await readWorkbook(await readFile(new URL('samples/chart-shapes.xlsx', import.meta.url)))).sheet(0)
  assert.deepEqual(sheet.shapes[0].kids.map(s => s.kind), ['rect', 'line', 'ellipse', 'group', 'rect'])
  assert.ok(sheet.shapes[0].kids[4].picture.length > 0)
})
