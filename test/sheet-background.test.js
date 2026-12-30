import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas, loadImage } from '@napi-rs/canvas'
import { sheetToPng } from 'xlsx2png'
import { zip } from './zip.js'

/** 10 x 6 px: red, with a blue pixel at the top left and the right half clear if `clear`. */
const tile = clear => {
  const canvas = createCanvas(10, 6), ctx = canvas.getContext('2d')
  ctx.fillStyle = '#ff0000'
  ctx.fillRect(0, 0, clear ? 5 : 10, 6)
  ctx.fillStyle = '#0000ff'
  ctx.fillRect(0, 0, 1, 1)
  return canvas.toBuffer('image/png')
}
const rel = (id, type, target, more = '') => `<Relationship Id="${id}" Type="http://x/relationships/${type}" Target="${target}" ${more}/>`
const picture = rel('p1', 'image', '../media/a.png')
/** Two rows of 20 px and two columns of 64 px; B2 has a white fill. */
const book = ({ element = '<picture r:id="p1"/>', rels = picture, image = tile(), grid = 0 } = {}) => zip({
  '_rels/.rels': `<Relationships>${rel('a', 'officeDocument', 'xl/workbook.xml')}</Relationships>`,
  'xl/workbook.xml': '<workbook><sheets><sheet name="S" r:id="r1"/></sheets></workbook>',
  'xl/_rels/workbook.xml.rels': `<Relationships>${rel('r1', 'worksheet', 'worksheets/s.xml')}${rel('r2', 'styles', 'styles.xml')}</Relationships>`,
  'xl/styles.xml': '<styleSheet><fills><fill/><fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill></fills><cellXfs><xf/><xf fillId="1"/></cellXfs></styleSheet>',
  'xl/worksheets/s.xml': `<worksheet><sheetViews><sheetView showGridLines="${grid}"/></sheetViews><sheetData><row r="2"><c r="B2" s="1"/></row></sheetData>${element}</worksheet>`,
  'xl/worksheets/_rels/s.xml.rels': `<Relationships>${rels}</Relationships>`, 'xl/media/a.png': image
})
/** Colour at a position counted from the top left corner of A1. */
const draw = async (data, scale = 1) => {
  const image = await loadImage(Buffer.from(await sheetToPng(data, { scale }))), ctx = createCanvas(image.width, image.height).getContext('2d')
  ctx.drawImage(image, 0, 0)
  return (x, y) => '#' + [...ctx.getImageData((x + 1) * scale, (y + 1) * scale, 1, 1).data.subarray(0, 3)].map(v => v.toString(16).padStart(2, '0')).join('')
}

test('the picture is repeated from A1 on, one pixel to one', async () => {
  const at = await draw(book())
  for (const [x, y] of [[0, 0], [10, 0], [0, 6], [50, 18], [120, 12]]) assert.equal(at(x, y), '#0000ff', `${x}, ${y}`)
  for (const [x, y] of [[1, 0], [9, 5], [11, 1], [128, 19]]) assert.equal(at(x, y), '#ff0000', `${x}, ${y}`)
  assert.equal(at(-1, 5), '#ffffff', 'the margin stays white')
  assert.equal((await draw(book(), 4))(55, 9), '#ff0000')
})

test('fills and gridlines are drawn over it', async () => {
  const at = await draw(book({ grid: 1 }))
  assert.equal(at(70, 30), '#ffffff')
  assert.deepEqual([at(64, 5), at(5, 20), at(5, 5)], ['#d4d4d4', '#d4d4d4', '#ff0000'])
})

test('clear parts of the picture are white', async () => {
  const at = await draw(book({ image: tile(true) }))
  assert.deepEqual([at(3, 3), at(7, 3)], ['#ff0000', '#ffffff'])
})

test('missing, broken and linked pictures are left out', async () => {
  const bad = {
    'no element': { element: '' }, 'no id': { element: '<picture/>' }, 'unknown id': { element: '<picture r:id="p9"/>' },
    'relationship without id': { element: '<picture/>', rels: '<Relationship Type="http://x/relationships/image" Target="../media/a.png"/>' },
    'missing part': { rels: rel('p1', 'image', '../media/b.png') }, 'not an image part': { rels: rel('p1', 'table9', '../media/a.png') },
    linked: { rels: rel('p1', 'image', 'http://localhost/a.png', 'TargetMode="External"') },
    'not a picture': { image: 'text' }, empty: { image: '' }, 'cut off': { image: tile().subarray(0, 30) }
  }
  for (const [name, options] of Object.entries(bad)) assert.equal((await draw(book(options)))(5, 5), '#ffffff', name)
})

test('sample: every sheet has its background', async () => {
  const file = await readFile(new URL('samples/sheet-background.xlsx', import.meta.url))
  for (const sheet of [0, 1, 2, 3]) {
    const image = await loadImage(Buffer.from(await sheetToPng(file, { sheet, scale: 1 }))), ctx = createCanvas(300, 200).getContext('2d')
    ctx.drawImage(image, 0, 0)
    // The circles of the first two tiles in the second row.
    for (const x of [77, 177]) assert.deepEqual([...ctx.getImageData(x, 77, 1, 1).data], [169, 209, 142, 255], `sheet ${sheet}, ${x}`)
  }
})
