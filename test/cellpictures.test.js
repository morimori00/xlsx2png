import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { sheetToPng } from '../src/index.js'
import { drawCellPicture, readCellPictures } from '../src/cellpictures.js'
import { readWorkbook } from '../src/xlsx.js'

const sample = name => readFile(new URL(`samples/${name}.xlsx`, import.meta.url))
/** Where a picture of pw x ph px comes to lie in a cell with 100 x 50 px inside of its lines: [x, y, w, h]. */
const place = (pw, ph, picture, align = { h: 'general', v: 'bottom' }) => {
  let box
  const ctx = { save() {}, beginPath() {}, rect() {}, clip() {}, restore() {}, drawImage: (_, ...at) => { box = at } }
  drawCellPicture(ctx, { sizing: 0, ...picture, source: { image: { width: pw, height: ph } } }, { x: -1, y: -1, w: 101, h: 51, style: { align } })
  return box
}

// As in pictures of Excel for Mac 16.94.
test('a picture fits into its cell, small ones too, and goes where the text would', () => {
  assert.deepEqual(place(10, 10), [0, 0, 50, 50])
  assert.deepEqual(place(400, 100), [0, 25, 100, 25])
  assert.deepEqual(place(10, 10, {}, { h: 'center', v: 'bottom' }), [25, 0, 50, 50])
  assert.deepEqual(place(10, 10, {}, { h: 'right', v: 'top' }), [50, 0, 50, 50])
  assert.deepEqual(place(400, 100, {}, { h: 'general', v: 'center' }), [0, 12.5, 100, 25])
})

test('the sizes of IMAGE(): fill, own size, given size', () => {
  const middle = { h: 'center', v: 'center' }
  assert.deepEqual(place(10, 40, { sizing: 1 }), [0, 0, 100, 50])
  assert.deepEqual(place(20, 10, { sizing: 2 }, middle), [40, 20, 20, 10])
  assert.deepEqual(place(10, 10, { sizing: 3, width: 60, height: 40 }, middle), [20, 5, 60, 40])
  assert.deepEqual(place(20, 10, { sizing: 3, width: 40 }, middle), [30, 15, 40, 20])
  assert.deepEqual(place(20, 10, { sizing: 3, height: 40 }, middle), [10, 5, 80, 40])
  assert.deepEqual(place(400, 300, { sizing: 2 }, { h: 'right', v: 'top' }), [0, -250, 400, 300])
})

test('pictures replace the error of their cell, and stop the text of their neighbours', async () => {
  const { cells, blockers } = await (await readWorkbook(await sample('pictures-in-cells'))).sheet(0), at = (r, c) => cells.find(x => x.r === r && x.c === c)
  assert.equal(at(0, 0).text, ''); assert.match(at(0, 0).picture.path, /image1\.png$/); assert.match(at(0, 3).picture.path, /image4\.png$/)
  assert.equal(at(0, 0).picture.source, at(1, 0).picture.source)
  assert.ok(blockers.some(b => b.r === 5 && b.c === 5))
  const web = (await (await readWorkbook(await sample('image-function'))).sheet(0)).cells
  assert.deepEqual([0, 4, 8, 12, 20, 24].map(i => { const { sizing, width, height } = web[i].picture; return [sizing, width, height] }),
    [[0, undefined, undefined], [1, undefined, undefined], [2, undefined, undefined], [3, 60, 40], [3, 30, undefined], [3, undefined, 30]])
  for (const name of ['pictures-in-cells', 'image-function']) assert.ok((await sheetToPng(await sample(name), { scale: 1 })).length > 2000)
})

test('missing and odd parts give no pictures', async () => {
  const type = t => ({ type: t, path: t }), read = parts => ({ read: async p => parts[p] ?? null, relations: async () => [] })
  assert.equal((await readCellPictures([], read({}))).size, 0)
  const parts = { sheetMetadata: '<metadata><valueMetadata><bk><rc t="1" v="9"/></bk><bk/></valueMetadata></metadata>', rdRichValue: '<rvData><rv s="7"><v>x</v></rv></rvData>' }
  assert.equal((await readCellPictures(Object.keys(parts).map(type), read(parts))).size, 0)
})
