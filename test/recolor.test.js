import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas, loadImage } from '@napi-rs/canvas'
import { sheetToPng } from '../src/index.js'
import { readTheme } from '../src/drawing.js'
import { readRecolor, recolor } from '../src/recolor.js'
import { parseXml } from '../src/xml.js'

const srgb = (hex, more = '') => `<srgbClr val="${hex}">${more}</srgbClr>`
/** The colours [r, g, b, a] become with the effects of a blip. */
const apply = (xml, ...colors) => {
  const canvas = createCanvas(colors.length, 1), ctx = canvas.getContext('2d'), data = ctx.createImageData(colors.length, 1)
  data.data.set(colors.flatMap(c => [...c, 255].slice(0, 4)))
  ctx.putImageData(data, 0, 0)
  const { effects } = readRecolor(parseXml(`<blip>${xml}</blip>`), readTheme(null)), out = recolor(canvas, effects, createCanvas).getContext('2d').getImageData(0, 0, colors.length, 1).data
  return colors.map((_, i) => [...out.slice(i * 4, i * 4 + 4)])
}
const same = (xml, pairs) => apply(xml, ...pairs.map(p => p[0])).forEach((got, i) => pairs[i][1].forEach((v, k) => assert.ok(Math.abs(v - got[k]) <= 1, `${xml} ${pairs[i][0]}: ${got}, Excel: ${pairs[i][1]}`)))
const gray = v => [v, v, v]

// The results are the colours in pictures of Excel for Mac 16.94.
test('brightness and contrast', () => {
  same('<lum bright="40000"/>', [[gray(0), gray(102)], [gray(128), gray(230)], [[200, 100, 50], [255, 202, 152]]])
  same('<lum bright="-40000"/>', [[gray(255), gray(153)], [[180, 120, 240], [78, 18, 138]]])
  same('<lum contrast="40000"/>', [[gray(64), gray(22)], [gray(192), gray(235)], [[180, 120, 240], [215, 115, 255]]])
  same('<lum contrast="-40000"/>', [[gray(0), gray(51)], [gray(255), gray(204)]])
  same('<lum contrast="100000"/>', [[gray(96), gray(0)], [gray(128), gray(255)]])
  same('<lum bright="70000" contrast="-70000"/>', [[gray(0), gray(205)], [gray(128), gray(244)]])
  same('<lum bright="-20000" contrast="40000"/>', [[gray(96), gray(7)], [gray(208), gray(194)]])
})

test('greyscale, black and white, two colours', () => {
  same('<grayscl/>', [[[255, 0, 0], gray(54)], [[0, 255, 0], gray(182)], [[0, 0, 255], gray(18)]])
  same('<biLevel thresh="50000"/>', [[gray(112), gray(0)], [gray(128), gray(255)], [[120, 135, 128], gray(255)], [[160, 95, 128], gray(0)]])
  same(`<duotone>${srgb('1F4E79')}${srgb('FFFFFF')}</duotone>`, [[gray(0), [31, 78, 121]], [[255, 0, 0], [79, 116, 149]], [gray(255), gray(255)]])
  same(`<duotone><prstClr val="black"/>${srgb('4472C4', '<tint val="45000"/><satMod val="400000"/>')}</duotone>`, [[gray(255), [153, 183, 255]]])
  same('<grayscl/><lum bright="20000" contrast="20000"/>', [[gray(64), gray(106)]])
})

test('one colour becomes another or none, only where it is exactly that colour', () => {
  same(`<clrChange><clrFrom>${srgb('FF0000')}</clrFrom><clrTo>${srgb('0000FF')}</clrTo></clrChange>`, [[[255, 0, 0], [0, 0, 255]], [[250, 0, 0], [250, 0, 0]]])
  assert.equal(apply(`<clrChange><clrFrom>${srgb('FFFFFF')}</clrFrom><clrTo>${srgb('FFFFFF', '<alpha val="0"/>')}</clrTo></clrChange>`, [255, 255, 255], [254, 255, 255]).map(c => c[3]).join(), '0,255')
})

test('odd values do no harm, and nothing to do is nothing', () => {
  const read = xml => readRecolor(parseXml(`<blip>${xml}</blip>`), readTheme(null))
  assert.deepEqual(read('<duotone/><clrChange/><lum/><lum bright="x"/><unknown/>'), { alpha: 1, effects: [] })
  assert.deepEqual(readRecolor(undefined, readTheme(null)), { alpha: 1, effects: [] })
  assert.equal(read('<alphaModFix amt="50%"/>').alpha, 0.5)
  assert.ok(read('<grayscl/>'.repeat(1000)).effects.length < 20)
})

test('pictures of a sheet are drawn with their effects', async () => {
  const image = await loadImage(await sheetToPng(await readFile(new URL('samples/picture-effects.xlsx', import.meta.url)), { scale: 1 })), ctx = createCanvas(image.width, image.height).getContext('2d')
  ctx.drawImage(image, 0, 0)
  // The first patch of each picture is black; they stand 170 x 130 px apart.
  const at = i => [...ctx.getImageData(20 + 170 * (i % 6), 20 + 130 * Math.floor(i / 6), 1, 1).data.slice(0, 3)]
  for (const [i, v] of [[0, 0], [1, 127], [2, 204], [4, 102], [19, 0], [30, 25]]) at(i).forEach(c => assert.ok(Math.abs(c - v) <= 2, `picture ${i}: ${at(i)}`))
})
