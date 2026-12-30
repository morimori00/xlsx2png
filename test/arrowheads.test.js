import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { drawShape, readDrawing, readTheme } from '../src/drawing.js'
import { parseXml } from '../src/xml.js'
import { readWorkbook } from '../src/xlsx.js'

const LINE = 4, END = 100, Y = 50

/** Draws a line of 4 px from (20, 50) to (100, 50) and measures what was drawn. */
const draw = (ends, { lineWidth = LINE, w = END - 20, ...rest } = {}) => {
  const canvas = createCanvas(140, 100), ctx = canvas.getContext('2d')
  drawShape(ctx, { kind: 'line', rotation: 0, line: '#ff0000', lineWidth, head: false, tail: false, ...ends, ...rest }, 20, Y, w, 0)
  const { data } = ctx.getImageData(0, 0, 140, 100), red = (x, y) => data[(y * 140 + x) * 4 + 3] > 127
  const columns = [...Array(140).keys()], rows = [...Array(100).keys()], tall = x => rows.filter(y => red(x, y)).length
  const inked = columns.filter(tall)
  return { red, tall, widest: Math.max(...columns.map(tall)), left: inked[0], right: inked.at(-1) + 1, height: rows.filter(y => columns.some(x => red(x, y))).length }
}
const near = (actual, expected, what, slack = 1) => assert.ok(Math.abs(actual - expected) <= slack, `${what}: ${actual}, expected ${expected}`)

test('width and length follow the line width, each by its own size', () => {
  for (const [w, wide] of [2, 3, 5].entries()) for (const [len, long] of [2, 3, 5].entries()) {
    const { tall, widest, right, red } = draw({ tail: { type: 'triangle', w, len } })
    near(widest, wide * LINE, `width ${w} ${len}`, 2)
    near(right, END, 'tip', 2)
    near(tall(END - long * LINE + 1), wide * LINE, `base ${w} ${len}`, wide)
    assert.equal(tall(END - long * LINE - 2), LINE, 'only the line before the arrowhead')
    assert.ok(red(END - 3, Y - 1))
  }
})

test('thin lines get arrowheads as for 2 pt', () => {
  for (const lineWidth of [0.5, 1, 8 / 3]) near(draw({ tail: { type: 'triangle', w: 2, len: 2 } }, { lineWidth }).widest, 5 * 8 / 3, `${lineWidth} px`, 1.5)
})

test('stealth has a notch, a third of its length deep', () => {
  const { red, tall } = draw({ tail: { type: 'stealth', w: 2, len: 2 } })
  assert.ok(red(END - 19, Y - 9) && !red(END - 19, Y - 4) && red(END - 19, Y - 1))
  near(tall(END - 13), 13, 'behind the notch it is full', 2)
})

test('diamond and oval have their centre on the end of the line', () => {
  const diamond = draw({ tail: { type: 'diamond', w: 2, len: 1 } }), oval = draw({ tail: { type: 'oval', w: 2, len: 1 } })
  for (const [name, { right, widest, tall }] of Object.entries({ diamond, oval })) {
    near(right, END + 6, name)
    near(widest, 20, name, 2)
    near(tall(END), 20, name, 2)
  }
  assert.ok(oval.red(END + 3, Y - 7) && !diamond.red(END + 3, Y - 7))
})

test('the open arrow is two strokes of the line width, whose tip ends with the line', () => {
  for (const [w, wide] of [2.5, 3.5, 5].entries()) {
    const { right, height } = draw({ tail: { type: 'arrow', w, len: 2 } })
    near(right, END, 'tip', 2)
    near(height, (wide + 1) * LINE, 'height', 1.5)
  }
  const { red } = draw({ tail: { type: 'arrow', w: 2, len: 2 } })
  assert.ok(red(END - 21, Y - 9) && !red(END - 21, Y - 5) && red(END - 21, Y))
})

test('both ends, also of flipped, short and empty lines', () => {
  const both = draw({ head: { type: 'oval', w: 1, len: 1 }, tail: { type: 'triangle', w: 1, len: 1 } })
  near(both.left, 14, 'oval')
  near(both.right, END, 'tip')
  const flipped = draw({ head: { type: 'oval', w: 1, len: 1 }, tail: { type: 'triangle', w: 1, len: 1 } }, { flipH: true })
  near(flipped.left, 20, 'tip')
  near(flipped.right, END + 6, 'oval')
  const short = draw({ tail: { type: 'triangle', w: 2, len: 2 } }, { w: 6 })
  near(short.left, 6, 'an arrowhead longer than its line keeps its size')
  near(short.right, 26, 'tip')
  assert.equal(draw({ tail: { type: 'triangle', w: 1, len: 1 } }, { w: 0 }).widest, 0)
  assert.equal(draw({ tail: { type: 'arrow', w: 1, len: 1 } }, { lineWidth: 0 }).widest, 0)
})

const read = ends => readDrawing(parseXml(`<x:wsDr xmlns:x="x" xmlns:a="a"><x:absoluteAnchor><x:pos x="0" y="0"/><x:ext cx="9525" cy="9525"/><x:cxnSp><x:spPr><a:prstGeom prst="line"/><a:ln>${ends}</a:ln></x:spPr></x:cxnSp></x:absoluteAnchor></x:wsDr>`), readTheme(undefined))[0]

test('reads type and sizes; bad values end in the medium triangle', () => {
  const s = read('<a:headEnd type="stealth" w="sm" len="lg"/><a:tailEnd type="oval"/>')
  assert.deepEqual([s.head, s.tail], [{ type: 'stealth', w: 0, len: 2 }, { type: 'oval', w: 1, len: 1 }])
  const none = read('<a:headEnd type="none" w="lg"/><a:tailEnd w="lg"/>')
  assert.deepEqual([none.head, none.tail, read('').tail], [false, false, false])
  const bad = read('<a:headEnd type="constructor" w="constructor" len="-1"/><a:tailEnd type="" w="" len="1e9"/>')
  assert.deepEqual([bad.head, bad.tail], [{ type: 'triangle', w: 1, len: 1 }, { type: 'triangle', w: 1, len: 1 }])
})

test('the sample has every type in every size at both ends', async () => {
  const { shapes } = await (await readWorkbook(await readFile(new URL('samples/arrowheads.xlsx', import.meta.url)))).sheet(0)
  const key = e => `${e.type} ${e.w} ${e.len}`
  for (const end of ['head', 'tail']) assert.equal(new Set(shapes.filter(s => s[end]).map(s => key(s[end]))).size, 45)
})
