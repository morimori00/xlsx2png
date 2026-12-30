import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const sample = await readFile(new URL('samples/comment-marks.xlsx', import.meta.url))
const RED = [255, 0, 0], PURPLE = [107, 103, 218], GREY = [121, 116, 114], WHITE = [255, 255, 255], YELLOW = [255, 255, 225], BLACK = [0, 0, 0]
const NOTE = '<x:Row>1</x:Row><x:Column>0</x:Column>', BOX = '<x:Anchor>1, 15, 0, 10, 3, 15, 4, 9</x:Anchor>'

const comment = (ref, text = '<t>Note</t>', author = 0) => `<comment ref="${ref}" authorId="${author}"><text>${text}</text></comment>`
const shape = (data, attrs = 'fillcolor="infoBackground [80]" o:insetmode="auto"', inner = '') =>
  `<v:shape type="#_x0000_t202" ${attrs}>${inner}<x:ClientData ObjectType="Note">${data}</x:ClientData></v:shape>`

/** A book with one sheet; every column is 64 px wide and every row 20 px high. */
const book = ({ comments, threads, vml, rows = '', merges = '' }) => {
  const parts = [['comments', comments && `<comments><authors><author>A</author><author>tc={AB-1}</author></authors><commentList>${comments}</commentList></comments>`],
    ['threadedComment', threads && `<ThreadedComments>${threads}</ThreadedComments>`], ['vmlDrawing', vml && `<xml xmlns:v="v" xmlns:x="x">${vml}</xml>`]].filter(p => p[1])
  return zip({
    'xl/workbook.xml': '<workbook xmlns:r="r"><sheets><sheet name="S" r:id="a"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="a" Type="t/worksheet" Target="s.xml"/></Relationships>',
    'xl/s.xml': `<worksheet><sheetData>${rows}</sheetData>${merges}</worksheet>`,
    'xl/_rels/s.xml.rels': `<Relationships>${parts.map(([type]) => `<Relationship Id="${type}" Type="t/${type}" Target="${type}.xml"/>`).join('')}</Relationships>`,
    ...Object.fromEntries(parts.map(([type, xml]) => [`xl/${type}.xml`, xml]))
  })
}
const read = async data => (await readWorkbook(data)).sheet(0)
/** Draws the sheet at 100% and returns its colour at a point, counted from the top left gridline. */
const draw = async (data, scale = 1) => {
  const canvas = renderSheet(await read(data), createCanvas, scale), ctx = canvas.getContext('2d')
  return { canvas, at: (x, y) => [...ctx.getImageData((x + 1) * scale, (y + 1) * scale, 1, 1).data].slice(0, 3) }
}

test('a note has a red triangle inside the upper right corner, 6 px wide and high', async () => {
  const { at } = await draw(book({ comments: comment('B2') }))
  assert.deepEqual([at(127, 21), at(123, 21), at(127, 25)], [RED, RED, RED])
  assert.deepEqual([at(121, 21), at(127, 27), at(122, 26)], [WHITE, WHITE, WHITE])
  assert.deepEqual([at(128, 22), at(125, 20)], [[212, 212, 212], [212, 212, 212]], 'the gridlines stay')
})

test('a thread has a purple flag instead, 8 px wide and high', async () => {
  const { at } = await draw(book({ comments: comment('B2', undefined, 1), threads: '<threadedComment ref="B2" id="{AB-1}"/><threadedComment ref="B2" id="{AB-2}" parentId="{AB-1}"/>' }))
  assert.deepEqual([at(120, 21), at(120, 24), at(127, 21), at(127, 27)], [PURPLE, PURPLE, PURPLE, PURPLE])
  assert.deepEqual([at(119, 22), at(120, 26), at(127, 29)], [WHITE, WHITE, WHITE])
})

test('a resolved thread is grey; in a right-to-left sheet the mark is at the left', async () => {
  const data = more => book({ comments: comment('B2', undefined, 1), threads: `<threadedComment ref="B2" id="{AB-1}"${more}/>` })
  assert.deepEqual((await draw(data(' done="1"'))).at(127, 21), GREY)
  const sheet = await read(data('')), canvas = renderSheet({ ...sheet, rtl: true }, createCanvas, 1)
  assert.deepEqual([[2, 22], [60, 22]].map(at => [...canvas.getContext('2d').getImageData(...at, 1, 1).data].slice(0, 3)), [PURPLE, WHITE])
})

test('the note that stands for a thread decides about its cell', async () => {
  const threads = '<threadedComment ref="A1" id="{ab-1}"/><threadedComment ref="C3" id="{AB-9}" done="1"/>'
  assert.deepEqual((await read(book({ comments: comment('B2', undefined, 1), threads }))).marks, [{ r: 1, c: 1, thread: true, done: false }, { r: 2, c: 2, thread: true, done: true }])
  // Without its thread, Excel shows it as a note.
  assert.deepEqual((await read(book({ comments: comment('B2', undefined, 1) }))).marks, [{ r: 1, c: 1, thread: false, done: false }])
})

test('merged cells have one mark, hidden and covered cells none, but the box of a hidden one is shown', async () => {
  const { at } = await draw(book({ comments: comment('A1') + comment('B2'), merges: '<mergeCells><mergeCell ref="A1:B2"/></mergeCells>' }))
  assert.deepEqual([at(127, 1), at(63, 1), at(127, 21)], [RED, WHITE, WHITE])
  const hidden = await draw(book({ comments: comment('A1') + comment('A2'), rows: '<row r="1" hidden="1"/>', vml: shape(`${BOX}<x:Row>0</x:Row><x:Column>0</x:Column><x:Visible/>`) }))
  assert.deepEqual([hidden.at(63, 1), hidden.at(100, 50)], [RED, YELLOW])
})

test('a mark stays in a cell smaller than itself', async () => {
  const { at } = await draw(book({ comments: comment('B1'), rows: '<row r="1" ht="3"/>' }))
  assert.deepEqual([at(127, 2), at(127, 5)], [RED, WHITE])
})

test('a visible note is drawn as a box with a line to its cell, without an arrowhead', async () => {
  const { at, canvas } = await draw(book({ comments: comment('A2', '<t> </t>'), vml: shape(BOX + NOTE + '<x:Visible/>') }))
  assert.deepEqual([at(79, 40), at(207, 40), at(140, 10), at(140, 89)], [BLACK, BLACK, BLACK, BLACK])
  assert.deepEqual([at(80, 11), at(206, 88), at(209, 91)], [YELLOW, YELLOW, WHITE])
  assert.ok([14, 15, 16].some(y => at(72, y).every(v => v < 160)), 'the line from the corner of the cell to that of the box')
  assert.deepEqual([at(66, 22), at(69, 22)], [WHITE, WHITE], 'no arrowhead')
  assert.deepEqual([canvas.width, canvas.height], [4 * 64 + 3, 100 + 3], 'the image has room for it')
})

test('only notes with a true <x:Visible> have a box', async () => {
  const shapes = async flag => (await read(book({ comments: comment('A2'), vml: shape(BOX + NOTE + flag) }))).shapes.length
  assert.equal(await shapes(''), 0)
  assert.equal(await shapes('<x:Visible>False</x:Visible>'), 0)
  assert.equal(await shapes('<x:Visible>f</x:Visible>'), 0)
  assert.equal(await shapes('<x:Visible></x:Visible>'), 1)
  assert.equal(await shapes('<x:Visible>True</x:Visible>'), 1)
  const thread = book({ comments: comment('A2', undefined, 1), threads: '<threadedComment ref="A2" id="{AB-1}"/>', vml: shape(BOX + NOTE + '<x:Visible/>') })
  assert.equal((await read(thread)).shapes.length, 0, 'threads are never shown as notes')
})

test('reads the look and the text of a note', async () => {
  const text = '<r><rPr><b/><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/></rPr><t>Author:</t></r><r><rPr><sz val="9"/><color rgb="FF00FF00"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">\nText_x000A_</t></r><rPh><t>no</t></rPh>'
  const attrs = 'fillcolor="#cff" strokecolor="blue [12]" strokeweight="2.25pt" inset="0"', inner = '<v:shadow on="t" color="black"/><v:textbox inset="1in,,3pt"/><br>'
  const { shapes: [s], fonts } = await read(book({ comments: comment('A2', text), vml: shape(BOX + NOTE + '<x:TextHAlign>Center</x:TextHAlign><x:TextVAlign>Bottom</x:TextVAlign><x:Visible/>', attrs, inner) }))
  assert.deepEqual([s.fill, s.line, s.lineWidth, s.shadow, s.valign, s.inset], ['#ccffff', '#0000ff', 3, '#000000', 'bottom', [96, 4.8, 4, 4.8]])
  assert.deepEqual(s.text.map(p => p.runs.map(r => r.text)), [['Author:'], ['Text'], ['']])
  assert.deepEqual(s.text.map(p => p.align), ['center', 'center', 'center'])
  const [bold, green] = [s.text[0].runs[0].font, s.text[1].runs[0].font]
  assert.deepEqual([bold.bold, bold.color, bold.height, green.bold, green.color], [true, '#000000', 15, false, '#00ff00'])
  assert.ok(fonts.has('Tahoma'))
})

test('filled and stroked can be off', async () => {
  const { shapes: [s] } = await read(book({ comments: comment('A2'), vml: shape(BOX + NOTE + '<x:Visible/>', 'filled="f" stroked="f"') }))
  assert.deepEqual([s.fill, s.line, s.shadow], [null, null, null])
})

test('bad input leaves the rest of the sheet alone', async t => {
  t.mock.method(console, 'warn', () => {})
  const rows = '<row r="1"><c t="inlineStr"><is><t>x</t></is></c></row>'
  const count = async parts => { const s = await read(book({ rows, ...parts })); renderSheet(s, createCanvas, 1); return [s.cells.length, s.marks.length, s.shapes.length] }
  assert.deepEqual(await count({ comments: comment('A2'), vml: '<v:shape>' }), [1, 1, 0])
  assert.deepEqual(await count({ comments: '<comment' }), [1, 0, 0])
  assert.deepEqual(await count({ comments: comment('') + comment('A0') + comment('XFE1') + '<comment/>', threads: '<threadedComment/>' }), [1, 0, 0])
  for (const anchor of ['', '1,2,3', '1,x,0,0,2,0,2,0', '-1,0,0,0,2,0,2,0']) {
    assert.deepEqual(await count({ comments: comment('A2'), vml: shape(`<x:Anchor>${anchor}</x:Anchor>${NOTE}<x:Visible/>`) }), [1, 1, 0], anchor)
  }
  assert.deepEqual(await count({ comments: comment('A2'), vml: shape(`${BOX}<x:Row>7</x:Row><x:Column>0</x:Column><x:Visible/>`) }), [1, 1, 0], 'no such note')
  const odd = 'fillcolor="what" strokecolor="" strokeweight="1e9pt" insetmode="auto"'
  assert.deepEqual(await count({ comments: comment('A2', ''), vml: shape('<x:Anchor>2,9,2,9,1,0,1,0</x:Anchor>' + NOTE + '<x:Visible/>', odd) }), [1, 1, 1], 'an inside-out box')
})

test('the sample has its marks and boxes', async () => {
  const { marks, shapes } = await read(sample)
  assert.deepEqual([marks.filter(m => m.thread).length, marks.filter(m => !m.thread).length, shapes.length], [9, 20, 13])
})
