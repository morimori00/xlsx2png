import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { drawShape } from '../src/drawing.js'
import { sheetToPng } from '../src/index.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const rels = list => `<Relationships>${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="http://x/${type}" Target="${target}"/>`).join('')}</Relationships>`
/** One control as VML; `more` goes into its ClientData, `text` into its text box, `attrs` into the shape. */
const vml = (type, { id = 1025, more = '', text = '', attrs = 'filled="f" stroked="f"', anchor = '1, 10, 1, 5, 2, 20, 3, 0', style = '' } = {}) =>
  `<v:shape id="_x0000_s${id}" style='position:absolute;${style}' ${attrs}><v:textbox>${text}</v:textbox><x:ClientData ObjectType="${type}"><x:Anchor>\n ${anchor}</x:Anchor>${more}</x:ClientData></v:shape>`
/** The sheet of a small book with this VML, and { drawing, props (of shape 1025), cells, parts } on request. */
const book = (shapes, { drawing, props, cells = '', parts } = {}) => zip({
  'xl/workbook.xml': '<workbook><sheets><sheet name="It\'s" r:id="r1"/></sheets><definedNames><definedName name="Fruit">\'It\'\'s\'!$A$1:$A$2</definedName></definedNames></workbook>',
  'xl/_rels/workbook.xml.rels': rels([['r1', 'worksheet', 'worksheets/sheet1.xml']]),
  'xl/worksheets/sheet1.xml': `<worksheet xmlns:x14="x"><sheetData>${cells}</sheetData><mc:AlternateContent><mc:Choice Requires="x14"><controls><control shapeId="1025" r:id="r3" name="a"><controlPr/></control></controls></mc:Choice></mc:AlternateContent></worksheet>`,
  'xl/worksheets/_rels/sheet1.xml.rels': rels([['r1', 'vmlDrawing', '../drawings/v.vml'], ...(drawing ? [['r2', 'drawing', '../drawings/d.xml']] : []), ...(props ? [['r3', 'ctrlProp', '../ctrlProps/c.xml']] : [])]),
  'xl/drawings/v.vml': `<xml xmlns:v="v" xmlns:x="x">${shapes}</xml>`,
  ...(drawing && { 'xl/drawings/d.xml': `<wsDr>${drawing}</wsDr>` }), ...(props && { 'xl/ctrlProps/c.xml': `<formControlPr ${props}</formControlPr>` }), ...parts
})
const read = async (...args) => (await readWorkbook(book(...args))).sheet(0)
const column = values => values.map((v, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="str"><v>${v}</v></c><c r="B${i + 1}" t="str"><v>no</v></c></row>`).join('')

/** Draws a control alone; gives '#rrggbb' at a pixel, or null where nothing is. */
const draw = (shape, w, h) => {
  const ctx = createCanvas(w, h).getContext('2d')
  drawShape(ctx, shape, 0, 0, w, h)
  return (x, y) => { const [r, g, b, a] = ctx.getImageData(x, y, 1, 1).data; return a > 128 ? '#' + [r, g, b].map(n => n.toString(16).padStart(2, '0')).join('') : null }
}
const count = (at, w, h, color) => { let n = 0; for (let x = 0; x < w; x++) for (let y = 0; y < h; y++) n += at(x, y) === color; return n }

test('a control of Excel 2007: everything is in the VML', async () => {
  const { shapes: [s], cols, rows, fonts } = await read(vml('Checkbox', { more: '<x:Checked>1</x:Checked><x:NoThreeD/><x:TextVAlign>Center</x:TextVAlign>', text: '<div style="text-align:center"><font face="Meiryo" size="220" color="#ff0000">Two\n   words<br>and <b>x</b></font>\n<font color="auto"><b>bold</b></font></div>' }))
  assert.deepEqual([s.kind, s.control, s.checked, s.flat, s.valign], ['control', 'checkbox', 1, true, 'center'])
  assert.deepEqual([s.from, s.to], [{ c: 1, dx: 10, r: 1, dy: 5 }, { c: 2, dx: 20, r: 3, dy: 0 }])
  assert.deepEqual([cols.length, rows.length], [3, 3])
  assert.deepEqual(s.text.map(p => p.align), ['center', 'center'])
  assert.equal(s.text[0].runs[0].text, 'Two words')
  assert.deepEqual(s.text[0].runs[0].font, { name: 'Meiryo', size: 11, color: '#ff0000' })
  assert.deepEqual([s.text[1].runs.at(-1).text, s.text[1].runs.at(-1).font.bold], ['bold', true])
  assert.ok(fonts.has('Meiryo'))
})

test('control properties count more than the VML', async () => {
  const { shapes: [s] } = await read(vml('Checkbox', { more: '<x:Checked>1</x:Checked>' }), { props: 'objectType="CheckBox" checked="Mixed" noThreeD="1">' })
  assert.deepEqual([s.checked, s.flat], [2, true])
})

test('the hidden shape in the drawing gives the place, also in a group', async () => {
  const sp = (id, xfrm = '') => `<sp><nvSpPr><cNvPr id="${id}" name="x" hidden="1"/></nvSpPr><spPr>${xfrm}</spPr></sp>`
  const anchor = body => `<mc:AlternateContent><mc:Choice Requires="a14"><twoCellAnchor><from><col>3</col></from><to><col>5</col><row>2</row></to>${body}</twoCellAnchor></mc:Choice></mc:AlternateContent>`
  const xfrm = x => `<xfrm><off x="${x}" y="0"/><ext cx="50" cy="100"/></xfrm>`
  const visible = anchor('<sp><spPr><prstGeom prst="ellipse"/></spPr></sp>')
  const { shapes } = await read(vml('Radio') + vml('Label', { id: 1026 }) + vml('Spin', { id: 1027 }), {
    drawing: anchor(sp(1025)) + visible + anchor(`<grpSp><grpSpPr><xfrm><chOff x="0" y="0"/><chExt cx="100" cy="100"/></xfrm></grpSpPr>${sp(1026, xfrm(50))}</grpSp>`) + anchor(sp(99))
  })
  assert.deepEqual(shapes.map(s => s.control ?? s.kind), ['radio', 'ellipse', 'group', 'spin'])
  assert.equal(shapes[0].from.c, 3)
  assert.deepEqual([shapes[2].kids[0].control, shapes[2].kids[0].box], ['label', [0.5, 0, 0.5, 1]])
})

test('what is not shown, or is no control, is left out', async () => {
  const { shapes, cols } = await read(vml('Button', { style: 'visibility:hidden' }) + vml('Drop', { more: '<x:UIObj/>' }) + vml('Note') + vml('Dialog') + '<v:shape id="LH"/>')
  assert.deepEqual([shapes, cols.length], [[], 1])
})

test('lists take their items from cells or have their own', async () => {
  const items = async (range, more = '') => (await read(vml('List', { more: `<x:FmlaRange>${range}</x:FmlaRange>${more}` }), { cells: column(['a', 'b', 'c']) })).shapes[0].items
  assert.deepEqual(await items('$A$2:$A$3'), ['b', 'c'])
  assert.deepEqual(await items('$A$1:$B$3'), ['a', 'b', 'c'])
  assert.deepEqual(await items("'It''s'!$A$1:$A$1"), ['a'])
  assert.deepEqual(await items('Fruit'), ['a', 'b'])
  assert.deepEqual(await items('[0]!Fruit'), ['a', 'b'])
  assert.deepEqual(await items('Nothing!$A$1', '<x:ListItem>own</x:ListItem>'), ['own'])
  const { shapes: [s] } = await read(vml('Drop'), { props: 'objectType="Drop" sel="2"><itemLst><item val="x"/><item val="y"/></itemLst>' })
  assert.deepEqual([s.items, s.sel], [['x', 'y'], 2])
})

test('preview pictures of ActiveX controls and embedded objects', async () => {
  const shape = '<v:shape id="Box1" o:spid="_x0000_s1030"><v:imagedata o:relid="p1"/><x:ClientData ObjectType="Pict"><x:Anchor>0,0,0,0,1,0,1,0</x:Anchor></x:ClientData></v:shape>'
  const { shapes: [s] } = await read(shape, { parts: { 'xl/drawings/_rels/v.vml.rels': rels([['p1', 'image', '../media/i.png']]), 'xl/media/i.png': 'PIC' } })
  assert.equal(new TextDecoder().decode(s.picture), 'PIC')
  assert.equal((await read(shape)).shapes[0].picture, undefined)
})

test('marks show the state', async () => {
  const marks = async (type, more) => { const at = draw((await read(vml(type, { more: more + '<x:NoThreeD/>' }))).shapes[0], 40, 20); return 800 - count(at, 40, 20, '#ffffff') - count(at, 40, 20, null) }
  assert.equal(await marks('Checkbox', ''), 48) // the frame of a box of 13 px
  assert.ok(await marks('Checkbox', '<x:Checked>1</x:Checked>') > 55)
  assert.ok(await marks('Radio', '<x:Checked>1</x:Checked>') > await marks('Radio', '') + 25)
  const mixed = draw((await read(vml('Checkbox', { more: '<x:Checked>2</x:Checked><x:TextVAlign>Center</x:TextVAlign>' }))).shapes[0], 40, 20)
  assert.equal(mixed(12, 10), '#c0c0c0')
  const filled = draw((await read(vml('Checkbox', { attrs: 'fillcolor="#ff9 [43]" strokecolor="#ff0000"' }))).shapes[0], 40, 20)
  assert.deepEqual([filled(30, 10), filled(39, 10)], ['#ffff99', '#ff0000'])
})

test('buttons are raised', async () => {
  for (const type of ['Button', 'Spin']) {
    const at = draw((await read(vml(type))).shapes[0], 60, 60)
    assert.deepEqual([at(5, 5), at(59, 20), at(58, 20), at(1, 5)], ['#f0f0f0', '#000000', '#a0a0a0', '#ffffff'], type)
  }
})

test('list boxes: selected rows, scrolled by val', async () => {
  const list = async props => draw((await read(vml('List'), { props: `objectType="List" noThreeD="1" dx="16" ${props}><itemLst>${'<item val=""/>'.repeat(9)}</itemLst>` })).shapes[0], 80, 60)
  const rows = at => [0, 1, 2, 3].filter(i => at(40, 8 + 13 * i) === '#0078d7')
  assert.deepEqual(rows(await list('sel="3"')), [2])
  assert.deepEqual(rows(await list('sel="3" val="2"')), [0])
  assert.deepEqual(rows(await list('sel="9" val="99"')), [3])
  assert.deepEqual(rows(await list('sel="2" seltype="multi" multiSel="1, 4"')), [0, 3])
})

test('scroll bars: the thumb is where the value is', async () => {
  const thumb = async (props, w, h) => {
    const at = draw((await read(vml('Scroll'), { props: `objectType="Scroll" ${props}>` })).shapes[0], w, h)
    const found = Array.from({ length: Math.max(w, h) }, (_, i) => i).filter(i => (w > h ? at(i, 1) : at(1, i)) === '#cdcdcd')
    return [found[0], found.length]
  }
  assert.deepEqual(await thumb('horiz="1" min="1" max="12" val="2"', 183, 27), [38, 10]) // as in Excel for Windows
  assert.deepEqual(await thumb('max="100" val="0"', 16, 100), [16, 6])
  assert.deepEqual(await thumb('max="100" val="100"', 16, 100), [78, 6])
  assert.deepEqual(await thumb('max="100" val="4000000000"', 16, 100), [78, 6])
  assert.deepEqual(await thumb('min="5" max="5" val="5"', 16, 100), [16, 6])
})

test('bad input is drawn without an error', async () => {
  const kinds = ['Button', 'Checkbox', 'Radio', 'Label', 'GBox', 'Drop', 'List', 'Scroll', 'Spin'], text = '<div><font size="x" color="}{">&#0;</font></div><div/>'
  const more = ['Checked', 'Sel', 'Val', 'Min', 'Max', 'Dx', 'FmlaRange', 'MultiSel', 'SelType'].map(name => `<x:${name}>-1e999</x:${name}>`).join('')
  for (const kind of kinds) {
    const { shapes: [s] } = await read(vml(kind, { text, more, attrs: 'fillcolor="?" strokecolor=""' }))
    for (const [w, h] of [[0, 0], [1, 1], [3, 200], [200, 3], [80, 20]]) draw(s, w || 1, h || 1)
    drawShape(createCanvas(5, 5).getContext('2d'), s, 0, 0, 0, 0)
  }
  assert.deepEqual((await read(vml('Button', { anchor: 'x, 1' }))).shapes, [])
  const warn = console.warn, warnings = []
  console.warn = m => warnings.push(m)
  try {
    assert.deepEqual((await read(vml('Button') + '<p>')).shapes, [])
    await sheetToPng(book(vml('Button') + '<p>'))
  } finally { console.warn = warn }
  assert.match(warnings[0], /form controls/)
})

test('reads the controls of a workbook', async () => {
  const { shapes } = await (await readWorkbook(await readFile(new URL('samples/form-controls.xlsx', import.meta.url)))).sheet(0)
  assert.equal(shapes.filter(s => s.kind === 'control').length, 38)
  assert.equal(shapes.filter(s => s.kind === 'rect').length, 2)
  const drops = shapes.filter(s => s.control === 'drop').map(s => s.items[s.sel - 1])
  assert.deepEqual(drops, ['Cherry', undefined, 'Banana', 'Lemon', '2026/3/1', 'Apple'])
})

test('damaged parts and very large lists do not stop the sheet', async () => {
  const warn = console.warn, start = performance.now()
  console.warn = () => {}
  try {
    assert.deepEqual((await read(vml('Checkbox'), { props: 'objectType="CheckBox">< ' })).shapes, [])
  } finally { console.warn = warn }
  const deep = '<b>'.repeat(3000) + 'x' + '</b>'.repeat(3000)
  assert.equal((await read(vml('Button', { text: `<div>${deep}</div>` }))).shapes[0].control, 'button')
  const many = Array.from({ length: 3000 }, (_, i) => vml('List', { id: 2000 + i, more: `<x:FmlaRange>$A$1:$A$2000</x:FmlaRange><x:Sel>1</x:Sel>`, anchor: '1,0,0,0,3,0,900,0' })).join('')
  const { shapes } = await read(many + vml('Drop', { more: `<x:FmlaRange>${'A'.repeat(3e5)}</x:FmlaRange>` }), { cells: column(Array.from({ length: 2000 }, (_, i) => `item ${i} ${'long '.repeat(50)}`)) })
  assert.equal(shapes[0].items, shapes[1].items)
  const ctx = createCanvas(300, 20000).getContext('2d')
  for (const s of shapes) drawShape(ctx, s, 0, 0, 200, 20000)
  assert.ok(performance.now() - start < 20000)
})
