import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { drawShape } from '../src/drawing.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const sample = await (await readWorkbook(await readFile(new URL('samples/slicers.xlsx', import.meta.url)))).sheet(0)
const inSample = (caption, n = 0) => sample.shapes.filter(s => s.model.caption === caption)[n].model
const states = items => items.map(i => `${i.on ? '+' : '-'}${i.text}${i.empty ? ' 0' : ''}`)

/** Draws a slicer and gives its pixels by position. */
const draw = (shape, w, h) => {
  const canvas = createCanvas(w, h), ctx = canvas.getContext('2d')
  drawShape(ctx, shape, 0, 0, w, h)
  const { data } = ctx.getImageData(0, 0, w, h)
  return (x, y) => '#' + [...data.subarray((y * w + x) * 4, (y * w + x) * 4 + 3)].map(v => v.toString(16).padStart(2, '0')).join('')
}

const rel = (id, type, target) => `<Relationship Id="${id}" Type="http://x/${type}" Target="${target}"/>`, rels = (...list) => `<Relationships>${list.join('')}</Relationships>`
const ext = xml => `<extLst><ext>${xml}</ext></extLst>`
/** The first slicer of a workbook with a table over A1:B(n), whose rows are given as cells. */
const slicer = async ({ view = '', table = '', rows = [], cache = ext('<tableSlicerCache tableId="7" column="2"/>'), pivot, styles = '', filter = '' } = {}) => (await (await readWorkbook(zip({
  '_rels/.rels': rels(rel('a', 'officeDocument', 'wb.xml')), 'wb.xml': '<workbook><sheets><sheet name="S" r:id="r1"/><sheet name="T" r:id="r2"/></sheets></workbook>',
  '_rels/wb.xml.rels': rels(rel('r1', 'worksheet', 's.xml'), rel('r2', 'worksheet', 't.xml'), rel('r3', 'slicerCache', 'c.xml'), rel('r4', 'styles', 'st.xml'), pivot ? rel('r5', 'pivotCacheDefinition', 'p.xml') : ''),
  '_rels/s.xml.rels': rels(rel('d', 'drawing', 'd.xml'), rel('l', 'slicer', 'l.xml')), '_rels/t.xml.rels': rels(rel('t', 'table', 'tab.xml')), 's.xml': '<worksheet/>',
  't.xml': `<worksheet><sheetData>${[['h', 'h'], ...rows].map(r => `<row>${r.map(v => typeof v === 'number' ? `<c><v>${v}</v></c>` : v ? `<c t="str"><v>${v}</v></c>` : '<c/>').join('')}</row>`).join('')}</sheetData></worksheet>`,
  'tab.xml': `<table id="7" ref="A1:B${rows.length + 1}" ${table}><autoFilter>${filter}</autoFilter><tableColumns><tableColumn id="1"/><tableColumn id="2"/></tableColumns></table>`,
  'd.xml': '<wsDr><twoCellAnchor><from/><to/><AlternateContent><Choice><graphicFrame><graphic><graphicData><slicer name="One"/></graphicData></graphic></graphicFrame></Choice><Fallback><sp/></Fallback></AlternateContent></twoCellAnchor></wsDr>',
  'l.xml': `<slicers><slicer name="One" cache="C" caption="Hello" ${view}/></slicers>`, 'c.xml': `<slicerCacheDefinition name="C" sourceName="F">${cache}</slicerCacheDefinition>`,
  'st.xml': `<styleSheet>${styles}</styleSheet>`, ...(pivot && { 'p.xml': pivot })
}))).sheet(0)).shapes[0]
const items = async options => states((await slicer(options)).model.items)
const list = (...values) => values.map(v => ['x', v])

test('table slicer: items of the column in order, blank ones last', async () => {
  assert.deepEqual(await items({ rows: list('pear', 'Fig', '', 10, 9, 'fig', 'pear') }), ['+9', '+10', '+Fig', '+pear', '+(blank)'])
  assert.deepEqual(await items({ rows: list('a', '', 'b', 1), cache: ext('<tableSlicerCache tableId="7" column="2" sortOrder="descending"/>') }), ['+b', '+a', '+1', '+(blank)'])
  assert.deepEqual(await items({ rows: list('a', 'b', 'sum'), table: 'totalsRowCount="1"' }), ['+a', '+b'])
})

test('months sort by the custom lists of Excel, unless they are turned off', async () => {
  const rows = list('Mar', 'Jan', 'Feb')
  assert.deepEqual(await items({ rows }), ['+Jan', '+Feb', '+Mar'])
  assert.deepEqual(await items({ rows, cache: ext('<tableSlicerCache tableId="7" column="2" customListSort="0"/>') }), ['+Feb', '+Jan', '+Mar'])
})

test('filters give the selected items, and those of other columns the items without data', async () => {
  const rows = [['e', 'a'], ['e', 'b'], ['w', 'a2'], ['w', 'c']], values = (col, ...v) => `<filterColumn colId="${col}"><filters>${v.map(x => `<filter val="${x}"/>`).join('')}</filters></filterColumn>`
  const filter = values(0, 'E') + values(1, 'b', 'c'), cache = more => ext(`<tableSlicerCache tableId="7" column="2" ${more}/>`)
  assert.deepEqual(await items({ rows, filter }), ['-a', '+b', '-a2 0', '+c 0'])
  assert.deepEqual(await items({ rows, filter, cache: cache('crossFilter="showItemsWithNoData"') }), ['-a', '-a2 0', '+b', '+c 0'])
  assert.deepEqual(await items({ rows, filter, cache: cache('crossFilter="none"') }), ['-a', '-a2', '+b', '+c'])
  assert.deepEqual(await items({ rows, filter, cache: `<extLst><ext><tableSlicerCache tableId="7" column="2"/></ext><ext><slicerCacheHideItemsWithNoData/></ext></extLst>` }), ['-a', '+b'])
  assert.deepEqual(await items({ rows: list('a', ''), filter: '<filterColumn colId="1"><filters blank="1"/></filterColumn>' }), ['-a', '+(blank)'])
  assert.deepEqual(await items({ rows: list(45306, 45337), filter: '<filterColumn colId="1"><filters><dateGroupItem year="2024" month="2" dateTimeGrouping="month"/></filters></filterColumn>' }), ['-45306', '+45337'])
})

test('pivot table slicer: order and state of the slicer cache, text of the pivot cache', async () => {
  const pivot = '<pivotCacheDefinition><cacheFields><cacheField name="F" numFmtId="14"><sharedItems><s v="A &amp; B"/><m/><n v="3"/><d v="2024-01-15T00:00:00"/><b v="1"/><s v="old" u="1"/></sharedItems></cacheField></cacheFields></pivotCacheDefinition>'
  const cache = more => `<data><tabular pivotCacheId="1" ${more}><items><i x="3" s="1"/><i x="0"/><i x="5"/><i x="1" s="1" nd="1"/><i x="4"/><i x="99"/><i/></items></tabular></data>`
  assert.deepEqual(await items({ pivot, cache: cache('showMissing="0"') }), ['+2024/1/15', '-A & B', '-TRUE', '+(blank) 0'])
  assert.deepEqual((await items({ pivot, cache: cache('') })).includes('-old'), true)
})

test('OLAP slicer: cached items of its level, all selected without a filter', async () => {
  const cache = selection => `<data><olap><levels><level/><level><ranges><range><i n="[a]" c="A"/><i n="[b]" c="B" nd="1"/></range></ranges></level></levels><selections><selection n="${selection}"/></selections></olap></data>`
  assert.deepEqual(await items({ view: 'level="1"', cache: cache('[b]') }), ['-A', '+B 0'])
  assert.deepEqual(await items({ view: 'level="1"', cache: cache('[All]') }), ['+A', '+B 0'])
})

test('built-in styles have the colours of Excel', () => {
  const look = (caption, n) => { const { style } = inSample(caption, n); return [style.frame.border.left.color, style.header.border.bottom.color, ...style.buttons.map(b => [b.font.color, b.fill ?? b.stops[0][1], b.border.left.color].join(' '))] }
  assert.deepEqual(look('L1'), ['#4f81bd', '#4f81bd', '#000000 #b9cde5 #999999', '#000000 #ffffff #cccccc', '#828282 #dce6f2 #cccccc', '#828282 #ffffff #e0e0e0'])
  assert.deepEqual(look('D3'), ['#9bbb59', '#9bbb59', '#ffffff #9bbb59 #9bbb59', '#000000 #c0c0c0 #c0c0c0', '#77933c #d7e4bd #d7e4bd', '#959595 #dfdfdf #dfdfdf'])
  assert.deepEqual(look('O1').slice(0, 3), ['#808080', '#a6a6a6', '#000000 #bfbfbf #999999'])
  assert.equal(inSample('O2').style.buttons[0].stops.length, 2)
})

test('caption, buttons and frame are where Excel draws them', async () => {
  const at = draw(await slicer({ rows: list('A', 'B') }), 192, 265)
  assert.deepEqual([at(0, 100), at(191, 100), at(100, 0), at(100, 264), at(1, 100)], ['#4472c4', '#4472c4', '#4472c4', '#4472c4', '#ffffff'])
  assert.deepEqual([at(8, 27), at(9, 27), at(182, 27), at(183, 27)], ['#ffffff', '#4472c4', '#4472c4', '#ffffff'])
  assert.deepEqual([31, 32, 33, 56, 57, 60, 61].map(y => at(100, y)), ['#ffffff', '#999999', '#b4c7e7', '#999999', '#ffffff', '#999999', '#b4c7e7'])
  assert.deepEqual([at(9, 44), at(182, 44), at(183, 44)], ['#999999', '#999999', '#ffffff'])
})

test('columns, no caption, and a scroll bar for items that do not fit', async () => {
  const rows = list(...'abcdefghijklmnopqrst'), columns = draw(await slicer({ rows, view: 'columnCount="3" showCaption="0"' }), 192, 265)
  assert.deepEqual([9, 64, 65, 67, 68, 123, 127, 182].map(x => columns(x, 20)), ['#999999', '#999999', '#ffffff', '#ffffff', '#999999', '#999999', '#999999', '#999999'])
  const plain = await slicer({ rows }), scrolled = await slicer({ rows, view: 'startItem="999"' }), top = draw(plain, 192, 265), end = draw(scrolled, 192, 265)
  assert.deepEqual([at => at(160, 44), at => at(163, 44), at => at(166, 44), at => at(174, 51), at => at(174, 237)].map(f => f(top)), ['#999999', '#ffffff', '#f0f0f0', '#858684', '#f0f0f0'])
  assert.deepEqual([end(174, 51), end(174, 236)], ['#f0f0f0', '#858684'])
})

test('styles of the workbook: fonts, fills, gradients and the default style', async () => {
  const { style } = inSample('Mine')
  assert.deepEqual([style.header.font.size, style.header.font.color, style.header.fill, style.frame.fill], [14, '#ffffff', '#1f4e79', '#fff2cc'])
  assert.deepEqual(style.buttons.map(b => b.font.color), ['#000000', '#7f7f7f', '#000000', '#a6a6a6'])
  assert.deepEqual([style.buttons[0].stops, style.buttons[0].down], [[[0, '#70ad47'], [1, '#ffffff']], true])
  // Lines that a button does not have come from the frame, as in Excel for Mac.
  assert.deepEqual(style.buttons.map(b => ['top', 'bottom'].map(side => b.border[side].style).join()), ['thin,thin', 'medium,medium', 'medium,medium', 'medium,medium'])
  const styles = ext('<slicerStyles defaultSlicerStyle="SlicerStyleDark2"/>')
  assert.equal((await slicer({ styles })).model.style.frame.border.left.color, '#ed7d31')
})

test('bad input: missing parts, wild numbers and unknown styles', async () => {
  for (const cache of ['', ext('<tableSlicerCache/>'), ext('<tableSlicerCache tableId="7" column="9"/>'), '<data><tabular><items><i x="-1"/></items></tabular></data>', '<data><olap/></data>']) assert.deepEqual(await items({ cache }), [], cache)
  const bad = await slicer({ rows: list('a', 'b', 'x'.repeat(30000)), view: 'columnCount="4294967295" rowHeight="0" startItem="-5" style="None such"' })
  assert.equal(bad.model.columns, 20000)
  for (const [w, h] of [[192, 265], [1, 1], [20, 40], [192, 30]]) draw(bad, w, h)
  assert.equal(draw({ ...bad, model: undefined }, 9, 9)(1, 1), '#000000')
  const long = await slicer({ rows: list('a'), table: 'totalsRowCount="1"' })
  assert.deepEqual(long.model.items, [])
})

test('damaged parts are left out, and many large slicers end', async () => {
  assert.equal((await slicer({ rows: list('a'), cache: '<data><' })).model.items.length, 0)
  assert.equal((await slicer({ pivot: '<pivotCacheDefinition><', cache: '<data><tabular pivotCacheId="1"><items><i x="0"/></items></tabular></data>' })).model.items.length, 0)
  const styles = '<dxfs><dxf/></dxfs><tableStyles><tableStyle name="M"><tableStyleElement type="wholeTable" dxfId="length"/></tableStyle></tableStyles>' + ext('<slicerStyles><slicerStyle name="M"/></slicerStyles>')
  assert.equal((await slicer({ rows: list('a'), view: 'style="M"', styles })).model.items.length, 1)
  const { model } = await slicer({ rows: list(...Array.from({ length: 3000 }, (_, i) => `${i} ${'long '.repeat(300)}`)), view: 'columnCount="30" rowHeight="1"' }), start = performance.now()
  const ctx = createCanvas(2000, 2000).getContext('2d')
  for (let i = 0; i < 1000; i++) drawShape(ctx, { kind: 'slicer', rotation: 0, model }, 0, 0, 2000, 2000)
  assert.ok(model.budget.buttons < 1)
  assert.ok(performance.now() - start < 20000)
})
