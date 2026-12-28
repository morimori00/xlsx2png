import test from 'node:test'
import assert from 'node:assert/strict'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const rel = (id, type, target) => `<Relationship Id="${id}" Type="http://x/${type}" Target="${target}"/>`
const letters = 'ABCDEFG', dxf = color => `<dxf><fill><patternFill><bgColor rgb="FF${color}"/></patternFill></fill></dxf>`
const NORMAL = '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>'
/** Sheet with a table over A1:C(rows); `cell(r, c)` gives the attributes of a cell, `hidden` lists hidden rows. */
const sheet = async (table, { rows = 4, cell = () => '', hidden = [] } = {}) => (await readWorkbook(zip({
  '_rels/.rels': `<Relationships>${rel('a', 'officeDocument', 'wb.xml')}</Relationships>`, 'wb.xml': '<workbook><sheets><sheet name="S" r:id="r1"/></sheets></workbook>',
  '_rels/wb.xml.rels': `<Relationships>${rel('r1', 'worksheet', 's.xml')}${rel('r2', 'styles', 'st.xml')}</Relationships>`, '_rels/s.xml.rels': `<Relationships>${rel('t', 'table', 't.xml')}</Relationships>`,
  'st.xml': `<styleSheet><fonts>${NORMAL}<font><sz val="11"/><color rgb="FFFF0000"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF123456"/></patternFill></fill></fills>
    <cellXfs><xf fontId="0" fillId="0"/><xf fontId="1" fillId="1"/></cellXfs><dxfs>${dxf('111111')}${dxf('222222')}${dxf('333333')}</dxfs>
    <tableStyles><tableStyle name="Mine"><tableStyleElement type="firstRowStripe" size="2" dxfId="0"/><tableStyleElement type="secondRowStripe" dxfId="1"/><tableStyleElement type="headerRow" dxfId="2"/></tableStyle></tableStyles></styleSheet>`,
  's.xml': `<worksheet><sheetData>${Array.from({ length: rows }, (_, r) => `<row r="${r + 1}" ${hidden.includes(r) ? 'hidden="1"' : ''}>${r === rows - 1 ? '' : [0, 1, 2].map(c => `<c ${cell(r, c)}><v>1</v></c>`).join('')}</row>`).join('')}</sheetData></worksheet>`,
  't.xml': `<table ref="A1:C${rows}" ${table}</table>`
}))).sheet(0)
const style = (name, more = 'showRowStripes="1"') => `><tableStyleInfo name="${name}" ${more}/>`
const at = (s, ref) => s.cells.find(({ r, c }) => letters[c] + (r + 1) === ref)?.style
const fills = (s, col = 'A') => s.rows.map((_, r) => at(s, col + (r + 1))?.fill ?? null)

test('built-in style: header, stripes, borders and cells without a value', async () => {
  const s = await sheet(style('TableStyleMedium2'))
  assert.deepEqual(fills(s), ['#4472c4', '#dae3f3', null, '#dae3f3'])
  const head = at(s, 'B1'), body = at(s, 'A2')
  assert.deepEqual([head.font.bold, head.font.color, body.font.bold, body.font.color], [true, '#ffffff', false, '#000000'])
  assert.deepEqual([body.border.left.style, body.border.right, at(s, 'C4').border.right.style, at(s, 'C4').border.bottom.style], ['thin', null, 'thin', 'thin'])
})

test('formatting of the cell itself wins over the table', async () => {
  const s = await sheet(style('TableStyleMedium2'), { cell: (r, c) => c === 1 ? 's="1"' : '' })
  assert.deepEqual([at(s, 'B1').fill, at(s, 'B1').font.color, at(s, 'B1').font.bold], ['#123456', '#ff0000', true])
})

test('total row, first and last column, column stripes, no header', async () => {
  const s = await sheet(`totalsRowCount="1" ${style('TableStyleMedium9', 'showFirstColumn="1" showLastColumn="1" showColumnStripes="1"')}`)
  assert.deepEqual([fills(s, 'A'), fills(s, 'B')], [['#4472c4', '#4472c4', '#4472c4', '#4472c4'], ['#4472c4', '#dae3f3', '#dae3f3', '#4472c4']])
  assert.equal(at(s, 'B4').border.top.style, 'thick')
  assert.deepEqual(fills(await sheet(`headerRowCount="0" ${style('TableStyleMedium2')}`)), ['#dae3f3', null, '#dae3f3', null])
})

test('custom style: stripes of several rows, and hidden rows do not count', async () => {
  const [a, b, h] = ['#111111', '#222222', '#333333']
  assert.deepEqual(fills(await sheet(style('Mine'), { rows: 7 })), [h, a, a, b, a, a, b])
  assert.deepEqual(fills(await sheet(style('Mine'), { rows: 7, hidden: [2] })), [h, a, null, a, b, a, a])
  for (const none of ['No such style', 'TableStyleDark12', 'TableStyleLight22']) assert.ok(fills(await sheet(style(none))).every(f => f === null), none)
})
