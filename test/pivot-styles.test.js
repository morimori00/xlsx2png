import test from 'node:test'
import assert from 'node:assert/strict'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const rel = (id, type, target) => `<Relationship Id="${id}" Type="http://x/${type}" Target="${target}"/>`
const NORMAL = '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>'
// A style with a fill of its own for each region: #000001, #000002, ...
const TYPES = ['wholeTable', 'pageFieldLabels', 'pageFieldValues', 'firstColumnStripe', 'secondColumnStripe', 'firstRowStripe', 'secondRowStripe', 'firstColumn', 'headerRow', 'firstHeaderCell',
  'firstSubtotalColumn', 'secondSubtotalColumn', 'thirdSubtotalColumn', 'blankRow', 'firstSubtotalRow', 'secondSubtotalRow', 'thirdSubtotalRow', 'firstColumnSubheading', 'secondColumnSubheading',
  'thirdColumnSubheading', 'firstRowSubheading', 'secondRowSubheading', 'thirdRowSubheading', 'lastColumn', 'totalRow']
const dxf = i => `<dxf><fill><patternFill><bgColor rgb="FF${String(i + 1).padStart(6, '0')}"/></patternFill></fill></dxf>`
const LINES = '<dxf><border><left style="thin"/><vertical style="thin"/><horizontal style="thin"/></border></dxf><dxf><border><left/><bottom style="thick"/><vertical/></border></dxf>'

/** Sheet with a pivot table; every cell of the sheet has the value 1 or, with `styled`, a fill of its own. */
const sheet = async (pivot, { rows = 12, hidden = [], styled = false } = {}) => (await readWorkbook(zip({
  '_rels/.rels': `<Relationships>${rel('a', 'officeDocument', 'wb.xml')}</Relationships>`, 'wb.xml': '<workbook><sheets><sheet name="S" r:id="r1"/></sheets></workbook>',
  '_rels/wb.xml.rels': `<Relationships>${rel('r1', 'worksheet', 's.xml')}${rel('r2', 'styles', 'st.xml')}</Relationships>`, '_rels/s.xml.rels': `<Relationships>${rel('p', 'pivotTable', 'p.xml')}</Relationships>`,
  'st.xml': `<styleSheet><fonts>${NORMAL}</fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF123456"/></patternFill></fill></fills>
    <cellXfs><xf fontId="0" fillId="0"/><xf fontId="0" fillId="1"/></cellXfs><dxfs>${TYPES.map((_, i) => dxf(i)).join('')}${LINES}</dxfs>
    <tableStyles><tableStyle name="All">${TYPES.map((type, i) => `<tableStyleElement type="${type}" dxfId="${i}"/>`).join('')}</tableStyle>
    <tableStyle name="Lines"><tableStyleElement type="wholeTable" dxfId="${TYPES.length}"/><tableStyleElement type="headerRow" dxfId="${TYPES.length + 1}"/></tableStyle></tableStyles></styleSheet>`,
  's.xml': `<worksheet><sheetData>${Array.from({ length: rows }, (_, r) => `<row r="${r + 1}" ${hidden.includes(r) ? 'hidden="1"' : ''}><c ${styled ? 's="1"' : ''}><v>1</v></c></row>`).join('')}</sheetData></worksheet>`,
  'p.xml': `<pivotTableDefinition ${pivot}</pivotTableDefinition>`
}))).sheet(0)
const info = (name = 'All', more = '') => `<pivotTableStyleInfo name="${name}" showRowHeaders="1" showColHeaders="1" ${more}/>`
const fields = (tag, xs) => `<${tag}>${xs.map(x => `<field x="${x}"/>`).join('')}</${tag}>`
const at = (s, ref) => s.cells.find(({ r, c }) => 'ABCDEFGHIJ'[c] + (r + 1) === ref)?.style
/** The regions seen in a range, row by row. */
const regions = (s, r, r2, c, c2) => Array.from({ length: r2 - r + 1 }, (_, i) => Array.from({ length: c2 - c + 1 }, (_, j) => {
  const fill = s.cells.find(cell => cell.r === r + i && cell.c === c + j)?.style.fill
  return fill ? TYPES[+fill.slice(1) - 1] : null
}).join(' '))

const COMPACT = `><location ref="A1:C7" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/><pivotFields><pivotField/><pivotField/><pivotField/></pivotFields>${fields('rowFields', [0, 1])}
  <rowItems><i><x/></i><i r="1"><x/></i><i t="default"><x/></i><i t="blank"><x/></i><i t="grand"><x/></i></rowItems>${fields('colFields', [2])}<colItems><i><x/></i><i t="grand"><x/></i></colItems>`

test('compact form: header, headings, subtotals, blank rows and grand totals', async () => {
  assert.deepEqual(regions(await sheet(COMPACT + info()), 0, 6, 0, 2), [
    'firstHeaderCell headerRow headerRow', 'headerRow firstColumnSubheading lastColumn', 'firstRowSubheading firstRowSubheading lastColumn', 'firstColumn wholeTable lastColumn',
    'firstSubtotalRow firstSubtotalRow lastColumn', 'blankRow blankRow lastColumn', 'totalRow totalRow totalRow'])
  const off = '<pivotTableStyleInfo name="All" showRowHeaders="0" showColHeaders="0" showLastColumn="0"/>'
  assert.deepEqual(new Set(regions(await sheet(COMPACT + off), 0, 4, 0, 2)), new Set(['wholeTable wholeTable wholeTable']))
})

test('tabular form: headings stand beside their group; subtotal columns and levels alternate', async () => {
  const form = 'compact="0" outline="0"', field = `<pivotField ${form}/>`
  const s = await sheet(`><location ref="A1:G8" firstHeaderRow="1" firstDataRow="3" firstDataCol="3"/><pivotFields>${field.repeat(5)}</pivotFields>${fields('rowFields', [0, 1, 2])}
    <rowItems><i><x/><x/><x/></i><i r="2"><x v="1"/></i><i t="default" r="1"><x/></i><i t="default"><x/></i><i t="grand"><x/></i></rowItems>
    ${fields('colFields', [3, 4])}<colItems><i><x/><x/></i><i r="1"><x v="1"/></i><i t="default"><x/></i><i t="grand"><x/></i></colItems>${info()}`)
  const line = (...names) => names.join(' '), plain = 'wholeTable wholeTable firstSubtotalColumn lastColumn'
  assert.deepEqual(regions(s, 1, 7, 0, 6), [
    line('firstHeaderCell firstHeaderCell firstHeaderCell', 'firstColumnSubheading firstColumnSubheading firstColumnSubheading lastColumn'),
    line('headerRow headerRow headerRow', 'secondColumnSubheading secondColumnSubheading firstColumnSubheading lastColumn'),
    line('firstRowSubheading secondRowSubheading firstColumn', plain), line('firstRowSubheading secondRowSubheading firstColumn', plain),
    line('firstRowSubheading', 'secondSubtotalRow '.repeat(5) + 'lastColumn'), line('firstSubtotalRow '.repeat(6) + 'lastColumn'), Array(7).fill('totalRow').join(' ')])
})

test('stripes start at the data', async () => {
  const banded = more => sheet(COMPACT.replace('ref="A1:C7"', 'ref="A1:E7"').replace(/<colItems>.*/s, '') + info('All', more))
  assert.equal(regions(await banded('showColStripes="1"'), 3, 3, 0, 4)[0], 'firstColumn firstColumnStripe secondColumnStripe firstColumnStripe secondColumnStripe')
  assert.equal(regions(await banded('showRowStripes="1"'), 3, 3, 0, 4)[0], 'firstColumn' + ' secondRowStripe'.repeat(4))
})

test('report filters lie above the pivot table, in several columns too', async () => {
  const filters = more => sheet(`${more} ${COMPACT.replace('A1:C7', 'A5:C11')}<pageFields>${'<pageField/>'.repeat(3)}</pageFields>${info()}`)
  const pair = 'pageFieldLabels pageFieldValues'
  assert.deepEqual(regions(await filters(''), 0, 3, 0, 4), [`${pair}   `, `${pair}   `, `${pair}   `, '    '])
  assert.deepEqual(regions(await filters('pageWrap="2"'), 0, 3, 0, 4), ['    ', `${pair}  ${pair}`, `${pair}   `, '    '])
  assert.deepEqual(regions(await filters('pageWrap="1" pageOverThenDown="1"'), 0, 3, 0, 4), [`${pair}   `, `${pair}   `, `${pair}   `, '    '])
})

test('lines: a later element replaces or removes those of an earlier one, also in the neighbour', async () => {
  const s = await sheet(COMPACT + info('Lines'))
  const styles = ref => Object.fromEntries(Object.entries(at(s, ref).border).map(([side, line]) => [side, line?.style ?? null]))
  assert.deepEqual(styles('A2'), { top: 'thin', bottom: 'thick', left: null, right: null })
  assert.deepEqual(styles('A3'), { top: 'thick', bottom: 'thin', left: 'thin', right: 'thin' })
  assert.equal(at(await sheet(COMPACT + info('Lines'), { hidden: [1] }), 'A3').border.top.style, 'thick')
})

test('built-in styles, and the formatting of the cell itself wins', async () => {
  const s = await sheet(COMPACT + info('PivotStyleLight16')), head = at(s, 'A1'), heading = at(s, 'A3')
  assert.deepEqual([head.fill, head.font.bold, heading.fill, heading.font.bold, at(s, 'A4').font.bold, at(s, 'A7').fill], ['#dae3f3', true, null, true, false, '#dae3f3'])
  assert.equal((at(await sheet(COMPACT + info('PivotStyleLight15')), 'A1')).fill, '#d9d9d9')
  assert.equal(at(await sheet(COMPACT + info('PivotStyleDark28')), 'A1').font.color, '#ffffff')
  assert.equal(at(await sheet(COMPACT + info('PivotStyleMedium9'), { styled: true }), 'A1').fill, '#123456')
  for (const none of ['', 'No such style', 'PivotStyleLight29', 'PivotStyleDark0']) assert.ok((await sheet(COMPACT + info(none))).cells.every(c => !c.style.fill), none)
})

test('a damaged part is left out', async () => {
  const s = await sheet('><location ref="A1:C7"')
  assert.deepEqual([s.cells.length, s.cells.every(c => !c.style.fill)], [12, true])
})

test('bad input neither throws nor runs away', async () => {
  const start = Date.now()
  for (const bad of ['>', `>${info()}`, `><location/>${info()}`, `><location ref="C7:A1"/>${info()}`, `><location ref="A0:ZZZZZ9"/>${info()}`, `><location ref="?" firstDataRow="x"/>${info()}`]) {
    assert.ok((await sheet(bad)).cells.every(c => !c.style.fill), bad)
  }
  const many = Array(20000).fill('<i r="99999"><x/><x/></i><i r="-1"><x/></i><i t="default" r="1e99"/>').join('')
  const s = await sheet(`pageWrap="1"><location ref="A1:XFD1048576" firstDataRow="4e9" firstDataCol="-5"/>${fields('rowFields', Array(20000).fill(-7))}<rowItems>${many}</rowItems>
    ${fields('colFields', Array(20000).fill(-2))}<colItems>${many}</colItems><pageFields>${'<pageField/>'.repeat(20000)}</pageFields>${info('All', 'showRowStripes="1" showColStripes="1"')}`)
  assert.ok(s.cells.length < 4e5)
  assert.ok(Date.now() - start < 20000)
})
