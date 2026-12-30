import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const rel = (id, type, target) => `<Relationship Id="${id}" Type="http://x/${type}" Target="${target}"/>`
/** Sheet with one row of cells; `view` are the attributes of its sheetView. Styles: 1 is 0.00, 2 a dash for zero, 3 h:mm. */
const sheet = async (view, cells, more = '') => (await readWorkbook(zip({
  '_rels/.rels': `<Relationships>${rel('a', 'officeDocument', 'wb.xml')}</Relationships>`, 'wb.xml': '<workbook><sheets><sheet name="S" r:id="r1"/></sheets></workbook>',
  '_rels/wb.xml.rels': `<Relationships>${rel('r1', 'worksheet', 's.xml')}${rel('r2', 'styles', 'st.xml')}</Relationships>`,
  'st.xml': `<styleSheet><numFmts><numFmt numFmtId="200" formatCode="0;-0;&quot;-&quot;"/></numFmts><cellXfs><xf/><xf numFmtId="2"/><xf numFmtId="200"/><xf numFmtId="20"/></cellXfs>
    <dxfs><dxf><numFmt numFmtId="201" formatCode="&quot;none&quot;"/><fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill></dxf><dxf><numFmt numFmtId="202" formatCode="0;-0;&quot;none&quot;"/></dxf></dxfs></styleSheet>`,
  's.xml': `<worksheet>${view === null ? '' : `<sheetViews><sheetView ${view} workbookViewId="0"/></sheetViews>`}<sheetData><row>${cells}</row></sheetData>${more}</worksheet>`
}))).sheet(0)
/** The columns that have ink when the sheet is drawn without gridlines. */
const inked = s => {
  const canvas = renderSheet({ ...s, showGrid: false }, createCanvas, 1), { width, height } = canvas, { data } = canvas.getContext('2d').getImageData(0, 0, width, height), found = new Set()
  for (let i = 0; i < data.length; i += 4) if (data[i] < 128) found.add('ABCDEFG'[Math.floor((i / 4 % width - 1) / 64)])
  return [...found].sort().join('')
}
const ZEROS = '<c><v>0</v></c><c s="1"><f>1-1</f><v>0</v></c><c s="2"><v>0</v></c><c s="3"><v>-0</v></c>'

// As measured in Excel for Mac 16.94: the dash, a section of its own for zeros, stays.
test('showZeros="0" hides zeros and formulas that give them, unless their format has a section for zeros', async () => {
  assert.equal(inked(await sheet('showZeros="0"', ZEROS)), 'C')
  assert.equal(inked(await sheet('showZeros="false"', ZEROS)), 'C')
})

test('zeros stay without the attribute, when it is on, and when it is nonsense', async () => {
  for (const view of [null, '', 'showZeros="1"', 'showZeros="true"', 'showZeros="x"']) assert.equal(inked(await sheet(view, ZEROS)), 'ABCD', view)
})

test('only the number zero is hidden', async () => {
  const cells = '<c s="1"><v>0.004</v></c><c t="str"><v>0</v></c><c t="b"><v>0</v></c><c t="e"><v>#N/A</v></c><c t="inlineStr"><is><t>0</t></is></c><c><v>0</v></c><c><v>-1</v></c>'
  assert.equal(inked(await sheet('showZeros="0"', cells)), 'ABCDEG')
})

test('a hidden zero still stops the text of its neighbour', async () => {
  const long = '<c t="str"><v>HHHH HHHH HHHH HHHH</v></c>'
  assert.equal(inked(await sheet('showZeros="0"', `${long}<c><v>0</v></c><c/>`)), 'A')
  assert.match(inked(await sheet('showZeros="0"', `${long}<c/><c/>`)), /^AB/)
})

test('a conditional format colours a hidden zero but does not show it', async () => {
  const s = await sheet('showZeros="0"', '<c><v>0</v></c><c><v>5</v></c>', '<conditionalFormatting sqref="A1:B1"><cfRule type="cellIs" operator="lessThan" priority="1" dxfId="0"><formula>9</formula></cfRule></conditionalFormatting>')
  assert.deepEqual(s.cells.map(c => c.style.fill), ['#ffff00', '#ffff00'])
  assert.equal(inked(s), 'B')
})

test('a conditional format with a section for zeros shows them', async () => {
  const rule = '<conditionalFormatting sqref="A1:C1"><cfRule type="cellIs" operator="equal" priority="1" dxfId="1"><formula>0</formula></cfRule></conditionalFormatting>'
  assert.equal(inked(await sheet('showZeros="0"', '<c><v>0</v></c><c s="2"><v>0</v></c>', rule)), 'AB')
  assert.equal(inked(await sheet('showZeros="0"', '<c s="2"><v>0</v></c>', rule.replace('dxfId="1"', 'dxfId="0"'))), '')
})

test('the sample hides its zeros on the first sheet only', async () => {
  const book = await readWorkbook(await readFile(new URL('samples/hide-zeros.xlsx', import.meta.url)))
  const [hidden, shown] = [await book.sheet(0), await book.sheet(1)].map(s => s.cells.filter(c => c.hidden).length)
  assert.deepEqual([hidden > 20, shown], [true, 0])
})
