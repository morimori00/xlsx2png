import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const rel = (id, type, target) => `<Relationship Id="${id}" Type="http://x/${type}" Target="${target}"/>`
const dxf = color => `<dxf><fill><patternFill><bgColor rgb="FF${color}"/></patternFill></fill></dxf>`
/** Sheet with values by row and the given conditional formats; sheet "休み" holds 3 in A1. */
const sheet = async (rows, rules, ext = '') => (await readWorkbook(zip({
  '_rels/.rels': `<Relationships>${rel('a', 'officeDocument', 'wb.xml')}</Relationships>`, 'wb.xml': '<workbook><sheets><sheet name="S" r:id="r1"/><sheet name="休み" r:id="r2"/></sheets></workbook>',
  '_rels/wb.xml.rels': `<Relationships>${rel('r1', 'worksheet', 's.xml')}${rel('r2', 'worksheet', 'h.xml')}${rel('r3', 'styles', 'st.xml')}</Relationships>`, 'h.xml': '<worksheet><sheetData><row><c><v>3</v></c></row></sheetData></worksheet>',
  'st.xml': `<styleSheet><dxfs>${dxf('FF0000')}${dxf('00FF00')}<dxf><font><b/><color rgb="FF0000FF"/></font><numFmt numFmtId="200" formatCode="0.0"/></dxf></dxfs></styleSheet>`,
  's.xml': `<worksheet><sheetData>${rows.map(r => `<row>${r.map(v => v === null ? '<c/>' : typeof v === 'number' ? `<c><v>${v}</v></c>` : `<c t="str"><v>${v}</v></c>`).join('')}</row>`).join('')}</sheetData>${rules}${ext}</worksheet>`
}))).sheet(0)
const rule = (ref, attrs, body = '') => `<conditionalFormatting sqref="${ref}"><cfRule ${attrs}>${body}</cfRule></conditionalFormatting>`
const fills = s => { const out = {}; for (const { r, c, style } of s.cells) if (style.fill) out['ABCDEFG'[c] + (r + 1)] = style.fill; return out }
const RED = '#ff0000', GREEN = '#00ff00'

test('cell, formula and statistics rules', async () => {
  const rows = [[1, 5], [2, 5], [3, 'x'], [4, null]]
  const cases = [
    ['type="cellIs" operator="greaterThan" dxfId="0"', '<formula>2</formula>', 'A1:A4', ['A3', 'A4']], ['type="cellIs" operator="between" dxfId="0"', '<formula>3</formula><formula>2</formula>', 'A1:A4', ['A2', 'A3']],
    ['type="expression" dxfId="0"', '<formula>$A1=休み!$A$1</formula>', 'A1:B4', ['A3', 'B3']], ['type="expression" dxfId="0"', '<formula>B1=""</formula>', 'B1:B4', ['B4']],
    ['type="duplicateValues" dxfId="0"', '', 'A1:B4', ['B1', 'B2']], ['type="top10" rank="2" dxfId="0"', '', 'A1:A4', ['A3', 'A4']], ['type="top10" rank="25" percent="1" bottom="1" dxfId="0"', '', 'A1:A4', ['A1']],
    ['type="aboveAverage" aboveAverage="0" dxfId="0"', '', 'A1:A4', ['A1', 'A2']], ['type="containsText" text="X" dxfId="0"', '', 'A1:B4', ['B3']]
  ]
  for (const [attrs, body, ref, want] of cases) assert.deepEqual(fills(await sheet(rows, rule(ref, `priority="1" ${attrs}`, body))), Object.fromEntries(want.map(k => [k, RED])), attrs)
})

test('priority, stopIfTrue and the font and number format of a rule', async () => {
  const over = (n, priority, dxf, more = '') => rule('A1:A2', `type="cellIs" operator="greaterThan" priority="${priority}" dxfId="${dxf}" ${more}`, `<formula>${n}</formula>`)
  assert.deepEqual(fills(await sheet([[1], [9]], over(0, 2, 1) + over(5, 1, 0))), { A1: GREEN, A2: RED })
  const s = await sheet([[1], [9]], over(0, 2, 2) + over(5, 1, 0, 'stopIfTrue="1"')), [a, b] = s.cells
  assert.deepEqual([a.text, a.style.font.bold, a.style.font.color, b.text, b.style.font.bold], ['1.0', true, '#0000ff', '9', false])
})

test('colour scales, icons and data bars', async () => {
  const limits = (...t) => t.map(x => `<cfvo type="${x}" val="50"/>`).join(''), rows = [[0], [5], [10]]
  assert.deepEqual(fills(await sheet(rows, rule('A1:A3', 'type="colorScale" priority="1"', `<colorScale>${limits('min', 'max')}<color rgb="FF000000"/><color rgb="FFFFFFFF"/></colorScale>`))), { A1: '#000000', A2: '#808080', A3: '#ffffff' })
  const icons = await sheet(rows, rule('A1:A3', 'type="iconSet" priority="1"', `<iconSet iconSet="3Arrows" showValue="0"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>`))
  assert.deepEqual(icons.cells.map(c => [c.icon, c.text]), [[['3Arrows', 0], ''], [['3Arrows', 1], ''], [['3Arrows', 2], '']])
  const bars = await sheet([[-5], [0], [15]], rule('A1:A3', 'type="dataBar" priority="1"', `<dataBar>${limits('min', 'max')}<color rgb="FF00FF00"/></dataBar><extLst><ext><x:id>{1}</x:id></ext></extLst>`),
    '<extLst><ext><x:conditionalFormattings><x:conditionalFormatting><x:cfRule type="dataBar" id="{1}"><x:dataBar minLength="0" maxLength="100" gradient="0"><x:cfvo type="autoMin"/><x:cfvo type="autoMax"/><x:negativeFillColor rgb="FFFF0000"/></x:dataBar></x:cfRule><sqref>A1:A3</sqref></x:conditionalFormatting></x:conditionalFormattings></ext></extLst>')
  assert.deepEqual(bars.cells.map(({ bar: b }) => [b.from, b.to, b.color, b.axis, b.gradient]), [[0, 0.25, RED, 0.25, false], [0.25, 0.25, GREEN, 0.25, false], [0.25, 1, GREEN, 0.25, false]])
  const canvas = renderSheet({ ...bars, showGrid: false }, createCanvas, 1), at = (x, y) => [...canvas.getContext('2d').getImageData(x, y, 1, 1).data].slice(0, 3).join()
  assert.deepEqual([at(8, 10), at(30, 50), at(30, 10)], ['255,0,0', '0,255,0', '255,255,255'])
})

test('a rule that cannot be worked out is reported and leaves the cells alone', async t => {
  const warn = t.mock.method(console, 'warn', () => {})
  assert.deepEqual(fills(await sheet([[1]], rule('A1', 'type="expression" priority="1" dxfId="0"', '<formula>LAMBDA(1)</formula>') + rule('A1', 'type="expression" priority="2" dxfId="1"', '<formula>TRUE</formula>'))), { A1: GREEN })
  assert.match(warn.mock.calls[0].arguments[0], /LAMBDA is not supported/)
})
