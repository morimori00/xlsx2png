import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const rel = (id, type, target) => `<Relationship Id="${id}" Type="http://x/${type}" Target="${target}"/>`
const cell = v => v === null ? '<c/>' : v === '#N/A' ? '<c t="e"><v>#N/A</v></c>' : typeof v === 'string' ? `<c t="str"><v>${v}</v></c>` : `<c><v>${v}</v></c>`
const row = (values, attrs = '') => `<row ${attrs}>${values.map(cell).join('')}</row>`
const COLORS = '<colorSeries rgb="FF0000FF"/><colorNegative rgb="FFFF00FF"/><colorAxis rgb="FF000000"/><colorMarkers rgb="FF888888"/><colorFirst rgb="FF00FFFF"/><colorLast rgb="FFFFFF00"/><colorHigh rgb="FF00FF00"/><colorLow rgb="FFFF0000"/>'
const group = (attrs, items, dates = '') => `<x14:sparklineGroup ${attrs}>${COLORS}${dates && `<xm:f>${dates}</xm:f>`}<x14:sparklines>${Object.entries(items).map(([at, f]) => `<x14:sparkline><xm:f>${f}</xm:f><xm:sqref>${at}</xm:sqref></x14:sparkline>`).join('')}</x14:sparklines></x14:sparklineGroup>`
/** Sheet with 40 px rows and 129 px columns, whose sparklines read the rows of the sheet "My Data". */
const load = async (groups, data, { sheet = '', cols = '', names = '' } = {}) => (await readWorkbook(zip({
  '_rels/.rels': `<Relationships>${rel('a', 'officeDocument', 'wb.xml')}</Relationships>`,
  'wb.xml': `<workbook><sheets><sheet name="S" r:id="r1"/><sheet name="My Data" r:id="r2"/></sheets><definedNames>${names}</definedNames></workbook>`,
  '_rels/wb.xml.rels': `<Relationships>${rel('r1', 'worksheet', 's.xml')}${rel('r2', 'worksheet', 'd.xml')}</Relationships>`,
  's.xml': `<worksheet><sheetFormatPr defaultRowHeight="30" defaultColWidth="18.4286"/>${sheet || '<sheetData/>'}<extLst><ext><x14:sparklineGroups>${groups}</x14:sparklineGroups></ext></extLst></worksheet>`,
  'd.xml': `<worksheet>${cols}<sheetData>${data}</sheetData></worksheet>`
}))).sheet(0)
const draw = async (...args) => {
  const canvas = renderSheet(await load(...args), createCanvas, 1), { data, width } = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height)
  return (x, y) => '#' + [0, 1, 2].map(i => data[((y + 1) * width + x + 1) * 4 + i].toString(16).padStart(2, '0')).join('')
}
const [WHITE, SERIES, NEGATIVE, FIRST, LAST, HIGH, LOW] = ['#ffffff', '#0000ff', '#ff00ff', '#00ffff', '#ffff00', '#00ff00', '#ff0000']
const MARKS = 'high="1" low="1" first="1" last="1" negative="1"'
/** Colour of the bars of a sparkline of `count` values in cell A1, at a height of `y` px. */
const bars = (at, count, y) => Array.from({ length: count }, (_, i) => at(Math.floor(3 + 124 * (i + 0.5) / count), y))
const one = { A1: "'My Data'!A1:E1" }

test('columns: size and place measured from Excel, the lowest value is 1 px high', async () => {
  const at = await draw(group('type="column" high="1" low="1"', one), row([4097, 3514, 2168, 1837, 1186]))
  assert.deepEqual([4, 5, 36, 37].map(y => at(10, y)), [WHITE, HIGH, HIGH, WHITE])
  assert.deepEqual([6, 7, 23, 24, 30, 31, 48, 49].map(x => at(x, 35)), [WHITE, HIGH, HIGH, WHITE, WHITE, SERIES, SERIES, WHITE])
  assert.deepEqual([[40, 10], [40, 11], [60, 25], [60, 26], [90, 29], [90, 30], [115, 35], [115, 36]].map(p => at(...p)), [WHITE, SERIES, WHITE, SERIES, WHITE, SERIES, WHITE, LOW])
})

test('columns: signs, precedence of the colours, zero, errors, axis and right to left', async () => {
  const data = row([-4, 2, 0, -1, 4]), at = await draw(group(`type="column" ${MARKS}`, one), data)
  assert.deepEqual([bars(at, 5, 20), bars(at, 5, 21), bars(at, 5, 24)], [[WHITE, SERIES, WHITE, WHITE, HIGH], [LOW, WHITE, WHITE, NEGATIVE, WHITE], [LOW, WHITE, WHITE, NEGATIVE, WHITE]])
  assert.deepEqual(bars(await draw(group('type="column" rightToLeft="1" first="1" last="1"', one), row([1, 2, '#N/A', 3, 2])), 5, 36), [LAST, SERIES, WHITE, SERIES, FIRST])
  assert.equal((await draw(group('type="column" displayXAxis="1"', one), data))(4, 21), '#666666')
  assert.equal((await draw(group('type="column" displayXAxis="1"', one), row([1, 2, 3, 2, 1])))(4, 37), WHITE, 'no axis without a zero')
})

test('win/loss: blocks of half the height, nothing for zero and empty cells', async () => {
  const at = await draw(group('type="stacked" negative="1" displayEmptyCellsAs="gap"', one), row([3, -9, 0, null, 1]))
  assert.deepEqual([4, 5, 20, 21].map(y => at(15, y)), [WHITE, SERIES, SERIES, WHITE])
  assert.deepEqual([bars(at, 5, 10), bars(at, 5, 36)], [[SERIES, WHITE, WHITE, WHITE, SERIES], [WHITE, NEGATIVE, WHITE, WHITE, WHITE]])
})

test('lines: points in the middle of their slot, markers, axis', async () => {
  const at = await draw(group(`${MARKS} markers="1" displayXAxis="1"`, one), row([-2, -4, -5, 3, 7]))
  assert.deepEqual([[15, 28], [39, 33], [64, 35], [89, 14], [114, 5]].map(p => at(...p)), [FIRST, NEGATIVE, LOW, '#888888', HIGH])
  assert.deepEqual([at(4, 22), at(4, 23), at(126, 23), at(127, 23)], [WHITE, '#666666', '#666666', WHITE])
})

test('empty cells: gap, zero (also when left out) and connected; text is zero, an error is passed', async () => {
  const gap = [40, 80, null, 50, 30], points = async (attrs, values) => {
    const s = (await load(group(attrs, one), row(values))).sparklines[0]
    return [s.points.map(p => p.value), s.min]
  }
  assert.deepEqual(await points('displayEmptyCellsAs="gap"', gap), [[40, 80, null, 50, 30], 30])
  assert.deepEqual(await points('displayEmptyCellsAs="span"', gap), [[40, 80, undefined, 50, 30], 30])
  assert.deepEqual(await points('', gap), [[40, 80, 0, 50, 30], 0])
  assert.deepEqual(await points('displayEmptyCellsAs="gap"', ['x', '#N/A', '', 5, 6]), [[0, undefined, 0, 5, 6], 0])
  const at = async how => (await draw(group(`displayEmptyCellsAs="${how}"`, one), row(gap)))(64, 14)
  assert.equal(await at('gap'), WHITE)
  assert.notEqual(await at('span'), WHITE)
})

test('limits: of each sparkline, of the group, custom', async () => {
  const data = row([1, 2]) + row([5, 9]), items = { A1: "'My Data'!A1:B1", A2: "'My Data'!A2:B2" }
  const limits = async attrs => (await load(group(attrs, items), data)).sparklines.map(s => [s.min, s.max])
  assert.deepEqual(await limits(''), [[1, 2], [5, 9]])
  assert.deepEqual(await limits('minAxisType="group" maxAxisType="group"'), [[1, 9], [1, 9]])
  assert.deepEqual(await limits('minAxisType="custom" manualMin="-3" maxAxisType="custom" manualMax="4"'), [[-3, 4], [-3, 4]])
  assert.deepEqual((await load(group('type="column"', { A1: "'My Data'!A1:B1" }), row([5, 5]))).sparklines.map(s => [s.min, s.max]), [[0, 5]])
})

test('date axis: distances follow the dates, points without a date are left out', async () => {
  const [s] = (await load(group('dateAxis="1"', one, "'My Data'!A2:E2"), row([1, 2, 3, 4, 5]) + row([46000, 46002, null, 46010, 46004]))).sparklines
  assert.deepEqual([s.slots, s.points.map(p => [p.at, p.value])], [6, [[0, 1], [1, 2], [2, 5], [5, 4]]])
})

test('hidden rows and columns, columns of data, defined names, own sheet', async () => {
  const values = async (attrs, f, data, more) => (await load(group(attrs, { B2: f }), data, more)).sparklines[0]?.points.map(p => p.value)
  const cols = { cols: '<cols><col min="2" max="3" hidden="1"/></cols>' }
  assert.deepEqual(await values('', "'My Data'!A1:D1", row([1, 2, 3, 4]), cols), [1, 4])
  assert.deepEqual(await values('displayHidden="1"', "'My Data'!A1:D1", row([1, 2, 3, 4]), cols), [1, 2, 3, 4])
  assert.deepEqual(await values('', "'My Data'!$A$1:$A$3", row([1]) + row([2], 'hidden="1"') + row([3])), [1, 3])
  assert.deepEqual(await values('', 'Sales', row([7, 8]), { names: "<definedName name=\"Sales\">'My Data'!$A$1:$B$1</definedName>" }), [7, 8])
  assert.deepEqual(await values('', 'A1:B1', '', { sheet: `<sheetData>${row([5, 6])}</sheetData>` }), [5, 6])
})

test('the used range includes cells with only a sparkline, and a merge is one box', async () => {
  const s = await load(group('type="column"', { C2: "'My Data'!A1:B1" }), row([1, 2]), { sheet: '<sheetData/><mergeCells><mergeCell ref="C2:D3"/></mergeCells>' })
  assert.deepEqual([s.rows.length, s.cols.length], [3, 4])
  const { data } = renderSheet(s, createCanvas, 1).getContext('2d').getImageData(1 + 2 * 129 + 200, 1 + 40 + 6, 1, 1)
  assert.deepEqual([...data].slice(0, 3), [0, 0, 255])
})

test('bad input is left out or gets a default', async () => {
  for (const [at, f] of [['A1', ''], ['A1', '#REF!'], ['A1', "'My Data'!A1:B2"], ['A1', 'Nowhere!A1:B1'], ['A1', '[1]X!A1:B1'], ['A1', "'My Data'!A0"], ['A1:B2', "'My Data'!A1:B1"], ['', "'My Data'!A1:B1"], ['A1', "'My Data'!A9:B9"]]) {
    const s = await load(group('displayEmptyCellsAs="gap"', { [at]: f }), row([1, 2]))
    assert.deepEqual(s.sparklines, [], `${at} ${f}`)
    renderSheet(s, createCanvas, 1)
  }
  for (const attrs of ['type="pie" lineWeight="x"', 'lineWeight="-5"', 'lineWeight="1e9" markers="1"', 'type="column" minAxisType="custom" manualMin="9" maxAxisType="custom" manualMax="-9"', 'minAxisType="custom"', 'dateAxis="1"', 'displayEmptyCellsAs="?"']) {
    renderSheet(await load(group(attrs, one), row([1, 1e308, -1e308, 2])), createCanvas, 1)
  }
  const whole = await load(group('', { A1: "'My Data'!A:A" }), row([1]) + row([2]))
  assert.ok(whole.sparklines[0].points.length <= 100000)
})
