import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas } from '@napi-rs/canvas'
import { renderSheet } from '../src/render.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const RED = '#ff0000', BLUE = '#0000ff', YELLOW = '#ffff00', BLACK = '#000000', WHITE = '#ffffff'
const rel = (id, type, target) => `<Relationship Id="${id}" Type="x/${type}" Target="${target}"/>`
const pattern = (type, fg, bg) => `<patternFill${type ? ` patternType="${type}"` : ''}>${fg ? `<fgColor rgb="FF${fg.slice(1)}"/>` : ''}${bg ? `<bgColor rgb="FF${bg.slice(1)}"/>` : ''}</patternFill>`
const gradient = (attrs, ...stops) => `<gradientFill ${attrs}>${stops.map(([p, c]) => `<stop position="${p}"><color rgb="FF${c.slice(1)}"/></stop>`).join('')}</gradientFill>`

/** A row of cells of 40 x 40 px, one per fill; `dxfs` and `extra` go into the styles and the sheet. */
const book = (fills, { dxfs = [], extra = '', styles = '', table = '' } = {}) => readWorkbook(zip({
  '_rels/.rels': `<R>${rel('a', 'officeDocument', 'wb.xml')}</R>`,
  'wb.xml': '<workbook><sheets><sheet name="S" id="s"/></sheets></workbook>', '_rels/wb.xml.rels': `<R>${rel('s', 'worksheet', 's.xml')}${rel('t', 'styles', 'st.xml')}</R>`,
  'st.xml': `<styleSheet><fills>${fills.map(f => `<fill>${f}</fill>`).join('')}</fills><cellXfs>${fills.map((_, i) => `<xf fillId="${i}"/>`).join('')}</cellXfs><dxfs>${dxfs.map(f => `<dxf><fill>${f}</fill></dxf>`).join('')}</dxfs>${styles}</styleSheet>`,
  's.xml': `<worksheet><sheetViews><sheetView showGridLines="0"/></sheetViews><cols><col min="1" max="50" width="5.7142858"/></cols><sheetData><row r="1" ht="30">${fills.map((_, i) => `<c s="${i}"><v>1</v></c>`).join('')}</row></sheetData>${extra}</worksheet>`,
  '_rels/s.xml.rels': `<R>${table && rel('q', 'table', 't.xml')}</R>`, 't.xml': table || '<table/>'
})).then(b => b.sheet(0))

async function draw(fills, { scale = 1, ...options } = {}) {
  const sheet = await book(fills, options)
  for (const cell of sheet.cells) cell.text = ''
  const canvas = renderSheet(sheet, createCanvas, scale), { data, width } = canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height)
  /** Colour of the pixel at x, y of cell i. */
  return (i, x, y) => { const p = (Math.floor((y + 1) * scale) * width + Math.floor((i * 40 + x + 1) * scale)) * 4; return '#' + [...data.subarray(p, p + 3)].map(v => v.toString(16).padStart(2, '0')).join('') }
}
const near = (a, b, slack = 8) => [1, 3, 5].every(i => Math.abs(parseInt(a.slice(i, i + 2), 16) - parseInt(b.slice(i, i + 2), 16)) <= slack)
const isNear = (a, b, slack) => assert.ok(near(a, b, slack), `${a} is not ${b}`)

test('patterns are drawn dot by dot, as in the pictures of the standard', async () => {
  // Share of the dots in the pattern colour, and the first four rows.
  const want = {
    gray0625: [1 / 16, '........ .......# ........ ...#....'], gray125: [1 / 8, '........ ...#...# ........ .#...#..'], lightGray: [1 / 4, '.#...#.. ...#...# .#...#.. ...#...#'],
    mediumGray: [1 / 2, '#.#.#.#. .#.#.#.# #.#.#.#. .#.#.#.#'], darkGray: [3 / 4, '.###.### ##.###.# .###.### ##.###.#'], lightHorizontal: [1 / 4, '........ ######## ........ ........'],
    lightVertical: [1 / 4, '#...#... #...#... #...#... #...#...'], lightDown: [1 / 4, '..#...#. ...#...# #...#... .#...#..'], lightUp: [1 / 4, '...#...# ..#...#. .#...#.. #...#...'],
    lightGrid: [7 / 16, '...#...# ######## ...#...# ...#...#'], lightTrellis: [3 / 8, '#.#.#.#. ...#...# #.#.#.#. .#...#..'], darkHorizontal: [1 / 2, '........ ######## ######## ........'],
    darkVertical: [1 / 2, '#..##..# #..##..# #..##..# #..##..#'], darkDown: [1 / 2, '..##..## #..##..# ##..##.. .##..##.'], darkUp: [1 / 2, '..##..## .##..##. ##..##.. #..##..#'],
    darkGrid: [1 / 2, '..##..## ..##..## ##..##.. ##..##..'], darkTrellis: [3 / 4, '..##..## ######## ##..##.. ########']
  }
  const types = Object.keys(want)
  for (const scale of [1, 2]) {
    const at = await draw(types.map(t => pattern(t, RED, YELLOW)), { scale })
    for (const [i, type] of types.entries()) {
      const dots = Array.from({ length: 40 }, (_, y) => Array.from({ length: 40 }, (_, x) => ({ [RED]: '#', [YELLOW]: '.' })[at(i, x, y)] ?? '?').join(''))
      assert.equal(dots.slice(0, 4).map(r => r.slice(0, 8)).join(' '), want[type][1], `${type} at scale ${scale}`)
      assert.equal(dots.join('').replaceAll('.', '').length / 1600, want[type][0], type)
    }
  }
})

test('dots stay sharp at any scale', async () => {
  for (const scale of [0.5, 1.3, 2.5]) {
    const at = await draw([pattern('mediumGray', RED, YELLOW)], { scale }), seen = new Set()
    for (let y = 2; y < 38; y += 0.5) for (let x = 2; x < 38; x += 0.5) seen.add(at(0, x, y))
    assert.deepEqual([...seen].sort(), [RED, YELLOW], `scale ${scale}`)
  }
})

test('automatic colours are black on white; solid and none stay as they were', async () => {
  const at = await draw([pattern('lightHorizontal'), pattern('lightHorizontal', RED), pattern('solid', RED, YELLOW), pattern('none', RED, YELLOW), pattern('nonsense', RED, YELLOW), pattern('constructor', RED, YELLOW), '<patternFill/>', ''])
  assert.deepEqual([at(0, 9, 0), at(0, 9, 1), at(1, 9, 0), at(1, 9, 1)], [WHITE, BLACK, WHITE, RED])
  assert.deepEqual([2, 3, 4, 5, 6, 7].map(i => at(i, 9, 1)), [RED, WHITE, YELLOW, YELLOW, WHITE, WHITE])
})

test('linear gradients follow their angle', async () => {
  const angles = [0, 90, 180, 270, 45, 225, 405], at = await draw(angles.map(a => gradient(`degree="${a}"`, [0, RED], [1, BLUE])))
  const corners = i => [[1, 1], [38, 1], [1, 38], [38, 38]].map(([x, y]) => at(i, x, y)), middle = '#800080'
  for (const [i, want] of [[RED, BLUE, RED, BLUE], [RED, RED, BLUE, BLUE], [BLUE, RED, BLUE, RED], [BLUE, BLUE, RED, RED], [RED, middle, middle, BLUE], [BLUE, middle, middle, RED], [RED, middle, middle, BLUE]].entries()) {
    corners(i).forEach((c, k) => isNear(c, want[k], 20))
    isNear(at(i, 20, 20), middle)
  }
})

test('in a wide cell a gradient of 45 degrees still runs from corner to corner', async () => {
  const at = await draw([gradient('degree="45"', [0, RED], [1, BLUE]), pattern('none')], { extra: '<mergeCells><mergeCell ref="A1:B1"/></mergeCells>' })
  isNear(at(0, 1, 1), RED, 20); isNear(at(0, 78, 38), BLUE, 20); isNear(at(0, 1, 38), '#800080', 20); isNear(at(0, 78, 1), '#800080', 20)
})

test('path gradients spread from their inner rectangle', async () => {
  const stops = [[0, WHITE], [1, BLUE]]
  const at = await draw([gradient('type="path" left="0.25" right="0.75" top="0.25" bottom="0.75"', ...stops), gradient('type="path"', ...stops), gradient('type="path" left="1" right="1" top="1" bottom="1"', ...stops)])
  for (const [x, y] of [[12, 12], [20, 20], [28, 28]]) assert.equal(at(0, x, y), WHITE)
  for (const [x, y] of [[20, 0], [20, 39], [0, 20], [39, 20], [0, 0], [39, 39]]) isNear(at(0, x, y), BLUE, 40)
  for (const [x, y] of [[20, 5], [5, 20], [35, 20], [20, 35], [5, 5], [35, 35]]) isNear(at(0, x, y), '#8080ff', 30)
  isNear(at(1, 0, 0), WHITE, 20); isNear(at(1, 39, 0), BLUE, 20); isNear(at(1, 0, 39), BLUE, 20); isNear(at(1, 20, 20), '#8080ff', 12)
  isNear(at(2, 39, 39), WHITE, 20); isNear(at(2, 39, 0), BLUE, 20); isNear(at(2, 0, 39), BLUE, 20)
})

test('bad gradients end in something sane', async () => {
  const many = Array.from({ length: 5000 }, () => [0, RED])
  const at = await draw([gradient(''), gradient('', [0.5, RED]), gradient('degree="x"', ['x', RED], [9, BLUE]), gradient('degree="1e308"', [0, RED], [0, RED]), gradient('type="path" left="9" right="-1" top="0.8" bottom="0.2"', [1, BLUE], [0, WHITE]), gradient('', ...many),
    '<gradientFill><stop position="0"/><stop position="1"><color rgb="FFFF0000"/></stop></gradientFill>'])
  assert.equal(at(0, 20, 20), WHITE)
  for (const i of [1, 3, 5, 6]) assert.equal(at(i, 20, 20), RED)
  isNear(at(2, 1, 20), RED, 20); isNear(at(2, 38, 20), BLUE, 20)
  isNear(at(4, 0, 20), BLUE, 20); isNear(at(4, 39, 32), WHITE, 20)
})

// Measured in Excel for Mac 16.94, as the angle in a wide cell: a format with only a background keeps the pattern of the cell.
test('conditional formats draw patterns and gradients; what they do not name shows the fill of the cell', async () => {
  const dxfs = [pattern('lightHorizontal', RED, YELLOW), pattern('lightHorizontal', RED), pattern('', '', BLUE), gradient('degree="90"', [0, RED], [1, BLUE]), '<patternFill patternType="lightHorizontal"><bgColor auto="1"/></patternFill>']
  const rule = (ref, id) => `<conditionalFormatting sqref="${ref}"><cfRule type="cellIs" operator="equal" priority="${id + 1}" dxfId="${id}"><formula>1</formula></cfRule></conditionalFormatting>`
  const at = await draw([pattern('solid', BLUE), pattern('solid', BLUE), pattern('none'), pattern('lightHorizontal', RED, YELLOW), pattern('none'), pattern('solid', BLUE)], { dxfs, extra: rule('A1', 0) + rule('B1:C1', 1) + rule('D1', 2) + rule('E1', 3) + rule('F1', 4) })
  assert.deepEqual([0, 1, 2, 3, 5].map(i => [at(i, 9, 0), at(i, 9, 1)]), [[YELLOW, RED], [BLUE, RED], [WHITE, RED], [BLUE, RED], [WHITE, BLACK]])
  isNear(at(4, 20, 1), RED, 20); isNear(at(4, 20, 38), BLUE, 20)
})

test('table styles draw patterns, over the fill of the whole table if they name no background', async () => {
  const at = await draw([pattern('none'), pattern('none'), pattern('solid', RED)], {
    dxfs: [pattern('solid', '', YELLOW), pattern('lightHorizontal', RED)],
    styles: '<tableStyles><tableStyle name="T"><tableStyleElement type="wholeTable" dxfId="0"/><tableStyleElement type="firstColumn" dxfId="1"/></tableStyle></tableStyles>',
    table: '<table ref="A1:C1" headerRowCount="0"><tableStyleInfo name="T" showFirstColumn="1"/></table>'
  })
  assert.deepEqual([0, 1, 2].map(i => [at(i, 9, 0), at(i, 9, 1)]), [[YELLOW, RED], [YELLOW, YELLOW], [RED, RED]])
})
