import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { createCanvas } from '@napi-rs/canvas'
import { sheetToPng } from '../src/index.js'
import { renderSheet } from '../src/render.js'
import { richLines } from '../src/rich.js'
import { wrap } from '../src/text.js'
import { readWorkbook } from '../src/xlsx.js'
import { zip } from './zip.js'

const NS = 'http://schemas.openxmlformats.org', REL = `${NS}/officeDocument/2006/relationships`
/** The sheet with the given rows, shared strings and fonts; every font also is a cell style. */
const read = async (rows, strings = '', fonts = '<font><sz val="11"/><name val="Arial"/></font>', xf = '') => (await readWorkbook(zip({
  '_rels/.rels': `<Relationships><Relationship Id="r1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  'xl/workbook.xml': `<workbook xmlns="${NS}/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets><sheet name="A" sheetId="1" r:id="r1"/></sheets></workbook>`,
  'xl/_rels/workbook.xml.rels': `<Relationships>${['worksheet', 'sharedStrings', 'styles'].map((t, i) => `<Relationship Id="r${i + 1}" Type="${REL}/${t}" Target="${t}.xml"/>`).join('')}</Relationships>`,
  'xl/worksheet.xml': `<worksheet><sheetData>${rows}</sheetData></worksheet>`,
  'xl/sharedStrings.xml': `<sst>${strings}</sst>`,
  'xl/styles.xml': `<styleSheet><fonts>${fonts}</fonts><cellXfs>${(fonts.match(/<font>/g) ?? []).map((_, i) => `<xf fontId="${i}">${xf}</xf>`).join('')}</cellXfs></styleSheet>`
}))).sheet(0)

const RED = '<color rgb="FFFF0000"/>', r = (text, props) => `<r>${props === undefined ? '' : `<rPr>${props}</rPr>`}<t>${text}</t></r>`
const shared = '<row r="1"><c r="A1" t="s"><v>0</v></c></row>'

/** Width, height and the box around the pixels that `pick` accepts. */
const ink = (sheet, pick = (r, g, b) => r < 150 && r + g + b < 380) => {
  const canvas = renderSheet({ ...sheet, showGrid: false }, createCanvas, 1), { width, height } = canvas, { data } = canvas.getContext('2d').getImageData(0, 0, width, height)
  const box = { width, height, left: width, top: height, right: -1, bottom: -1 }
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const i = (y * width + x) * 4
      if (!pick(data[i], data[i + 1], data[i + 2])) continue
      box.left = Math.min(box.left, x); box.right = Math.max(box.right, x); box.top = Math.min(box.top, y); box.bottom = Math.max(box.bottom, y)
    }
  }
  return box
}
const red = (r, g, b) => r > 200 && g < 100 && b < 100

test('reads the runs of shared and inline strings', async () => {
  const runs = r('a ') + r('b', `<b/><i val="0"/><u/><strike/><sz val="14"/>${RED}<rFont val="Times New Roman"/>`) + r('', RED) + '<rPh sb="0" eb="1"><t>x</t></rPh>'
  const { cells, fonts } = await read(`<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is>${runs}</is></c><c r="C1" t="s"><v>1</v></c></row>`, `<si>${runs}</si><si>${r('plain')}</si>`)
  const want = [{ text: 'a ', font: null }, { text: 'b', font: { name: 'Times New Roman', size: 14, bold: true, italic: false, strike: true, underline: true, color: '#ff0000', script: undefined } }]
  assert.deepEqual([cells[0].text, cells[0].runs, cells[1].runs, cells[2].runs], ['a b', want, want, undefined])
  assert.ok(fonts.has('Times New Roman'))
})

test('a run has its own style and what it leaves out from the standard font, or that of the cell if it has none', async () => {
  const sheet = await read(shared.replace('t="s"', 't="s" s="1"'), `<si>${r('one')}${r('two', '<sz val="11"/>')}${r('three', '<b/>')}</si>`, `<font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="20"/>${RED}<name val="Times New Roman"/></font>`)
  const [{ parts }] = richLines(createCanvas(1, 1).getContext('2d'), sheet.cells[0]), style = i => { const { name, size, bold, color } = parts[i].font; return [name, size, bold, color] }
  assert.deepEqual([style(0), style(1), style(2)], [['Times New Roman', 20, true, '#ff0000'], ['Arial', 11, false, '#000000'], ['Arial', 10, true, '#000000']])
})

test('runs are drawn one after the other, in their colours', async () => {
  const sheet = await read(shared, `<si>${r('HHH', RED)}${r('HHH')}</si>`), first = ink(sheet, red), second = ink(sheet)
  assert.ok(first.left < 8 && first.right < second.left && second.right > 45, JSON.stringify([first, second]))
})

test('runs in the font of the cell look like plain text', async () => {
  const same = `<sz val="11"/><rFont val="Arial"/>`
  for (const align of ['', '<alignment wrapText="1"/>', '<alignment textRotation="90"/>', '<alignment textRotation="255"/>', '<alignment shrinkToFit="1"/>', '<alignment horizontal="right" indent="1"/>']) {
    const plain = ink(await read(shared, '<si><t>Hello wide world\nHe</t></si>', undefined, align)), rich = ink(await read(shared, `<si>${r('Hello wi', same)}${r('de world\nHe', same)}</si>`, undefined, align))
    for (const key in plain) assert.ok(Math.abs(plain[key] - rich[key]) <= 1, `${align} ${key}: ${plain[key]} ${rich[key]}`)
  }
})

test('lines break where those of plain text do', () => {
  const ctx = createCanvas(1, 1).getContext('2d'), font = { name: 'Arial', size: 11, bold: false, italic: false, color: '#000000' }
  const texts = ['A word goes on in the next run, and more', 'Internationalization\n\n  of state-of-the-art', '売上は前年比120%でした。（速報値） 12月25日(金)', 'x😀😀😀😀y', ' \n a']
  for (const text of texts) {
    ctx.font = '14.666666666666666px Arial'
    for (const width of [5, 30, 60, 90, Infinity]) {
      // One letter per run would add up to other widths where the font has kerning.
      const runs = [text.slice(0, 7), text.slice(7)].map(text => ({ text, font: { ...font } })).filter(run => run.text)
      ctx.font = '14.666666666666666px Arial, Arial, Arial, Arial, "Yu Gothic", YuGothic, Meiryo, "Hiragino Sans", "Noto Sans CJK JP", "Noto Sans JP", sans-serif'
      const want = wrap(ctx, text, width)
      assert.deepEqual(richLines(ctx, { text, runs, style: { font } }, { width }).map(line => line.parts.map(part => part.text).join('')), want, `${text} ${width}`)
    }
  }
})

test('rows without a height grow with the highest run of every line', async () => {
  const height = async (runs, align = '') => ink(await read(shared, `<si>${runs}</si>`, undefined, align)).height
  assert.equal(await height(r('a') + r('b', '<sz val="20"/>')), 3 + 33)
  assert.equal(await height(r('a', '<sz val="20"/>') + r('\nb'), '<alignment wrapText="1"/>'), 3 + 33 + 19)
})

test('text over the edge: overflow, shrinking', async () => {
  const strings = `<si>${r('HHHHH')}${r('HHHHH', `<b/><sz val="14"/>${RED}`)}</si>`, long = ink(await read(shared, strings), red)
  assert.ok(long.right > 110, 'columns are added, wide enough for the big run')
  const small = ink(await read(shared, strings, undefined, '<alignment shrinkToFit="1"/>'), red)
  assert.ok(small.right > 50 && small.right < 71 && small.bottom - small.top < long.bottom - long.top, JSON.stringify(small))
})

test('conditional formats and tables change only the runs in the font of the cell, text formats drop all', async () => {
  const { cells } = await (await readWorkbook(await readFile(new URL('samples/rich-text.xlsx', import.meta.url)))).sheet(0), ctx = createCanvas(1, 1).getContext('2d')
  const colors = (row, col) => richLines(ctx, cells.find(cell => cell.r === row && cell.c === col))[0].parts.map(part => part.font.color)
  assert.deepEqual(colors(3, 5), ['#ff0000', '#0000ff', '#000000'])
  assert.deepEqual(colors(12, 5), ['#ffffff', '#000000'])
  assert.deepEqual(colors(13, 5), ['#ff0000', '#000000'])
  const formatted = cells.find(cell => cell.r === 4 && cell.c === 5)
  assert.deepEqual([formatted.text, formatted.runs], ['red/bold pcs', undefined])
})

test('bad runs end in a sane default', async () => {
  const bad = r('a', '<sz val="-3"/><rFont/><color rgb="zz"/><color/>') + r('b', '<sz val="x"/><u val="none"/><b val="0"/>') + r('c', '<sz val="1e9"/>') + '<r/><r><rPr/></r>'
  const sheet = await read('<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>length</v></c><c r="C1" t="s"/><c r="D1" t="inlineStr"/></row>', `<si>${bad}</si>`), [a, b, c] = richLines(createCanvas(1, 1).getContext('2d'), sheet.cells[0])[0].parts
  assert.deepEqual([a.font.name, a.font.size, a.font.color, b.font.size, b.font.underline, b.font.bold, c.font.size], ['Arial', 11, '#000000', 11, false, false, 409])
  const many = await read(shared, `<si>${(r('x', RED) + r('y ')).repeat(4000)}</si>`, undefined, '<alignment wrapText="1"/>')
  assert.equal(ink(many).height, 3 + 546)
})

test('superscript in a part of the text is raised', async () => {
  const size = '<sz val="20"/><rFont val="Arial"/>', at = async script => ink(await read(shared, `<si>${r('m', size)}${r('H', `<vertAlign val="${script}"/>${size}${RED}`)}</si>`), red)
  const [up, level, down] = [await at('superscript'), await at('baseline'), await at('subscript')]
  assert.ok(up.bottom < level.bottom - 5 && down.bottom > level.bottom + 1, JSON.stringify([up, level, down]))
  assert.ok(up.bottom - up.top < level.bottom - level.top - 5)
})

test('many cells with many fonts, and long words, are drawn in reasonable time', async () => {
  const start = performance.now(), wrapped = '<alignment wrapText="1"/>'
  const cells = Array.from({ length: 300 }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="s"><v>0</v></c></row>`).join('')
  renderSheet(await read(cells, `<si>${(r('x', RED) + r('y ')).repeat(4000)}</si>`, undefined, wrapped), createCanvas, 0.05)
  for (const align of [wrapped, '<alignment wrapText="1" textRotation="90"/>']) renderSheet(await read(cells, `<si>${r('x'.repeat(16000), RED)}${r('a b '.repeat(4000))}</si>`, undefined, align), createCanvas, 0.05)
  // The same for text with one font.
  renderSheet(await read(cells, `<si><t>${'x'.repeat(16000)}${'a b '.repeat(4000)}</t></si>`, undefined, wrapped), createCanvas, 0.05)
  assert.ok(performance.now() - start < 20000)
})

test('the sample is drawn', async () => {
  assert.ok((await sheetToPng(await readFile(new URL('samples/rich-text.xlsx', import.meta.url)))).length > 1000)
})
