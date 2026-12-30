import test from 'node:test'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { createCanvas } from '@napi-rs/canvas'
import { drawChart, readChart } from '../src/chart.js'
import { readTheme } from '../src/drawing.js'
import { readWorkbook } from '../src/xlsx.js'
import { parseXml } from '../src/xml.js'
import { zip } from './zip.js'

const W = 300, H = 200
const lvl = points => `<lvl>${points.map(([i, v]) => `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</lvl>`
const TWO = lvl([[0, 'a'], [1, 'b'], [2, 'c'], [3, 'd']]) + lvl([[0, 'North'], [3, 'S']])

/** A chart of four categories with a red category axis: what was written, and which pixels are red. */
const draw = (levels, { dir = 'col', axis = '', tick = 'none', line = '<ln><solidFill><srgbClr val="FF0000"/></solidFill></ln>', count = 4, orientation = 'minMax' } = {}) => {
  const [side, other] = dir === 'bar' ? ['l', 'b'] : ['b', 'l']
  const root = parseXml(`<chartSpace><spPr><noFill/><ln><noFill/></ln></spPr><chart><autoTitleDeleted val="1"/><plotArea>
    <barChart><barDir val="${dir}"/><ser><idx val="0"/><spPr><solidFill><srgbClr val="0000FF"/></solidFill></spPr><cat><multiLvlStrRef><f>S!A1:B4</f><multiLvlStrCache><ptCount val="${count}"/>${levels}</multiLvlStrCache></multiLvlStrRef></cat>
      <val><numLit><ptCount val="4"/>${[1, 2, 3, 4].map((v, i) => `<pt idx="${i}"><v>${v}</v></pt>`).join('')}</numLit></val></ser><axId val="1"/><axId val="2"/></barChart>
    <catAx><axId val="1"/><scaling><orientation val="${orientation}"/></scaling><axPos val="${side}"/><majorTickMark val="${tick}"/><spPr>${line}</spPr><crossAx val="2"/>${axis}</catAx>
    <valAx><axId val="2"/><axPos val="${other}"/><delete val="1"/><crossAx val="1"/></valAx></plotArea></chart></chartSpace>`)
  const theme = Object.assign(readTheme(null), { excel2007: true }), canvas = createCanvas(W, H), ctx = canvas.getContext('2d'), texts = [], fillText = ctx.fillText.bind(ctx)
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, W, H)
  ctx.fillText = (text, x, y) => { const { a, b, e, f } = ctx.getTransform(); texts.push({ text, x: e, y: f, angle: Math.round(Math.atan2(b, a) * 180 / Math.PI) }); fillText(text, x, y) }
  drawChart(ctx, readChart(root, theme, () => null, () => {}), W, H)
  const { data } = ctx.getImageData(0, 0, W, H), red = (x, y) => data[(y * W + x) * 4 + 1] < 200 && data[(y * W + x) * 4 + 2] < 200 && data[(y * W + x) * 4] === 255
  /** Separate red lines that cross a row (or a column) of pixels, as their middles. */
  const cross = (at, vertical) => {
    const hits = []
    for (let i = 0; i < (vertical ? H : W); i++) if (vertical ? red(at, i) : red(i, at)) { if (hits.at(-1)?.[1] === i - 1) hits.at(-1)[1] = i; else hits.push([i, i]) }
    return hits.map(([a, b]) => (a + b) / 2)
  }
  return { texts, cross, of: text => texts.find(t => t.text === text) }
}
const near = (got, want, slack = 1.5) => assert.ok(got.length === want.length && got.every((v, i) => Math.abs(v - want[i]) <= slack), `${got} is not near ${want}`)

test('outer levels stand below the categories of their group, with a line at each border', () => {
  const { of, cross } = draw(TWO)
  assert.ok(of('North').y > of('a').y + 10)
  near([of('North').x, of('S').x], [(of('a').x + of('c').x) / 2, of('d').x])
  const lines = [10, 220, 290], middle = Math.round(of('North').y)
  near(cross(middle), lines)
  near(cross(Math.round(of('a').y)), lines) // without tick marks no lines between the categories themselves
})
test('tick marks bring lines between the innermost categories', () => {
  const { of, cross } = draw(TWO, { tick: 'out' })
  near(cross(Math.round(of('a').y)), [10, 80, 150, 220, 290])
  near(cross(Math.round(of('North').y)), [10, 220, 290])
  assert.equal(draw(TWO, { tick: 'out', line: '<ln><noFill/></ln>' }).cross(Math.round(of('North').y)).length, 0)
})
test('on a vertical axis outer levels are turned and stand beside the inner ones', () => {
  const { of, cross } = draw(TWO, { dir: 'bar' })
  assert.deepEqual([of('a').angle, of('North').angle], [0, -90])
  assert.ok(of('North').x < of('a').x - 10)
  near([of('North').y], [(of('a').y + of('c').y) / 2])
  near(cross(Math.round(of('North').x), true).slice(1), cross(Math.round(of('a').x), true).slice(1))
  assert.equal(cross(Math.round(of('North').x), true).length, 3)
})
test('three levels, a border of an outer level also divides the inner ones, and empty names', () => {
  const { of, texts, cross } = draw(lvl([[0, 'a'], [1, 'b'], [2, 'c'], [3, 'd']]) + lvl([[1, 'x']]) + lvl([[0, 'P'], [2, 'Q']]))
  assert.deepEqual(texts.map(t => t.text).sort(), ['P', 'Q', 'a', 'b', 'c', 'd', 'x'])
  near([of('x').x], [of('b').x]) // ends where Q starts
  near(cross(Math.round(of('x').y)), [10, 80, 150, 290])
  near(cross(Math.round(of('P').y)), [10, 150, 290])
})
test('noMultiLvlLbl writes one flat text, and names a group at its first category', () => {
  const flat = draw(TWO, { axis: '<noMultiLvlLbl val="1"/>' })
  assert.deepEqual(flat.texts.map(t => t.text), ['a North', 'b', 'c', 'd S'])
  assert.equal(flat.cross(H - 12).length, 0)
  assert.ok(draw(TWO, { axis: '<noMultiLvlLbl val="0"/>' }).of('North'))
})
test('reversed axes, and names that do not fit', () => {
  const { of, cross } = draw(TWO, { orientation: 'maxMin' })
  near([of('North').x], [(of('a').x + of('c').x) / 2])
  near(cross(Math.round(of('North').y)), [10, 80, 290])
  const { texts } = draw(lvl([[0, 'a'], [1, 'b'], [2, 'c'], [3, 'd']]) + lvl([[0, 'n'.repeat(5000)], [1, 'm']]))
  assert.match(texts.find(t => t.text.startsWith('nn')).text, /^n{3,20}\.\.\.$/)
})
test('bad levels are ignored', () => {
  const { texts } = draw(lvl([[0, 'a'], [1, 'b']]) + lvl([[-1, 'u'], ['x', 'v'], [1e9, 'w'], [0.5, 'z'], [0, 'ok']]))
  assert.deepEqual(texts.map(t => t.text).filter(Boolean).sort(), ['a', 'b', 'ok'])
  assert.ok(draw(lvl([[0, 'a']]) + lvl([[0, 'o']]).repeat(2000)).texts.length < 10) // only as many levels as there is room for
  draw(TWO, { count: 0 }); draw('', {}); draw('<lvl/><lvl/>')
})
test('categories without a cache are read from the cells, by column or by row', async () => {
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', rel = (type, target) => `<Relationships><Relationship Id="r1" Type="${REL}/${type}" Target="${target}"/></Relationships>`
  const levels = async (rows, cat, val) => {
    const cells = rows.map((row, r) => `<row r="${r + 1}">${row.map((v, c) => v === null ? '' : typeof v === 'number' ? `<c r="${'ABC'[c]}${r + 1}"><v>${v}</v></c>` : `<c r="${'ABC'[c]}${r + 1}" t="str"><v>${v}</v></c>`).join('')}</row>`).join('')
    const ref = (tag, f) => `<${tag}><numRef><f>S!${f}</f></numRef></${tag}>`
    const book = await readWorkbook(new Uint8Array(zip({
      'xl/workbook.xml': `<workbook xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`, 'xl/_rels/workbook.xml.rels': rel('worksheet', 'worksheets/sheet1.xml'),
      'xl/worksheets/sheet1.xml': `<worksheet xmlns:r="${REL}"><sheetData>${cells}</sheetData><drawing r:id="r1"/></worksheet>`, 'xl/worksheets/_rels/sheet1.xml.rels': rel('drawing', '../drawings/drawing1.xml'),
      'xl/drawings/drawing1.xml': `<wsDr xmlns:r="${REL}"><twoCellAnchor><from/><to/><graphicFrame><graphic><graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><chart r:id="r1"/></graphicData></graphic></graphicFrame></twoCellAnchor></wsDr>`,
      'xl/drawings/_rels/drawing1.xml.rels': rel('chart', '../charts/chart1.xml'), 'xl/charts/chart1.xml': `<chartSpace><chart><plotArea><barChart><ser>${ref('cat', cat)}${ref('val', val)}</ser></barChart></plotArea></chart></chartSpace>`
    })))
    const { cats, values } = (await book.sheet(0)).shapes[0].model.groups[0].series[0]
    return [cats.text, cats.levels, values]
  }
  assert.deepEqual(await levels([[2023, 'a', 1], [null, 'b', 2], [2024, 'c', 3]], 'A1:B3', 'C1:C3'), [['a', 'b', 'c'], [[[0, '2023'], [2, '2024']]], [1, 2, 3]])
  assert.deepEqual(await levels([['P', null, 'Q'], ['a', 'b', 'c'], [1, 2, 3]], 'A1:C2', 'A3:C3'), [['a', 'b', 'c'], [[[0, 'P'], [2, 'Q']]], [1, 2, 3]])
})
test('the sample opens and draws its charts', async () => {
  const sheet = await (await readWorkbook(readFileSync(new URL('samples/multilevel-axis.xlsx', import.meta.url)))).sheet(0)
  assert.equal(sheet.shapes.filter(s => s.model).length, 12)
})
