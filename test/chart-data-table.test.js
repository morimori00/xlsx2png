import test from 'node:test'
import assert from 'node:assert/strict'
import { createCanvas } from '@napi-rs/canvas'
import { drawChart, readChart } from '../src/chart.js'
import { readTheme } from '../src/drawing.js'
import { parseXml } from '../src/xml.js'

const pts = values => `<ptCount val="${values.length}"/>${values.map((v, i) => v === null ? '' : `<pt idx="${i}"><v>${v}</v></pt>`).join('')}`
const nums = (tag, values, code = 'General') => `<${tag}><numRef><numCache><formatCode>${code}</formatCode>${pts(values)}</numCache></numRef></${tag}>`
const text = values => `<cat><strRef><strCache>${pts(values)}</strCache></strRef></cat>`
const ser = (i, name, color, cats, vals) => `<ser><idx val="${i}"/><order val="${i}"/><tx><v>${name}</v></tx><spPr><solidFill><srgbClr val="${color}"/></solidFill></spPr>${cats}${vals}</ser>`
const flags = (rows, columns, outline, keys) => `<dTable><showHorzBorder val="${rows}"/><showVertBorder val="${columns}"/><showOutline val="${outline}"/><showKeys val="${keys}"/><spPr><ln w="19050"><solidFill><srgbClr val="00FF00"/></solidFill></ln></spPr></dTable>`
const CATS = text(['Jan', 'Feb'])

/** A 400 x 300 chart whose plot fills x 100..300, y 20..120: the texts drawn, with their middles, and the colours. */
function draw({ type = 'barChart', dir = 'col', grouping = 'clustered', series = ser(0, 'North', 'FF0000', CATS, nums('val', [1, 2.5], '0.00')) + ser(1, 'South', '0000FF', CATS, nums('val', [3, null])), table = flags(1, 1, 1, 1), x = 'catAx', reverse = '', between = 'between', layout = true, blanks = 'zero' } = {}) {
  const off = '<delete val="0"/><spPr><ln><noFill/></ln></spPr>', warnings = [], texts = []
  const root = parseXml(`<chartSpace><spPr><noFill/><ln><noFill/></ln></spPr><chart><autoTitleDeleted val="1"/><plotArea><layout>${layout ? `<manualLayout><layoutTarget val="inner"/><x val="0.25"/><y val="${20 / 300}"/><w val="0.5"/><h val="${100 / 300}"/></manualLayout>` : ''}</layout>
    <${type}><barDir val="${dir}"/><grouping val="${grouping}"/>${series}<axId val="1"/><axId val="2"/></${type}>
    <${x}><axId val="1"/><scaling><orientation val="${reverse || 'minMax'}"/></scaling>${off}<axPos val="b"/><numFmt formatCode="General" sourceLinked="1"/><crossAx val="2"/></${x}>
    <valAx><axId val="2"/>${off}<axPos val="l"/><tickLblPos val="none"/><crossAx val="1"/><crossBetween val="${between}"/></valAx>${table}</plotArea><dispBlanksAs val="${blanks}"/></chart></chartSpace>`)
  const model = readChart(root, readTheme(null), () => null, m => warnings.push(m)), ctx = createCanvas(400, 300).getContext('2d')
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, 400, 300)
  const fillText = ctx.fillText.bind(ctx)
  ctx.fillText = (t, a, b) => { const { e, f } = ctx.getTransform(); texts.push([t, e + (ctx.textAlign === 'left' ? ctx.measureText(t).width / 2 : 0), f]); fillText(t, a, b) }
  drawChart(ctx, model, 400, 300)
  const { data } = ctx.getImageData(0, 0, 400, 300)
  /** Is there a pixel of (nearly) this colour in the box? */
  const has = ([r, g, b], [x1, y1, x2, y2]) => { for (let j = y1; j < y2; j++) for (let i = x1; i < x2; i++) { const p = (j * 400 + i) * 4; if (Math.abs(data[p] - r) + Math.abs(data[p + 1] - g) + Math.abs(data[p + 2] - b) < 200) return true } return false }
  const at = t => texts.filter(e => e[0] === t).map(e => e.slice(1))
  return { warnings, texts, at, has }
}
const near = (got, want) => assert.ok(got !== undefined && Math.abs(got - want) < 1.5, `${got} is not near ${want}`)
const GREEN = [0, 255, 0], RED = [255, 0, 0], BLUE = [0, 0, 255]

test('the table takes the place of the axis labels, one column per category', () => {
  const { warnings, at, has } = draw()
  assert.deepEqual(warnings, [])
  assert.equal(at('Jan').length, 1) // not a second time as an axis label
  near(at('Jan')[0][0], 150); near(at('Feb')[0][0], 250)
  near(at('1.00')[0][0], 150); near(at('2.50')[0][0], 250) // the number format of the cells
  assert.ok(at('Jan')[0][1] > 120 && at('1.00')[0][1] > at('Jan')[0][1])
  const north = at('North')[0], south = at('South')[0]
  assert.ok(north[0] < 100 && south[1] > north[1])
  assert.equal(north[1], at('1.00')[0][1])
  assert.ok(has(RED, [50, north[1] - 3, Math.floor(north[0]), north[1] + 3]) && has(BLUE, [50, south[1] - 3, Math.floor(south[0]), south[1] + 3]))
})

test('borders and legend keys can be turned off one by one', () => {
  const inner = [198, 123, 203, 135], full = draw(), row = Math.round((full.at('North')[0][1] + full.at('South')[0][1]) / 2), rule = [120, row - 2, 180, row + 3]
  const seen = (...f) => { const d = draw({ table: flags(...f) }); return [d.has(GREEN, rule), d.has(GREEN, inner), d.has(GREEN, [298, 125, 303, 135])] }
  assert.deepEqual(seen(1, 1, 1, 1), [true, true, true])
  assert.deepEqual(seen(1, 0, 0, 1), [true, false, false])
  assert.deepEqual(seen(0, 1, 0, 1), [false, true, false])
  assert.deepEqual(seen(0, 0, 1, 1), [false, false, true])
  const plain = draw({ table: flags(1, 1, 1, 0) })
  assert.ok(!plain.has(RED, [0, 125, 100, 300]))
  assert.ok(!full.has(GREEN, [0, 122, 97, 132])) // the corner is empty
})

test('points stand over the middle of their column, also with the axis on tick marks', () => {
  const area = draw({ type: 'areaChart', between: 'midCat', series: ser(0, 'A', 'FF0000', CATS, nums('val', [5, 5])) })
  assert.ok(!area.has(RED, [101, 40, 145, 118]) && area.has(RED, [152, 40, 248, 118]) && !area.has(RED, [255, 40, 299, 118]))
})

test('a reversed axis turns the columns around', () => {
  const { at } = draw({ reverse: 'maxMin' })
  near(at('Jan')[0][0], 250); near(at('1.00')[0][0], 250); near(at('Feb')[0][0], 150)
})

test('below bars the axis keeps its labels, and the table is as wide as the chart unless the plot was placed by hand', () => {
  const placed = draw({ dir: 'bar' }), [axis, head] = placed.at('Jan').sort((a, b) => a[1] - b[1])
  assert.ok(axis[0] < 100 && axis[1] < 120 && head[1] > 130)
  near(head[0], 150)
  const { at } = draw({ dir: 'bar', layout: false })
  assert.ok(at('North')[0][0] < 40 && at('2.50')[0][0] > 300)
})

test('a date axis keeps its labels; the table has its points in the order of the dates, as in Excel', () => {
  const { at } = draw({ type: 'lineChart', x: 'dateAx', series: ser(0, 'A', 'FF0000', nums('cat', [45003, 45001, 45002], '0'), nums('val', [30, 10, 20])) })
  assert.equal(at('45001').length, 2)
  const [first, second, third] = ['45001', '45002', '45003'].map(t => at(t).sort((a, b) => b[1] - a[1])[0][0])
  assert.ok(first < second && second < third)
  near(at('10').at(-1)[0], first); near(at('20').at(-1)[0], second); near(at('30').at(-1)[0], third)
})

test('rows are in the order of the bars; numbers stay on one line', () => {
  const series = ser(0, 'A', 'FF0000', '', nums('val', [1234567, 2])) + ser(1, 'B', '00FF00', '', nums('val', [3, 4])), above = options => { const { at } = draw({ series, ...options }); return at('A')[0][1] < at('B')[0][1] }
  assert.deepEqual([above({}), above({ dir: 'bar' }), above({ grouping: 'stacked' })], [true, false, false])
  const { texts } = draw({ series: ser(0, 'A', 'FF0000', '', nums('val', Array.from({ length: 12 }, () => 1234567))) })
  assert.ok(texts.some(([t]) => t === '1E+06'))
})

test('bad and huge input', () => {
  assert.deepEqual(draw({ table: '' }).at('North'), [])
  assert.equal(draw({ table: '<dTable/>' }).at('North').length, 1)
  assert.equal(draw({ table: '<dTable><showKeys val="?"/><spPr><ln w="x"/></spPr><txPr/></dTable>' }).at('North').length, 1)
  assert.equal(draw({ series: ser(0, 'Empty', 'FF0000', '', '') }).at('Empty').length, 1)
  assert.deepEqual(draw({ type: 'scatterChart', series: `<ser>${nums('xVal', [1, 2])}${nums('yVal', [1, 2])}</ser>` }).at('系列1'), [])
  const wide = draw({ series: Array.from({ length: 250 }, (_, i) => ser(i, `S${i}`, 'FF0000', '', `<val><numLit><ptCount val="4000000000"/><pt idx="0"><v>1</v></pt></numLit></val>`)).join('') })
  assert.ok(wide.at('S0').length === 1 && wide.texts.length < 100)
  const long = draw({ series: ser(0, 'x'.repeat(1e5), 'FF0000', text(['y'.repeat(1e5)]), nums('val', [1])) })
  assert.ok(long.texts.length < 100)
})

test('an area ends at a gap, but not in a stack', () => {
  const series = ser(0, 'A', 'FF0000', '', nums('val', [2, null, 2, 2])), red = options => draw({ type: 'areaChart', table: '<c/>', series, ...options }).has(RED, [130, 90, 170, 118])
  assert.deepEqual([red({ blanks: 'gap' }), red({ blanks: 'zero' }), red({ blanks: 'gap', grouping: 'stacked' })], [false, true, true])
})
