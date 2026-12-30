import { test } from 'node:test'
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { boxStats, chartExFormulas, hierarchy, histogram, readChartEx, squarify } from '../src/chartex.js'
import { readTheme } from '../src/drawing.js'
import { sheetToPng } from '../src/index.js'
import { parseXml } from '../src/xml.js'
import { zip } from './zip.js'

const { createCanvas, loadImage } = await import('@napi-rs/canvas').catch(() => ({}))
const drawn = { skip: !createCanvas && 'no @napi-rs/canvas' }
const AXES = '<axis id="0"><catScaling gapWidth="0.5"/></axis><axis id="1"><valScaling/></axis>', SHOW = '<visibility value="1"/>'
const level = (values, more = '') => `<lvl ptCount="${values.length}"${more}>${values.map((v, i) => v === null ? '' : `<pt idx="${i}">${v}</pt>`).join('')}</lvl>`
const data = (cats, values, type = 'val') => `<chartData><data id="0">${cats ? `<strDim type="cat"><f/>${cats.map(c => level(c)).join('')}</strDim>` : ''}<numDim type="${type}"><f/>${level(values, ' formatCode="0"')}</numDim></data></chartData>`
const series = (kind, body = '', attrs = '') => `<series layoutId="${kind}"${attrs}>${body}<dataId val="0"/></series>`
const page = (dataXml, seriesXml, axes = AXES, rest = '') => `<chartSpace>${dataXml}<chart><plotArea><plotAreaRegion>${seriesXml}</plotAreaRegion>${axes}</plotArea>${rest}</chart></chartSpace>`
const model = (xml, lookup = () => null) => {
  const warnings = []
  return { m: readChartEx({ chart: parseXml(xml) }, readTheme(null), lookup, w => warnings.push(w)), warnings }
}
/** Draws on 200 x 119 px; `box(colour)` is the area a colour covers. */
const draw = (xml, w = 200, h = 119) => {
  const canvas = createCanvas(w, h), ctx = canvas.getContext('2d'), { m } = model(xml)
  m.draw(ctx, m, w, h)
  const px = ctx.getImageData(0, 0, w, h).data
  return hex => {
    const rgb = [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16)), box = [w, h, -1, -1]
    for (let i = 0; i < w * h; i++) if (rgb.every((c, k) => px[i * 4 + k] === c)) { const x = i % w, y = Math.floor(i / w); box[0] = Math.min(box[0], x); box[1] = Math.min(box[1], y); box[2] = Math.max(box[2], x); box[3] = Math.max(box[3], y) }
    return box[2] < 0 ? null : box
  }
}
const near = (actual, expected, by = 2) => assert.ok(actual && actual.every((v, i) => Math.abs(v - expected[i]) <= by), `${actual} is not about ${expected}`)

test('waterfall: bars float, totals start at zero, three colours', drawn, () => {
  // Plot x 9.5..190.5, y 9.5..109.5, scale 0..200 (the highest sum is 150).
  const box = draw(page(data([['a', 'b', 'c', 'd']], [100, 50, -50, 100]), series('waterfall', '<layoutPr><subtotals><idx val="3"/></subtotals></layoutPr>'), AXES.replace('<valScaling/>', '<valScaling min="0" max="200"/>')))
  near(box('#4472c4'), [17, 35, 92, 109])
  near(box('#ed7d31'), [108, 35, 137, 59])
  near(box('#a5a5a5'), [153, 60, 182, 109])
})

test('waterfall: the words of the legend follow the language of the texts', drawn, () => {
  const words = lang => {
    const ctx = createCanvas(300, 200).getContext('2d'), texts = [], fillText = ctx.fillText.bind(ctx)
    ctx.fillText = (text, ...at) => { texts.push(text); fillText(text, ...at) }
    const { m } = model(page(data([['a', 'b']], [1, 2]), series('waterfall'), AXES, `<legend pos="b"><txPr><p><endParaRPr${lang}/></p></txPr></legend>`))
    m.draw(ctx, m, 300, 200)
    return texts.filter(t => /[A-Zぁ-龠]/.test(t))
  }
  assert.deepEqual(words(' lang="en-US"'), ['Increase', 'Decrease', 'Total'])
  assert.deepEqual(words(''), ['Increase', 'Decrease', 'Total'])
  assert.deepEqual(words(' lang="ja-JP"'), ['増加', '減少', '合計'])
})

test('histogram: Scott\'s rule, bin size, number of bins, underflow and overflow', () => {
  const names = (values, options) => histogram(values, { size: 0, count: 0, ...options }, String).map(b => `${b.name} ${b.value}`)
  // The bins that a picture of Excel shows for these values.
  assert.deepEqual(names([500, 320, 180, 90, 60], {}), ['[60, 430] 4', '(430, 800] 1'])
  assert.deepEqual(names([0, 5, 10, 11, 30, 31], { size: 10, under: '0', over: '30' }), ['≤ 0 1', '(0, 10] 2', '(10, 20] 1', '(20, 30] 1', '> 30 1'])
  assert.deepEqual(names([1, 2, 3, 4], { count: 3, left: true }), ['[1, 2) 1', '[2, 3) 1', '[3, 4] 2'])
  assert.deepEqual(names([5, 5], {}), ['[5, 6] 2'])
  assert.deepEqual(names([null], {}), [])
  assert.ok(histogram([0, 1e9], { size: 1e-9, count: 0 }, String).length <= 1000)
  assert.ok(histogram([0, 1], { size: 0, count: 4e9 }, String).length <= 1000)
})

test('Pareto: the same category is summed, the largest comes first, the line ends at 100%', drawn, () => {
  const xml = page(data([['a', 'b', 'a']], [10, 30, 10]), series('clusteredColumn', '<dataPt idx="0"><spPr><solidFill><srgbClr val="00FF00"/></solidFill></spPr></dataPt><layoutPr><aggregation/></layoutPr><axisId val="1"/>') + '<series layoutId="paretoLine" ownerIdx="0"><axisId val="2"/></series>', AXES.replace('0.5', '0') + '<axis id="2"><valScaling min="0" max="1"/></axis>'), box = draw(xml)
  near(box('#00ff00'), [101, 60, 189, 108]) // 20 of 40, on the right
  near(box('#ed7d31'), [55, 9, 146, 50], 3) // 60% to 100%
})

test('box and whisker: quartiles of both methods, whiskers, outliers', () => {
  const values = [12, 15, 17, 19, 21, 24, 26, 29, 35, null, 100]
  const exclusive = boxStats(values, false), inclusive = boxStats(values, true)
  assert.deepEqual([exclusive.q1, exclusive.median, exclusive.q3], [16.5, 22.5, 30.5])
  assert.deepEqual([inclusive.q1, inclusive.median, inclusive.q3], [17.5, 22.5, 28.25])
  assert.deepEqual([exclusive.low, exclusive.high, exclusive.outliers, exclusive.mean], [12, 35, [100], 29.8])
  assert.equal(boxStats([null], false), null)
  assert.equal(boxStats([7], false).q3, 7)
})

test('hierarchy: blanks repeat the row above or end a branch early; points count parents too', () => {
  const tree = hierarchy({ levels: [['1st', '', '', '2nd'], ['Jan', 'Feb', '', 'Apr'], ['', 'Week 1', 'Week 2', '']], values: [3, 1, 2, 4] })
  const text = n => n.kids.length ? `${n.name}(${n.kids.map(text).join(' ')})` : `${n.name}=${n.value}`
  assert.equal(tree.kids.map(text).join(' '), '1st(Jan=3 Feb(Week 1=1 Week 2=2)) 2nd(Apr=4)')
  assert.deepEqual([tree.kids[1].index, tree.kids[1].top, tree.kids[0].kids[1].kids[1].path], [5, 1, [0, 2, 4]])
  assert.equal(hierarchy({ levels: [['a']], values: [-1] }).kids.length, 0)
})

test('treemap tiles are as Excel lays them out', () => {
  // Proportions measured in the example on support.microsoft.com: two tiles above, then three, all sorted by size.
  const tiles = {}
  squarify([['soup', 4], ['sandwich', 6], ['salad', 7], ['pie', 3], ['cookie', 1]].map(([name, value]) => ({ name, value })), 0, 0, 318, 323, (n, ...box) => { tiles[n.name] = box.map(Math.round) })
  assert.deepEqual(tiles, { salad: [0, 0, 171, 200], sandwich: [171, 0, 147, 200], soup: [0, 200, 159, 123], pie: [159, 200, 119, 123], cookie: [278, 200, 40, 123] })
})

test('funnel, treemap and sunburst are drawn in the colours of the theme', drawn, () => {
  near(draw(page(data([['a', 'b']], [100, 50]), series('funnel'), '<axis id="0" hidden="1"><catScaling gapWidth="0"/></axis>'))('#4472c4'), [9, 9, 190, 109])
  const tree = kind => draw(page(data([['x', 'y', 'z'], ['a', 'a', 'b']], [3, 2, 5], 'size'), series(kind), ''))
  near(tree('treemap')('#4472c4'), [10, 10, 98, 108]); near(tree('treemap')('#ed7d31'), [101, 10, 189, 108])
  near(tree('sunburst')('#4472c4'), [101, 10, 149, 108]); near(tree('sunburst')('#ed7d31'), [51, 10, 98, 108])
})

test('style and colour parts give fonts and colours; the chart itself wins', () => {
  const style = parseXml('<chartStyle><title><fontRef idx="minor"><srgbClr val="112233"/></fontRef><defRPr sz="2000"/></title><dataPoint><spPr><solidFill><schemeClr val="phClr"/></solidFill><ln w="19050"><solidFill><srgbClr val="00FF00"/></solidFill></ln></spPr></dataPoint></chartStyle>')
  const colors = parseXml('<colorStyle meth="cycle"><schemeClr val="accent3"/><variation/><variation><lumMod val="50000"/></variation></colorStyle>')
  const m = readChartEx({ chart: parseXml(page(data(null, [1]), series('funnel', '<dataPt idx="1"><spPr><solidFill><srgbClr val="ABCDEF"/></solidFill></spPr></dataPt>'), '', '<title><tx><txData><v>T</v></txData></tx></title>')), style, colors }, readTheme(null), () => null, () => {})
  const { font } = m.title.text[0].runs[0]
  assert.deepEqual([font.size, font.color, m.color(0), m.color(1)], [20, '#112233', '#a5a5a5', '#535353'])
  const { fill, line, lineWidth } = m.series[0].style(1)
  assert.deepEqual([m.series[0].style(0).fill, fill, line, lineWidth], ['#a5a5a5', '#abcdef', '#00ff00', 2])
})

test('maps, unknown kinds and hidden series', () => {
  const map = model(page('', '<series layoutId="regionMap"/>'))
  assert.equal(map.m, null)
  assert.deepEqual(map.warnings, ['a map chart is not drawn'])
  assert.equal(model('<chartSpace/>').m, null)
  assert.equal(model(page(data(null, [1]), series('clusteredColumn', '', ' hidden="1"') + series('paretoLine', '', ' ownerIdx="0"'))).m, null)
})

test('bad values are drawn without an error or an endless loop', drawn, () => {
  const kinds = ['waterfall', 'clusteredColumn', 'paretoLine', 'funnel', 'treemap', 'sunburst', 'boxWhisker']
  const layout = '<layoutPr><binning underflow="x" overflow="-1e308"><binSize val="-5"/></binning><subtotals><idx/></subtotals></layoutPr>'
  for (const kind of kinds) {
    for (const dims of ['', data(null, []), data([[]], [null, 'x']), data([['a', null]], [1e308, -1e308, 1e308]), data(null, [9.9e307, -9.9e307, 1e299, -1e299]), data(null, [0, 0]), '<chartData><data id="0"><numDim type="val"><lvl ptCount="1e99"><pt idx="-1">1</pt><pt idx="0">1</pt></lvl></numDim></data></chartData>']) {
      for (const axes of ['', '<axis id="0"><catScaling gapWidth="-7"/><tickLabels/></axis><axis id="1"><valScaling min="5" max="auto" majorUnit="1e-300"/><majorGridlines/><tickLabels/></axis>']) {
        const xml = page(dims, series(kind, `<dataLabels>${SHOW}</dataLabels>${layout}`, ' formatIdx="x"'), axes, '<title/><legend pos="?"/>')
        draw(xml); draw(xml, 20, 8)
      }
    }
  }
})

test('a workbook as Excel writes it: hidden names, no cached values, a fallback for older versions', drawn, async () => {
  const rel = (id, type, target) => `<Relationship Id="${id}" Type="http://x/${type}" Target="${target}"/>`, rels = body => `<Relationships>${body}</Relationships>`
  const cell = (r, v) => typeof v === 'string' ? `<c r="${r}" t="inlineStr"><is><t>${v}</t></is></c>` : `<c r="${r}"><v>${v}</v></c>`
  const chart = page('<chartData><data id="0"><strDim type="cat"><f>_xlchart.v1.0</f></strDim><numDim type="val"><f>_xlchart.v1.10</f></numDim></data></chartData>', series('waterfall'))
  const png = await sheetToPng(zip({
    '_rels/.rels': rels(rel('r1', 'officeDocument', 'xl/workbook.xml')),
    'xl/workbook.xml': '<workbook><sheets><sheet name="A" id="r1"/><sheet name="My data" id="r2"/></sheets><definedNames><definedName name="_xlchart.v1.0" hidden="1">\'My data\'!$A$1:$A$2</definedName><definedName name="_xlchart.v1.10" hidden="1">\'My data\'!$B$1:$B$2</definedName></definedNames></workbook>',
    'xl/_rels/workbook.xml.rels': rels(rel('r1', 'worksheet', 'a.xml') + rel('r2', 'worksheet', 'b.xml')),
    'xl/a.xml': '<worksheet><sheetData/><drawing id="r1"/></worksheet>',
    'xl/b.xml': `<worksheet><sheetData><row r="1">${cell('A1', 'x')}${cell('B1', 10)}</row><row r="2">${cell('A2', 'y')}${cell('B2', -10)}</row></sheetData></worksheet>`,
    'xl/_rels/a.xml.rels': rels(rel('r1', 'drawing', 'd.xml')),
    'xl/d.xml': '<wsDr><absoluteAnchor><pos x="0" y="0"/><ext cx="1905000" cy="952500"/><AlternateContent><Choice Requires="cx1"><graphicFrame><graphic><graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex"><chart id="r1"/></graphicData></graphic></graphicFrame></Choice><Fallback><sp/></Fallback></AlternateContent></absoluteAnchor></wsDr>',
    'xl/_rels/d.xml.rels': rels(rel('r1', 'chartEx', 'c.xml')),
    'xl/_rels/c.xml.rels': rels(rel('r1', 'chartStyle', 'style.xml')), 'xl/style.xml': '<chartStyle><title>', // damaged, so left out
    'xl/c.xml': chart
  }), { scale: 1 })
  const image = await loadImage(png), ctx = createCanvas(200, 100).getContext('2d')
  ctx.drawImage(image, 0, 0)
  const at = (x, y) => [...ctx.getImageData(x, y, 1, 1).data.slice(0, 3)]
  assert.deepEqual([at(55, 60), at(145, 60)], [[68, 114, 196], [237, 125, 49]])
  assert.deepEqual(chartExFormulas(parseXml(chart)), ['_xlchart.v1.0', '_xlchart.v1.10'])
})

test('many series of the same cells are not all read', () => {
  const values = Array(1e5).fill(1), xml = page('<chartData><data id="0"><numDim type="val"><f>A</f></numDim></data></chartData>', series('boxWhisker').repeat(100))
  assert.equal(model(xml, () => ({ values, codes: [], cols: 1 })).m.series.length, 21)
})

test('the sample has every kind', drawn, async () => {
  assert.ok((await sheetToPng(readFileSync(new URL('./samples/new-chart-kinds.xlsx', import.meta.url)), { scale: 1 })).length > 10000)
})
