import { drawDataTable, layoutDataTable, readDataTable } from './chart-table.js'
import { amount, drawPie3d, drawPlot3d, readView, scene3d } from './chart3d.js'
import { seriesColor } from './color.js'
import { baseFont, drawTextBox, emu, layoutText, readFill, readFont, readLine, readText, stroke } from './drawing.js'
import { drawErrorBars, errorSpans, readErrorBars } from './errorbars.js'
import { fillPath, readPaint } from './fill.js'
import { lineHeight } from './fonts.js'
import { formatValue, general } from './format.js'
import { addLevels, drawLevels, flatten, readLevels, splitLevels } from './levels.js'
import { drawOfPie, readOfPie } from './of-pie.js'
import { drawSurface, readSurface, scaleSurface } from './surface.js'
import { cssFont, wrap } from './text.js'
import { drawTrendLabel, readTrend, trendCurve, trendName } from './trend.js'
import { isOn, kid, kids, number } from './xml.js'

// ---- Reading ----

const TYPES = ['areaChart', 'barChart', 'lineChart', 'stockChart', 'scatterChart', 'bubbleChart', 'pieChart', 'doughnutChart', 'ofPieChart', 'radarChart', 'surfaceChart'] // also the drawing order
const SOLID = { __proto__: null, area3DChart: 'areaChart', bar3DChart: 'barChart', line3DChart: 'areaChart', pie3DChart: 'pieChart' }
export const val = (node, name, fallback) => kid(node, name)?.attrs.val ?? (kid(node, name) ? '1' : fallback)
/** An on/off element. Files of Excel 2007 mean "off" when they leave one out, later ones "on". */
export const on = (node, name, theme) => isOn(val(node, name, theme.excel2007 ? '0' : '1'))
export const num = (node, name, fallback) => number(val(node, name), fallback)
const MAX_POINTS = 100000

/** Values of a <c:val>, <c:cat>, ...: [value] and [number format]. Files without a cache are read from the cells. */
function readData(node, lookup) {
  const ref = node?.kids[0], cache = ref?.kids.find(k => /Cache$/.test(k.name)) ?? (/Lit$/.test(ref?.name ?? '') ? ref : null)
  if (!ref) return null
  if (!cache) return lookup(kid(ref, 'f')?.text ?? '')
  const source = kid(cache, 'lvl') ?? cache, numeric = /^num/.test(ref.name), code = kid(cache, 'formatCode')?.text ?? 'General'
  const count = Math.min(MAX_POINTS, num(cache, 'ptCount', 0)), values = Array(count).fill(null), codes = Array(count).fill(code)
  for (const p of kids(source, 'pt')) {
    const i = number(p.attrs.idx, -1), v = kid(p, 'v')?.text ?? ''
    if (i < 0 || i >= count) continue
    values[i] = numeric ? v.trim() !== '' && Number.isFinite(+v) ? +v : null : v
    if (p.attrs.formatCode) codes[i] = p.attrs.formatCode
  }
  return { values, codes, levels: readLevels(cache, count) }
}
const shown = ({ values, codes }, date1904) => values.map((v, i) => v === null ? '' : typeof v === 'number' ? formatValue(v, codes[i], date1904) : String(v))

/** First descendant with that name, for the parts Excel 2013 added inside <extLst>. */
const find = (node, name) => { for (const e of kids(kid(node, 'extLst'), 'ext')) { const hit = kid(e, name); if (hit) return hit } }

function readLabels(node, theme, font, inherited) {
  if (!node) return inherited
  const one = n => ({
    value: on(n, 'showVal', theme), category: on(n, 'showCatName', theme), series: on(n, 'showSerName', theme), percent: on(n, 'showPercent', theme), size: on(n, 'showBubbleSize', theme), layout: readLayout(n), range: isOn(find(n, 'showDataLabelsRange')?.attrs.val),
    position: val(n, 'dLblPos'), separator: kid(n, 'separator')?.text, code: kid(n, 'numFmt') && !isOn(kid(n, 'numFmt').attrs.sourceLinked) ? kid(n, 'numFmt').attrs.formatCode : null,
    font: textFont(n, theme, font), fill: readPaint(kid(n, 'spPr'), theme), text: readText(kid(kid(n, 'tx'), 'rich'), theme, textFont(n, theme, font), 'center')
  })
  const all = isOn(val(node, 'delete')) ? {} : one(node)
  all.items = new Map(kids(node, 'dLbl').map(n => [num(n, 'idx', -1), isOn(val(n, 'delete')) ? {} : { ...all, ...one(n), position: val(n, 'dLblPos') ?? all.position }]))
  return all
}
/** Font from a <c:txPr>. */
export const textFont = (node, theme, base) => readFont(kid(kid(kid(kid(node, 'txPr'), 'p'), 'pPr'), 'defRPr'), theme, base)

export const readLayout = node => {
  const m = kid(kid(node, 'layout'), 'manualLayout')
  return m && num(m, 'x') !== undefined ? { x: num(m, 'x'), y: num(m, 'y', 0), w: num(m, 'w'), h: num(m, 'h'), inner: val(m, 'layoutTarget') === 'inner' } : null
}
function readTitle(node, theme, font, lookup) {
  if (!node) return null
  const rich = kid(kid(node, 'tx'), 'rich'), base = textFont(node, theme, font)
  const text = rich ? readText(rich, theme, base, 'center')
    : [{ align: 'center', runs: [{ font: { ...base, name: base.ea }, text: (readData(kid(node, 'tx'), lookup)?.values ?? []).join(' ') }] }]
  const turn = kid(rich ?? kid(node, 'txPr'), 'bodyPr')?.attrs
  return { text, auto: !kid(node, 'tx'), layout: readLayout(node), overlay: on(node, 'overlay', theme), rotation: turn?.rot === undefined ? null : number(turn.rot, 0) / 60000, upright: /^(eaVert|wordArtVert)/.test(turn?.vert ?? '') }
}

const seriesName = (node, lookup) => {
  const tx = kid(node, 'tx'), direct = kid(tx, 'v')
  return direct ? direct.text : tx ? shown(readData(tx, lookup) ?? { values: [] }).join(' ') : null
}

function readSeries(node, { type, theme, font, lookup, labels, date1904, vary, style, markers, count, solid }) {
  const index = Math.max(0, Math.trunc(num(node, 'idx', 0))), color = seriesColor(index, theme.colors, count), props = kid(node, 'spPr'), lineLike = ['lineChart', 'scatterChart', 'radarChart', 'stockChart'].includes(type)
  const paint = (spPr, base) => lineLike
    ? { fill: base, ...readLine(kid(spPr, 'ln'), theme, base, 3) } : { fill: (solid ? readFill : readPaint)(spPr, theme, base), ...readLine(kid(spPr, 'ln'), theme, null, 1) } // ponytail: the faces of 3-D charts have one colour each
  const marker = (m, own) => {
    const symbol = val(m, 'symbol') ?? (markers ? ['diamond', 'square', 'triangle', 'x', 'star', 'circle', 'dash'][index % 7] : 'none'), spPr = kid(m, 'spPr')
    return { symbol, size: num(m, 'size', 5) * 96 / 72, fill: readPaint(spPr, theme, own), ...readLine(kid(spPr, 'ln'), theme, own, 1) }
  }
  const main = paint(props, color)
  const vals = readData(kid(node, 'val') ?? kid(node, 'yVal'), lookup) ?? { values: [], codes: [] }
  const cats = splitLevels(readData(kid(node, 'cat') ?? kid(node, 'xVal'), lookup), vals.values.length, (v, code) => shown({ values: [v], codes: [code] }, date1904)[0])
  // The slice "Other" of a pie of pie counts as a point.
  const varied = i => seriesColor(Math.max(0, i), theme.colors, vals.values.length + (type === 'ofPieChart'))
  const points = new Map(kids(node, 'dPt').map(p => {
    const i = num(p, 'idx', 0), base = vary ? varied(i) : main.fill
    return [i, { ...paint(kid(p, 'spPr'), base), marker: kid(p, 'marker') && marker(kid(p, 'marker'), base), explosion: num(p, 'explosion') }]
  }))
  if (type === 'scatterChart' && style === 'marker' && !kid(props, 'ln')) main.line = null
  return {
    index, order: num(node, 'order', index), name: seriesName(node, lookup), ...main, points, vary, color: i => points.get(i) ?? (vary ? { ...main, fill: varied(i) } : main),
    shape: val(node, 'shape'), marker: marker(kid(node, 'marker'), lineLike ? main.line ?? color : color), smooth: lineLike && type !== 'radarChart' && on(node, 'smooth', theme), explosion: num(node, 'explosion', 0),
    cats: cats && { ...cats, text: shown(cats, date1904) }, values: vals.values.map(v => typeof v === 'number' ? v : null), codes: vals.codes,
    range: kids(kid(find(node, 'datalabelsRange'), 'dlblRangeCache'), 'pt').reduce((a, p) => { a[number(p.attrs.idx, 0)] = kid(p, 'v')?.text; return a }, {}),
    sizes: readData(kid(node, 'bubbleSize'), lookup)?.values, labels: readLabels(kid(node, 'dLbls'), theme, font, labels),
    trends: kids(node, 'trendline').slice(0, 50).map(t => readTrend(t, theme, font)).filter(Boolean),
    errors: readErrorBars(node, type, theme, n => readData(n, lookup))
  }
}

function readAxis(node, theme, font, lookup) {
  const s = kid(node, 'scaling'), format = kid(node, 'numFmt')?.attrs, grid = kid(node, 'majorGridlines'), minor = kid(node, 'minorGridlines'), turn = kid(kid(node, 'txPr'), 'bodyPr')?.attrs
  return {
    id: val(node, 'axId'), kind: node.name, hidden: on(node, 'delete', theme), side: val(node, 'axPos', 'l'), cross: val(node, 'crossAx'), crosses: val(node, 'crosses', 'autoZero'), crossesAt: num(node, 'crossesAt'),
    min: num(s, 'min'), max: num(s, 'max'), log: num(s, 'logBase'), reverse: val(s, 'orientation') === 'maxMin', major: num(node, 'majorUnit'), majorTime: val(node, 'majorTimeUnit', 'days'), baseTime: val(node, 'baseTimeUnit'),
    code: format && !isOn(format.sourceLinked) ? format.formatCode : null, grid: grid && readLine(kid(kid(grid, 'spPr'), 'ln'), theme, '#868686', 1),
    minorGrid: minor && readLine(kid(kid(minor, 'spPr'), 'ln'), theme, '#868686', 1), minor: num(node, 'minorUnit'),
    ...readLine(kid(kid(node, 'spPr'), 'ln'), theme, '#868686', 1), tick: val(node, 'majorTickMark', 'cross'), labels: val(node, 'tickLblPos', 'nextTo'), skip: num(node, 'tickLblSkip'), flat: isOn(val(node, 'noMultiLvlLbl', '0')),
    font: textFont(node, theme, font), rotation: turn?.rot === undefined || Math.abs(turn.rot) > 5400000 ? null : turn.rot / 60000, upright: /^(eaVert|wordArtVert)/.test(turn?.vert ?? ''),
    title: readTitle(kid(node, 'title'), theme, { ...font, bold: true }, lookup), between: val(node, 'crossBetween', 'between') === 'between', units: { hundreds: 100, thousands: 1e3, tenThousands: 1e4, hundredThousands: 1e5, millions: 1e6, tenMillions: 1e7, hundredMillions: 1e8, billions: 1e9 }[val(kid(node, 'dispUnits'), 'builtInUnit')] ?? 1
  }
}

/** Formulas a chart needs from the cells because the file has no cached values. */
export const uncached = node => node.kids.flatMap(k => /^(num|str|multiLvlStr)Ref$/.test(k.name) ? k.kids.some(c => /Cache$/.test(c.name)) ? [] : [kid(k, 'f')?.text ?? ''] : uncached(k))

/** Model of a chart part. `lookup(formula)` gives { values, codes } of a cell range. */
export function readChart(root, theme, lookup, warn) {
  const chart = kid(root, 'chart'), plot = kid(chart, 'plotArea'), date1904 = isOn(val(root, 'date1904', '0')), font = textFont(root, theme, baseFont(theme, 'mn', 10, '#000000'))
  const groups = [], count = plot?.kids.reduce((n, k) => n + kids(k, 'ser').length, 0)
  for (const node of plot?.kids ?? []) {
    if (!/Chart$/.test(node.name)) continue
    // A line in 3-D is a ribbon with a fill, so it is read like an area.
    const solid = Object.hasOwn(SOLID, node.name), type = solid ? SOLID[node.name] : node.name === 'surface3DChart' ? 'surfaceChart' : node.name
    if (!TYPES.includes(type)) { warn(`chart type not supported: ${node.name}`); continue }
    const pie = /pie|doughnut/i.test(type), series = kids(node, 'ser'), vary = on(node, 'varyColors', theme) && (pie || series.length === 1), labels = readLabels(kid(node, 'dLbls'), theme, font, null)
    const style = val(node, 'scatterStyle') ?? val(node, 'radarStyle')
    const context = { type, count, solid, theme, font, lookup, labels, date1904, vary: vary && !['lineChart', 'scatterChart', 'radarChart'].includes(type), style, markers: type === 'lineChart' ? isOn(val(node, 'marker', '0')) : type === 'scatterChart' ? style !== 'line' && style !== 'smooth' : style === 'marker' }
    const bars = kid(node, 'upDownBars'), high = kid(node, 'hiLowLines'), drops = kid(node, 'dropLines'), links = type === 'barChart' && kid(node, 'serLines')
    groups.push({
      surface: type === 'surfaceChart' ? readSurface(node, chart, theme) : null,
      type, series: series.map(s => readSeries(s, context)).sort((a, b) => a.order - b.order), horizontal: val(node, 'barDir') === 'bar', grouping: val(node, 'grouping', 'standard'), filled: style === 'filled',
      gap: num(node, 'gapWidth', 150) / 100, overlap: num(node, 'overlap', 0) / 100, start: num(node, 'firstSliceAng', 0), hole: type === 'doughnutChart' ? num(node, 'holeSize', 50) / 100 : 0, bubble: num(node, 'bubbleScale', 100) / 100,
      of: type === 'ofPieChart' && readOfPie(node, theme, val(root, 'lang')),
      solid, ribbon: node.name === 'line3DChart', deep: solid && val(node, 'grouping', type === 'barChart' ? 'clustered' : 'standard') === 'standard', gapDepth: amount(node, 'gapDepth', 150, 0, 500) / 100, shape: val(node, 'shape', 'box'),
      axes: kids(node, 'axId').map(a => a.attrs.val), high: high && readLine(kid(kid(high, 'spPr'), 'ln'), theme, '#000000', 1),
      drops: drops && readLine(kid(kid(drops, 'spPr'), 'ln'), theme, '#000000', 1), links: links && readLine(kid(kid(links, 'spPr'), 'ln'), theme, '#000000', 1),
      bars: bars && ['upBars', 'downBars'].map((n, i) => { const p = kid(kid(bars, n), 'spPr'); return { fill: readPaint(p, theme, i ? '#404040' : '#ffffff'), ...readLine(kid(p, 'ln'), theme, '#000000', 1) } })
    })
  }
  if (!groups.length) return null
  const view = groups.every(g => g.solid) ? readView(chart, theme, groups.some(g => g.horizontal), groups[0].type === 'pieChart') : null
  if (view && kid(plot, 'dTable')) warn('the data table of a 3-D chart is not drawn')
  groups.sort((a, b) => TYPES.indexOf(a.type) - TYPES.indexOf(b.type))

  const legend = kid(chart, 'legend'), table = kid(plot, 'dTable'), props = kid(root, 'spPr'), all = groups.flatMap(g => g.series)
  const untitled = on(chart, 'autoTitleDeleted', theme)
  let title = readTitle(kid(chart, 'title'), theme, { ...font, size: font.size * 1.8, bold: true }, lookup)
  if (title?.auto || (!title && !kid(chart, 'title') && !untitled && all.length === 1 && all[0].name)) {
    const base = textFont(kid(chart, 'title'), theme, { ...font, size: font.size * 1.8, bold: true })
    title = { layout: null, overlay: false, rotation: null, ...title, text: [{ align: 'center', runs: [{ text: all.length === 1 && all[0].name || 'グラフ タイトル', font: { ...base, name: base.ea } }] }] }
  }
  return {
    japanese: /^ja/i.test(val(root, 'lang')),
    view,
    date1904, font, title, groups, axes: new Map(plot.kids.filter(k => /Ax$/.test(k.name)).map(k => readAxis(k, theme, font, lookup)).map(a => [a.id, a])),
    table: table && readDataTable(table, theme, textFont(table, theme, font), name => on(table, name, theme)),
    layout: readLayout(plot), plot: { fill: readPaint(kid(plot, 'spPr'), theme), ...readLine(kid(kid(plot, 'spPr'), 'ln'), theme) }, blanks: val(chart, 'dispBlanksAs', theme.excel2007 ? 'gap' : 'zero'),
    fill: readPaint(props, theme, '#ffffff'), ...readLine(kid(props, 'ln'), theme, '#868686', 1), rounded: on(root, 'roundedCorners', theme),
    legend: legend && { side: val(legend, 'legendPos', 'r'), overlay: on(legend, 'overlay', theme), layout: readLayout(legend), font: textFont(legend, theme, font), hidden: new Set(kids(legend, 'legendEntry').filter(e => isOn(val(e, 'delete', '0'))).map(e => num(e, 'idx', -1))) }
  }
}

// ---- Drawing ----

export { categoryScale, drawMarker, drawTitle, label, named, textSize, valueScale, widthOf } // for surface.js, chart-table.js and chartex.js

const named = (font, text) => ({ ...font, name: /[^\0-\u024f]/.test(text) ? font.ea : font.latin })
const widthOf = (ctx, font, text) => { ctx.font = cssFont(named(font, text)); return ctx.measureText(text).width }

/** One line of text whose middle is at (x, y); align as in canvas. */
function label(ctx, font, text, x, y, align = 'center', angle = 0) {
  ctx.save()
  ctx.translate(x, y)
  ctx.rotate(angle * Math.PI / 180)
  ctx.font = cssFont(named(font, text))
  ctx.fillStyle = font.color
  ctx.textAlign = align
  const { actualBoundingBoxAscent: up, actualBoundingBoxDescent: down } = ctx.measureText('0')
  ctx.fillText(text, 0, (up - down) / 2)
  ctx.restore()
}

const nice = (span, count) => {
  const raw = span / Math.max(1, count), power = 10 ** Math.floor(Math.log10(raw))
  return +([1, 2, 5, 10].find(k => k * power >= raw * 0.999999) * power).toPrecision(12)
}

/** Limits and tick values of a value axis, chosen as Excel does when the file leaves them open. */
function valueScale(axis, low, high, length, spare = 0.05) {
  if (!(low <= high)) [low, high] = [0, 1]
  if (axis.log > 1) {
    const at = v => Math.log(v) / Math.log(axis.log), min = axis.min > 0 ? at(axis.min) : Math.floor(at(low > 0 ? low : 1)), max = axis.max > 0 ? at(axis.max) : Math.max(min + 1, Math.ceil(at(high > 0 ? high : 10)))
    const ticks = []
    for (let e = Math.ceil(min - 1e-9); e <= max + 1e-9 && ticks.length < 100; e++) ticks.push(axis.log ** e)
    return { min: axis.log ** min, max: axis.log ** max, ticks, at: v => v > 0 ? (at(v) - min) / (max - min) : 0 }
  }
  let min = axis.min ?? low, max = axis.max ?? high
  if (axis.min === undefined && low >= 0 && (high - low) / (high || 1) > 1 / 6 || (low === high && low > 0 && axis.min === undefined)) min = 0
  if (axis.max === undefined && high <= 0 && (high - low) / -(low || -1) > 1 / 6) max = 0
  if (min === max) max = min + 1
  if (min > max) [min, max] = [max - 1, max]
  const room = max - min, count = Math.min(10, Math.max(1, Math.floor(length / Math.max(18, lineHeight(named(axis.font, '0')) * 0.95))))
  // Excel leaves at least 5% free beyond the data, but not in surface charts, nor in other 3-D charts with all values on one side of zero.
  const top = axis.max === undefined && max > 0 ? max + room * spare : max, bottom = axis.min === undefined && min < 0 ? min - room * spare : axis.min === undefined && min > 0 ? min - room / 2 : min
  const step = axis.major > 0 && (top - bottom) / axis.major < 1000 ? axis.major : nice(top - bottom, count)
  if (axis.max === undefined) max = Math.ceil(top / step - 1e-9) * step
  if (axis.min === undefined) min = Math.floor(bottom / step + 1e-9) * step
  const ticks = []
  for (let i = 0; min + i * step <= max + step * 1e-6 && i < 1000; i++) ticks.push(+(min + i * step).toPrecision(12))
  return { min, max, step, ticks, at: v => (v - min) / (max - min) }
}

const dayOf = v => new Date((v - 25569) * 864e5)
const TIME = { days: v => Math.floor(v), months: v => dayOf(v).getUTCFullYear() * 12 + dayOf(v).getUTCMonth(), years: v => dayOf(v).getUTCFullYear() }

/** Slots of a category axis: which slot each point is in, and the text of each slot. */
function categoryScale(axis, series, date1904) {
  const source = series.find(s => s.cats)?.cats, count = Math.max(1, ...series.map(s => Math.max(s.values.length, s.cats?.values.length ?? 0)))
  const plain = { count, first: 1, slot: i => i, text: i => source ? source.text[i] ?? '' : String(i + 1), code: source?.codes[0] }
  if (axis.kind !== 'dateAx' || !source?.values.length || source.values.some(v => typeof v !== 'number')) {
    if (axis.code && source) plain.text = i => typeof source.values[i] === 'number' ? formatValue(source.values[i], axis.code, date1904) : source.text[i] ?? ''
    if (source?.levels?.length) {
      if (axis.flat) { const flat = flatten(source.text, source.levels); plain.text = i => flat[i] ?? '' } else plain.levels = source.levels
    }
    return plain
  }
  const shift = date1904 ? 1462 : 0, days = source.values.map(v => v + shift), sorted = [...new Set(days)].sort((a, b) => a - b), gap = Math.min(...sorted.slice(1).map((v, i) => v - sorted[i]))
  const unit = TIME[axis.baseTime] ? axis.baseTime : gap >= 365 ? 'years' : gap >= 28 ? 'months' : 'days', at = TIME[unit], first = at(sorted[0]), slots = at(sorted.at(-1)) - first + 1
  if (slots > 20000) return plain
  const serial = i => unit === 'days' ? first + i : Date.UTC(unit === 'years' ? first + i : Math.floor((first + i) / 12), unit === 'years' ? 0 : (first + i) % 12, 1) / 864e5 + 25569
  const every = axis.major ? Math.max(1, Math.round(axis.major * ({ days: 1, months: 30.4, years: 365 }[axis.majorTime] ?? 1) / { days: 1, months: 30.4, years: 365 }[unit])) : undefined
  return { dated: true, count: slots, first: unit === 'days' ? first - shift : 1, slot: i => days[i] === undefined ? null : at(days[i]) - first, text: i => formatValue(serial(i) - shift, axis.code ?? source.codes[0], date1904), every }
}

const total = (group, i) => group.series.reduce((sum, s) => sum + Math.abs(s.values[i] ?? 0), 0)
/** For each series and point its [from, to] on the value axis; lines and unstacked bars start at 0. */
function stack(group) {
  const up = [], down = [], percent = group.grouping === 'percentStacked'
  if (!percent && group.grouping !== 'stacked') return group.series.map(s => s.values.map(v => v === null ? null : [0, v]))
  return group.series.map(s => s.values.map((v, i) => {
    if (v === null) return group.type === 'barChart' ? null : [up[i] ?? 0, up[i] ?? 0]
    const x = percent ? v / (total(group, i) || 1) : v, side = x < 0 && group.type === 'barChart' ? down : up, from = side[i] ?? 0
    side[i] = from + x
    return [from, side[i]]
  }))
}

function drawMarker(ctx, m, x, y) {
  if (!m || m.symbol === 'none') return
  const r = m.size / 2, path = points => { ctx.beginPath(); for (const [px, py] of points) ctx.lineTo(x + px * r, y + py * r); ctx.closePath() }
  const cross = lines => { ctx.beginPath(); for (const [a, b, c, d] of lines) { ctx.moveTo(x + a * r, y + b * r); ctx.lineTo(x + c * r, y + d * r) } }
  const open = { x: [[-1, -1, 1, 1], [-1, 1, 1, -1]], star: [[-1, -1, 1, 1], [-1, 1, 1, -1], [0, -1, 0, 1]], plus: [[-1, 0, 1, 0], [0, -1, 0, 1]], dash: [[-1, 0, 1, 0]], dot: [[-0.5, 0, 0.5, 0]] }[m.symbol]
  if (open) { cross(open); stroke(ctx, m); return }
  if (m.symbol === 'diamond') path([[0, -1.2], [1.2, 0], [0, 1.2], [-1.2, 0]])
  else if (m.symbol === 'triangle') path([[0, -1], [1, 1], [-1, 1]])
  else if (m.symbol === 'square') path([[-1, -1], [1, -1], [1, 1], [-1, 1]])
  else { ctx.beginPath(); ctx.arc(x, y, r, 0, 2 * Math.PI) }
  fillPath(ctx, m.fill, [x - r, y - r, 2 * r, 2 * r])
  stroke(ctx, m)
}

/** Adds a line through the points to the path; smooth lines go through every point too. */
function trace(ctx, points, smooth, move = true) {
  points.forEach(([x, y], i) => {
    if (!i) { if (move) ctx.moveTo(x, y); else ctx.lineTo(x, y); return }
    if (!smooth) { ctx.lineTo(x, y); return }
    const [x0, y0] = points[i - 2] ?? points[i - 1], [x1, y1] = points[i - 1], [x3, y3] = points[i + 1] ?? points[i]
    ctx.bezierCurveTo(x1 + (x - x0) / 6, y1 + (y - y0) / 6, x - (x3 - x1) / 6, y - (y3 - y1) / 6, x, y)
  })
}

const bounds = points => {
  const [l, t, r, b] = points.reduce(([l, t, r, b], [x, y]) => [Math.min(l, x), Math.min(t, y), Math.max(r, x), Math.max(b, y)], [Infinity, Infinity, -Infinity, -Infinity])
  return [l, t, r - l, b - t]
}

/** Text of a data label, or '' for none. */
/** Shares of a pie in whole percents, as fractions. Like Excel, they add up to 100: the points closest to the other way of rounding give in, the first of equals first. */
function wholeShares(values) {
  const parts = values.map(v => Math.max(0, v ?? 0)), sum = parts.reduce((a, v) => a + v, 0) || 1, exact = parts.map(v => v / sum * 100), whole = exact.map(Math.round)
  const off = Math.round(100 - whole.reduce((a, v) => a + v, 0)), way = Math.sign(off), order = exact.map((v, i) => [+((v - whole[i]) * way).toFixed(9), i]).filter(([over]) => over > 0).sort((a, b) => b[0] - a[0] || a[1] - b[1])
  for (const [, i] of order.slice(0, Math.abs(off))) whole[i] += way
  return whole.map(v => v / 100)
}
/** `share` of a pie, and the same in `whole` percents. */
function labelText(l, s, i, share, whole = share) {
  if (!l) return ''
  const code = l.code ?? s.codes[i] ?? 'General', v = s.values[i]
  if (l.text?.length) {
    const fields = { '': '', CELLRANGE: s.range?.[i] ?? '', SERIESNAME: s.name ?? '', CATEGORYNAME: s.cats?.text[i] ?? '', XVALUE: s.cats?.text[i] ?? '', VALUE: v === null ? '' : formatValue(v, code), YVALUE: v === null ? '' : formatValue(v, code), PERCENTAGE: formatValue(whole ?? 0, '0%') }
    return l.text.map(p => p.runs.map(r => fields[r.field] ?? r.text).join('')).join('\n')
  }
  return [l.range && s.range?.[i], l.series && s.name, l.category && (s.cats?.text[i] ?? String(i + 1)), l.value && v !== null && formatValue(v, l.code ?? code), l.size && s.sizes?.[i] !== undefined && general(s.sizes[i]),
    l.percent && share !== undefined && (l.code && l.code !== '0%' && /%/.test(l.code) ? formatValue(share, l.code) : formatValue(whole, '0%'))].filter(t => typeof t === 'string' && t !== '').join(l.separator ?? ', ')
}
const drawLabels = (ctx, { size: [w, h] }, labels) => {
  // A label that was moved by hand stores how far, as a fraction of the chart.
  for (const [l, text, x, y, align] of labels) drawLabel(ctx, l, text, x + (l.layout?.x ?? 0) * w, y + (l.layout?.y ?? 0) * h, align)
}
function drawLabel(ctx, l, text, x, y, align = 'center') {
  const lines = text.split('\n'), height = l.font.size * 1.6
  if (l.fill) {
    const w = Math.max(...lines.map(t => widthOf(ctx, l.font, t))) + 6
    const box = [align === 'center' ? x - w / 2 : align === 'left' ? x - 3 : x - w + 3, y - height * lines.length / 2, w, height * lines.length]
    ctx.beginPath()
    ctx.rect(...box)
    fillPath(ctx, l.fill, box)
  }
  lines.forEach((t, k) => label(ctx, l.font, t, x, y + (k - (lines.length - 1) / 2) * height, align))
}

function drawTitle(ctx, title, x, y, w, h, angle = 0) {
  ctx.save()
  ctx.translate(x + w / 2, y + h / 2)
  ctx.rotate(angle * Math.PI / 180)
  if (angle % 180) [w, h] = [h, w]
  ctx.translate(-w / 2, -h / 2)
  drawTextBox(ctx, { text: title.text, inset: [0, 0, 0, 0], wrap: true, valign: 'center', clip: false }, w, h)
  ctx.restore()
}
const textSize = (ctx, text, inner) => { const lines = layoutText(ctx, text, inner); return [Math.max(...lines.map(l => l.width)), lines.reduce((s, l) => s + l.height, 0)] }

export function drawChart(ctx, m, w, h) {
  ctx.save()
  ctx.beginPath()
  ctx.roundRect(0, 0, w, h, m.rounded ? 12 : 0)
  fillPath(ctx, m.fill, [0, 0, w, h])
  stroke(ctx, m)
  ctx.clip()
  const area = { l: 10, t: 9, r: w - 10, b: h - 9 }
  m = { ...m, size: [w, h] }

  if (m.title) {
    const [tw, th] = textSize(ctx, m.title.text, w * 0.8), at = m.title.layout
    drawTitle(ctx, m.title, at ? at.x * w : (w - tw) / 2 - 1, at ? at.y * h : area.t, tw + 2, th, 0)
    if (!m.title.overlay) area.t += th + 5
  }
  const surface = m.groups.find(g => g.surface)
  if (surface) scaleSurface(m, surface, area)
  if (m.legend) drawLegend(ctx, m, area, w, h)

  const round = m.groups.filter(g => /pie|doughnut/i.test(g.type)), radar = m.groups.filter(g => g.type === 'radarChart'), flat = m.groups.filter(g => !round.includes(g) && !radar.includes(g) && !g.surface)
  const fixed = m.layout && m.layout.w > 0 && m.layout.h > 0 && { l: m.layout.x * w, t: m.layout.y * h, r: (m.layout.x + m.layout.w) * w, b: (m.layout.y + m.layout.h) * h }
  if (flat.length) drawPlot(ctx, m, flat, fixed || area, !!fixed && m.layout.inner)
  for (const g of round) (g.of ? drawOfPie : m.view ? drawPie3d : drawPie)(ctx, m, g, fixed || area)
  if (radar.length) drawRadar(ctx, m, radar, fixed || area)
  if (surface) drawSurface(ctx, m, surface, fixed || area, !!fixed && m.layout.inner)
  ctx.restore()
}

/** Draws the legend and takes its room from `area`. */
function drawLegend(ctx, m, area, w, h) {
  const { font, side, layout, overlay, hidden } = m.legend, row = Math.max(lineHeight(named(font, 'あ')) * 0.9, font.size * 1.6), first = m.groups[0]
  let entries = m.groups.flatMap(g => g.series.map((s, i) => ({ g, s, text: s.name ?? `系列${i + 1}`, paint: s })))
  if (first.bands) {
    entries = first.bands.map((b, i) => ({ g: first, s: {}, text: b.text, paint: b, i }))
    if (side !== 't' && side !== 'b') entries.reverse()
  } else if (first.series[0]?.vary) entries = first.series[0].values.map((_, i) => ({ g: first, s: first.series[0], text: first.series[0].cats?.text[i] ?? String(i + 1), paint: first.series[0].color(i) }))
  else if (first.type === 'barChart' && (side === 'r' || side === 'l') && first.series.length === m.groups.flatMap(g => g.series).length && (first.horizontal !== /stacked/i.test(first.grouping))) entries.reverse()
  entries.push(...m.groups.flatMap(g => g.series.flatMap((s, i) => s.trends.map(t => ({ g, trend: true, text: trendName(t, s.name ?? `系列${i + 1}`, m.japanese), paint: t })))))
  entries = entries.map((e, i) => ({ i, ...e })).filter(e => !hidden.has(e.i))
  if (!entries.length) return
  const key = entries.some(e => e.trend || ['lineChart', 'scatterChart', 'radarChart', 'stockChart'].includes(e.g.type)) ? 28 : 9, vertical = side === 'r' || side === 'l' || side === 'tr'
  const limit = vertical ? w * 0.4 : area.r - area.l
  for (const e of entries) e.width = Math.min(widthOf(ctx, font, e.text), limit - key - 8) + key + 6
  const lines = [[]]
  let used = 0
  const across = layout?.w ? layout.w * w : limit
  for (const e of entries) {
    if (lines.at(-1).length && (vertical && !(layout?.w > 0.5) || used + e.width + 12 > across)) { lines.push([]); used = 0 }
    lines.at(-1).push(e)
    used += e.width + 12
  }
  const span = Math.max(...lines.map(l => l.reduce((s, e) => s + e.width + 12, -12))), tall = lines.length * row
  let x = side === 'l' ? area.l : vertical ? area.r - span : (w - span) / 2, y = side === 't' ? area.t : side === 'b' ? area.b - tall : side === 'tr' ? area.t : area.t + Math.max(0, area.b - area.t - tall) / 2
  if (layout) { x = layout.x * w + 3; y = layout.y * h + (layout.h ? Math.max(0, layout.h * h - tall) / 2 : 0) }
  if (!overlay) {
    if (side === 'l') area.l += span + 10
    else if (vertical) area.r -= span + 10
    else if (side === 't') area.t += tall + 5
    else area.b -= tall + 5
  }
  lines.forEach((line, k) => {
    let left = x + (vertical ? 0 : (span - line.reduce((s, e) => s + e.width + 12, -12)) / 2)
    const middle = y + (k + 0.5) * row
    for (const { g, s, paint, text, width, trend } of line) {
      if (trend || ['lineChart', 'scatterChart', 'radarChart', 'stockChart'].includes(g.type) && !g.filled) {
        ctx.beginPath()
        ctx.moveTo(left, middle)
        ctx.lineTo(left + key, middle)
        stroke(ctx, paint)
        if (!trend) drawMarker(ctx, s.marker, left + key / 2, middle)
      } else {
        ctx.beginPath()
        ctx.rect(left + (key - 7) / 2, middle - 3.5, 7, 7)
        fillPath(ctx, paint.fill, [left + (key - 7) / 2, middle - 3.5, 7, 7])
        stroke(ctx, { ...paint, lineWidth: Math.min(1, paint.lineWidth) })
      }
      let t = text
      while (t.length > 1 && widthOf(ctx, font, t) > width - key - 5) t = t.replace(/.…?$/u, '…').replace(/^…$/, '')
      label(ctx, font, t, left + key + 5, middle, 'left')
      left += width + 12
    }
  })
}

const TABLE_GAP = 10 // between the axis labels and a data table that does not replace them

/** Charts with axes: columns, bars, lines, areas, scatter, bubbles and stock. */
function drawPlot(ctx, m, groups, area, inner) {
  // Each pair of axes: x runs along the categories (or the x values of a scatter chart), y along the values.
  const pairs = new Map()
  const free = kind => ({ kind, hidden: true, side: kind === 'catAx' ? 'b' : 'l', crosses: 'autoZero', labels: 'none', font: m.font, between: true, units: 1, tick: 'none' })
  for (const g of groups) {
    const scatter = g.type === 'scatterChart' || g.type === 'bubbleChart', key = g.axes.join()
    if (!pairs.has(key)) {
      const [a, b] = g.axes.map(id => m.axes.get(id))
      pairs.set(key, { x: a ?? free('catAx'), y: b ?? free('valAx'), scatter, groups: [], swap: false })
    }
    const pair = pairs.get(key)
    pair.groups.push(g)
    pair.swap ||= g.type === 'barChart' && g.horizontal
    g.spans = stack(g)
    const share = g.grouping === 'percentStacked' ? i => 1 / (total(g, i) || 1) : undefined
    g.errors = g.series.map((s, k) => s.errors.map(e => {
      const xs = e.x && s.values.map((v, i) => v === null ? null : xValue(s, i))
      return { ...e, spans: e.x ? errorSpans(e, xs, xs, pair.x.log > 1) : errorSpans(e, s.values, g.spans[k].map(span => span?.[1]), pair.y.log > 1, share) }
    }))
  }
  const all = [...pairs.values()], host = m.table && !m.view && all.find(p => !p.scatter), loose = host?.swap && !inner
  // Trendlines come first, because the axes make room for them. On a category axis x counts from 1, on one of days it is the date.
  let work = 1e7 // for all of them together: every series can have many, and each looks at all points several times
  for (const p of all) {
    const scale = p.scatter ? null : categoryScale(p.x, p.groups.flatMap(g => g.series), m.date1904), options = { category: !p.scatter, logX: p.scatter && p.x.log > 1, logY: p.y.log > 1 }
    const x = (s, i) => p.scatter ? xValue(s, i) : scale.slot(i) === null ? null : scale.slot(i) + scale.first
    p.curves = p.groups.flatMap(g => g.series.flatMap(s => {
      const data = s.trends.length ? s.values.flatMap((v, i) => v === null || x(s, i) === null ? [] : [[x(s, i), v]]) : []
      return s.trends.flatMap(t => { if ((work -= (data.length + 100) * (t.degree + 1) ** 2) < 0) return []; const c = trendCurve(t, data, options); return c ? { ...c, g, t, points: p.scatter ? c.points : c.points.map(([a, b]) => [a - scale.first, b]) } : [] })
    }))
  }

  const measure = plot => {
    for (const p of all) {
      const lows = [], highs = [], [wide, tall] = [plot.r - plot.l, plot.b - plot.t], series = p.groups.flatMap(g => g.series)
      for (const g of p.groups) for (const spans of g.spans) for (const s of spans) if (s) { const from = /stacked/i.test(g.grouping) ? s[0] : s[1]; lows.push(Math.min(from, s[1])); highs.push(Math.max(from, s[1])) }
      const bends = p.curves.flatMap(c => c.points).filter(([x, y]) => (x > 0 || !(p.scatter && p.x.log > 1)) && (y > 0 || !(p.y.log > 1)))
      for (const [, y] of bends) { lows.push(y); highs.push(y) }
      const reach = x => p.groups.flatMap(g => g.errors.flat()).filter(e => e.x === x).flatMap(e => e.spans).flatMap(span => span?.[1] ?? [])
      for (const v of reach(false)) { lows.push(v); highs.push(v) }
      const least = a => a.reduce((x, y) => Math.min(x, y), Infinity), most = a => a.reduce((x, y) => Math.max(x, y), -Infinity)
      const percent = p.groups.every(g => g.grouping === 'percentStacked')
      p.ys = valueScale(percent ? { ...p.y, max: p.y.max ?? (most(highs) > 1.000001 ? undefined : 1), min: p.y.min ?? (least(lows) < -1.000001 ? undefined : least(lows) < 0 ? -1 : 0) } : p.y, least(lows), most(highs), p.swap ? wide / 2.5 : tall, m.view && least(lows) * most(highs) >= 0 ? 0 : undefined)
      p.yCode = p.y.code ?? (percent ? '0%' : series.find(s => s.codes.length)?.codes[0] ?? 'General')
      if (p.scatter) {
        const xs = series.flatMap(s => s.values.map((_, i) => xValue(s, i))).filter(v => v !== null).concat(bends.map(b => b[0]), reach(true))
        p.xs = valueScale(p.x, least(xs), most(xs), wide / 2.5)
        p.xCode = p.x.code ?? series[0]?.cats?.codes[0] ?? 'General'
      } else {
        const c = categoryScale(m.view ? { ...p.x, flat: true } : p.x, series, m.date1904), above = !!host && !p.swap && !c.dated, between = p.y.between || c.count === 1 || above
        p.joined = above && p === host
        // A forecast adds empty categories, outside of all groups; also to a hidden second axis, whose series stay above the others.
        const far = all.filter(q => q === p || (p.x.hidden && !q.scatter)).flatMap(q => q.curves).flatMap(c => c.points.map(b => b[0]))
        const count = Math.max(c.count, Math.min(20000, Math.ceil(most(far) - (between ? 0.5 : 0) - 1e-9) + 1)), added = Array.from({ length: count - c.count }, (_, i) => [c.count + i, ''])
        c.levels = c.levels?.map(groups => [...groups, ...added])
        c.count = count
        p.xs = { ...c, min: 0, max: c.count - 1, between, at: i => between ? (i + 0.5) / c.count : i / (c.count - 1) }
      }
    }
  }

  // Where an axis sits on the other one, 0..1.
  const position = (axis, other, scale, category) => {
    let t = axis.crosses === 'max' ? 1 : axis.crosses === 'min' ? 0 : category ? 0 : Math.min(1, Math.max(0, scale.at(scale.min > 0 && !axis.crossesAt ? scale.min : 0)))
    if (axis.crossesAt !== undefined) t = category ? Math.min(1, Math.max(0, (axis.crossesAt - 1) / scale.count)) : Math.min(1, Math.max(0, scale.at(axis.crossesAt)))
    return other.reverse ? 1 - t : t
  }
  const layoutAxis = (p, axis, plot) => {
    const isX = axis === p.x, vertical = isX === p.swap, scale = isX ? p.xs : p.ys, at = position(axis, isX ? p.y : p.x, isX ? p.ys : p.xs, !isX && !p.scatter)
    const size = vertical ? plot.b - plot.t : plot.r - plot.l, values = isX && !p.scatter ? null : scale.ticks, code = isX ? p.xCode : p.yCode
    const out = { axis, vertical, scale, at, isX, items: [], extent: 0, angle: 0 }
    out.edge = axis.labels === 'low' ? 0 : axis.labels === 'high' ? 1 : at
    // Labels are outside the plot unless they stand next to an axis that runs through it.
    out.far = axis.labels === 'high' ? !(isX ? p.y : p.x).reverse : axis.labels === 'low' ? !!(isX ? p.y : p.x).reverse : at > 0.999
    if (axis.labels === 'low' || axis.labels === 'high') out.edge = out.far ? 1 : 0
    const place = t => axis.reverse ? 1 - t : t
    if (values) out.items = values.map(v => ({ t: place(scale.at(v)), lines: [formatValue(v / axis.units, code, m.date1904)] }))
    else out.items = Array.from({ length: scale.count }, (_, i) => ({ t: place(scale.at(i)), lines: [scale.text(i)] }))
    out.ticks = values ? out.items.map(i => i.t) : Array.from({ length: scale.count + (scale.between ? 1 : 0) }, (_, i) => scale.between ? i / scale.count : i / Math.max(1, scale.count - 1))
    // Minor gridlines of a value axis: every minor unit from the minimum, a fifth of the major unit unless the file gives one.
    const fine = values && axis.minorGrid && scale.step ? (axis.minor > 0 && (scale.max - scale.min) / axis.minor < 1000 ? axis.minor : scale.step / 5) : 0
    out.minor = fine ? Array.from({ length: Math.floor((scale.max - scale.min) / fine + 1e-6) + 1 }, (_, i) => place(scale.at(scale.min + i * fine))) : []
    if (axis.hidden || axis.labels === 'none' || (isX && p.joined)) { out.items = []; return out }
    const line = axis.font.size * 1.6, widths = out.items.map(i => widthOf(ctx, axis.font, i.lines[0])), widest = Math.max(0, ...widths)
    if (vertical) {
      const every = axis.skip ?? Math.max(1, Math.ceil(line * 0.9 / (size / Math.max(1, out.items.length))))
      out.items = out.items.filter((_, i) => i % every === 0)
      out.extent = Math.min(widest, (area.r - area.l) * 0.4) + 6
      return out
    }
    const slot = size / Math.max(1, out.items.length)
    let every = axis.skip ?? scale.every ?? 1
    out.angle = axis.upright ? 90 : axis.rotation ?? 0
    if (!values && !out.angle && widest > slot * every - 4) {
      const folded = out.items.map(i => { ctx.font = cssFont(named(axis.font, i.lines[0])); return wrap(ctx, i.lines[0], slot * every - 2) }), whole = folded.every((f, i) => f.length <= 3 && (f.length === 1 || /[\s\u3000-\u9fff]/.test(out.items[i].lines[0])))
      if (whole && slot * every > axis.font.size * 2.6) out.items.forEach((item, i) => { item.lines = folded[i] })
      else if (axis.rotation === null && slot * every >= line * 0.8 && !scale.every && typeof scale.code !== 'undefined' && !/[ymd]/i.test(scale.code)) out.angle = widest > 60 || slot < line * 1.1 || scale.levels ? -90 : -45
      else every = Math.max(every, axis.skip ?? Math.ceil((axis.rotation === null ? widest + 6 : line) / slot))
    }
    if (values) every = Math.max(1, Math.ceil((widest + 4) / slot))
    else if (out.angle && !axis.skip) every = Math.max(every, Math.ceil(line * 0.8 / slot))
    out.items = out.items.filter((_, i) => i % every === 0)
    if (!values && every > 1 && scale.between) out.ticks = out.ticks.filter((_, i) => i % every === 0)
    const rad = Math.abs(out.angle) * Math.PI / 180, longest = Math.min(widest, (area.b - area.t) * 0.4 / Math.max(0.3, Math.sin(rad)))
    out.longest = longest
    out.extent = out.angle ? Math.sin(rad) * longest + Math.cos(rad) * line / 2 + 6 : Math.max(1, ...out.items.map(i => i.lines.length)) * line + 4
    return out
  }

  const titleRoom = axis => axis.title && !axis.hidden && !axis.title.overlay ? textSize(ctx, axis.title.text, (area.b - area.t) * 0.9)[1] + 4 : 0
  let plot = { ...area }, axes = [], table = null, shift = 0, scene = null
  for (let pass = 0; pass < 3; pass++) {
    measure(scene?.frame ?? plot)
    if (m.view) scene = scene3d(ctx, m.view, all, plot)
    const frame = scene?.frame ?? plot
    axes = all.flatMap(p => [addLevels(layoutAxis(p, p.x, frame), (p.swap ? area.r - area.l : area.b - area.t) * 0.4), layoutAxis(p, p.y, frame)])
    if (scene) axes.forEach(scene.settle)
    if (host) table = layoutDataTable(ctx, m, host, groups, loose ? area : plot, loose, inner ? m.size : [area.r - area.l, area.b - area.t])
    if (inner) break
    plot = { ...area }
    const room = { l: 0, r: 0, t: 0, b: 0, ...scene?.room(m) }
    for (const a of axes) {
      const side = a.vertical ? a.far ? 'r' : 'l' : a.far ? 't' : 'b', through = a.edge > 0.001 && a.edge < 0.999
      const length = (a.vertical ? area.r - area.l : area.b - area.t) * (a.vertical ? a.edge : a.edge)
      room[side] += (through ? Math.max(0, a.extent - length) : a.extent) + titleRoom(a.axis)
      // The last label of a horizontal value axis is centred on the end of the plot.
      if (!a.vertical && a.items.length && !a.angle && (!a.isX || a.scale.ticks)) room.r = Math.max(room.r, widthOf(ctx, a.axis.font, a.items.at(-1).lines[0]) / 2)
    }
    if (table) {
      if (!loose) { shift = Math.max(0, table.name - room.l); room.l += shift }
      room.b += table.height + (host.joined ? 0 : TABLE_GAP)
    }
    plot.l += room.l; plot.r -= room.r; plot.t += room.t + (room.t ? 0 : 4); plot.b -= room.b
    if (plot.r - plot.l < 10 || plot.b - plot.t < 10) return
  }

  const X = t => plot.l + t * (plot.r - plot.l), Y = t => plot.b - t * (plot.b - plot.t)
  const segment = (vertical, t, style) => { ctx.beginPath(); if (vertical) { ctx.moveTo(X(t), plot.t); ctx.lineTo(X(t), plot.b) } else { ctx.moveTo(plot.l, Y(t)); ctx.lineTo(plot.r, Y(t)) } stroke(ctx, style) }
  ctx.beginPath()
  ctx.rect(plot.l, plot.t, plot.r - plot.l, plot.b - plot.t)
  fillPath(ctx, m.plot.fill, [plot.l, plot.t, plot.r - plot.l, plot.b - plot.t])
  stroke(ctx, m.plot)
  const labels = []
  if (scene) {
    drawPlot3d(ctx, m, scene3d(ctx, m.view, all, plot), all, axes, labels)
    // Only the titles of the axes are left to draw.
    groups = []
    axes = axes.map(a => ({ ...a, items: [], minor: [], axis: { ...a.axis, line: null, grid: null } }))
  }
  for (const a of axes) for (const t of a.minor) segment(!a.vertical, t, a.axis.minorGrid)
  for (const a of axes) if (a.axis.grid) for (const t of a.ticks) segment(!a.vertical, t, a.axis.grid)

  const notes = []
  for (const g of groups) {
    const p = all.find(q => q.groups.includes(g))
    /** Canvas point for a place on the category axis (0..1) and a value. */
    const point = (t, v) => {
      if (p.x.reverse) t = 1 - t
      let u = p.ys.at(v)
      if (p.y.reverse) u = 1 - u
      u = Math.min(20, Math.max(-20, u))
      return p.swap ? [X(u), Y(t)] : [X(t), Y(u)]
    }
    ctx.save()
    ctx.beginPath()
    ctx.rect(plot.l - 6, plot.t - 6, plot.r - plot.l + 12, plot.b - plot.t + 12)
    ctx.clip()
    /** Error bars of series k; `across(i)` is the place of a point on the category axis. */
    const errors = (k, across) => drawErrorBars(ctx, g.errors[k], (e, i, v) => {
      if (e.x) return point(p.xs.at(v), g.series[k].values[i])
      const t = across(i)
      return t === null ? null : point(t, v)
    }, e => e.x ? p.xs : p.ys, e => e.x !== p.swap)
    /** Drop lines: from the highest value of each category to the category axis. */
    const drops = () => {
      const foot = axes.find(a => a.axis === p.x).at, tops = new Map()
      g.series.forEach((s, k) => s.values.forEach((v, i) => {
        const at = p.xs.slot(i), top = g.spans[k][i]?.[1]
        if (v !== null && at !== null && !(tops.get(at) >= top)) tops.set(at, top)
      }))
      ctx.beginPath()
      for (const [at, top] of tops) { const [x, y] = point(p.xs.at(at), top); ctx.moveTo(x, y); ctx.lineTo(...p.swap ? [X(foot), y] : [x, Y(foot)]) }
      stroke(ctx, g.drops)
    }
    if (g.drops && g.type !== 'areaChart') drops()
    if (g.type === 'barChart') drawBars(ctx, g, p, point, labels, errors)
    else if (g.type === 'areaChart') drawAreas(ctx, g, p, point, labels, errors, m.blanks)
    else if (p.scatter) drawPoints(ctx, g, p, point, labels, errors, Math.min(plot.r - plot.l, plot.b - plot.t))
    else drawSeriesLines(ctx, g, p, point, labels, errors, m.blanks)
    if (g.drops && g.type === 'areaChart') drops() // the areas would hide them
    for (const { t, points, lines } of p.curves.filter(c => c.g === g)) {
      const spots = points.map(([x, y]) => point(p.xs.at(x), y))
      ctx.beginPath()
      trace(ctx, spots, false)
      stroke(ctx, t)
      if (lines) notes.push([t, lines, spots.at(-1)])
    }
    ctx.restore()
  }

  for (const a of axes) {
    const { axis, vertical } = a
    if (axis.hidden) continue
    segment(vertical, a.at, axis)
    const out = a.at > 0.999 ? 1 : -1, reach = { out: [0, 4], in: [-4, 0], cross: [-4, 4], none: null }[axis.tick]
    if (reach) {
      ctx.beginPath()
      for (const t of a.ticks) {
        if (vertical) { ctx.moveTo(X(a.at) + reach[0] * out, Y(t)); ctx.lineTo(X(a.at) + reach[1] * out, Y(t)) } else { ctx.moveTo(X(t), Y(a.at) - reach[0] * out); ctx.lineTo(X(t), Y(a.at) - reach[1] * out) }
      }
      stroke(ctx, { ...axis, dash: null })
    }
    const line = axis.font.size * 1.6, dir = a.far ? 1 : -1, gap = a.levels ? 3 : 0
    if (a.levels) drawLevels(ctx, a, X, Y, { label, widthOf, stroke })
    for (const item of a.items) {
      if (vertical) label(ctx, axis.font, item.lines[0], X(a.edge) + dir * (7 + gap), Y(item.t), a.far ? 'left' : 'right')
      else if (a.angle) {
        let t = item.lines[0]
        while (t.length > 1 && widthOf(ctx, axis.font, t) > a.longest + 1) t = t.replace(/.…?$/u, '…').replace(/^…$/, '')
        label(ctx, axis.font, t, X(item.t), Y(a.edge) - dir * (7 + gap), (a.angle < 0) !== a.far ? 'right' : 'left', a.angle)
      } else item.lines.forEach((t, k) => label(ctx, axis.font, t, X(item.t), Y(a.edge) - dir * (5 + gap + (a.far ? item.lines.length - k - 0.5 : k + 0.5) * line)))
    }
    if (axis.title) {
      const [tw, th] = textSize(ctx, axis.title.text, (vertical ? plot.b - plot.t : plot.r - plot.l) * 0.9), at = axis.title.layout, angle = axis.title.rotation ?? (vertical ? axis.title.upright ? 0 : -90 : 0)
      const [bw, bh] = angle % 180 ? [th, tw + 2] : [tw + 2, th], box = inner ? m : null
      const x = vertical ? a.far ? X(1) + a.extent + 4 : X(0) - a.extent - bw - 4 - shift : (plot.l + plot.r - bw) / 2, y = vertical ? (plot.t + plot.b - bh) / 2 : a.far ? plot.t - a.extent - bh - 2 : plot.b + a.extent + 2 + (host?.joined ? table.height : 0)
      drawTitle(ctx, axis.title, at && box ? at.x * (area.r - area.l) + area.l : x, y, bw, bh, angle)
    }
  }
  if (table) {
    const under = axes.filter(a => !a.vertical && !a.far).map(a => Math.max(0, a.extent - a.edge * (plot.b - plot.t)) + titleRoom(a.axis))
    drawDataTable(ctx, m, loose ? table : { ...table, left: plot.l, right: plot.r }, plot.b + (host.joined ? 0 : Math.max(0, ...under) + TABLE_GAP))
  }
  drawLabels(ctx, m, labels)
  for (const note of notes) drawTrendLabel(ctx, ...note, ...m.size)
}

const labelOf = (s, i) => s.labels?.items?.has(i) ? s.labels.items.get(i) : s.labels

function drawBars(ctx, g, p, point, labels, errors) {
  const stacked = /stacked/i.test(g.grouping), n = stacked ? 1 : g.series.length, overlap = Math.min(0.999, g.overlap), slot = 1 / p.xs.count
  const width = slot / (n - (n - 1) * overlap + g.gap), base = p.ys.min > 0 ? p.ys.min : p.ys.max < 0 ? p.ys.max : 0
  const start = (k, at) => at * slot + width * g.gap / 2 + (stacked ? 0 : k * width * (1 - overlap))
  // Series lines: from the end of each part of a stack to the same part of the next stack.
  if (g.links && stacked) {
    ctx.beginPath()
    for (const spans of g.spans) {
      const ends = spans.map((span, i) => [p.xs.slot(i), span?.[1]]).filter(([at]) => at !== null).sort((a, b) => a[0] - b[0])
      ends.slice(1).forEach(([at, v], i) => {
        const [before, u] = ends[i]
        if (u !== undefined && v !== undefined) { ctx.moveTo(...point(start(0, before) + width, u)); ctx.lineTo(...point(start(0, at), v)) }
      })
    }
    stroke(ctx, g.links)
  }
  g.series.forEach((s, k) => g.spans[k].forEach((span, i) => {
    const at = p.xs.slot(i)
    if (!span || at === null) return
    const from = start(k, at)
    const [x1, y1] = point(from, stacked ? span[0] : base), [x2, y2] = point(from + width, span[1]), style = s.color(i)
    ctx.beginPath()
    const box = [Math.min(x1, x2), Math.min(y1, y2), Math.abs(x2 - x1), Math.abs(y2 - y1)]
    ctx.rect(...box)
    fillPath(ctx, style.fill, box)
    stroke(ctx, style)
    const l = labelOf(s, i), text = labelText(l, s, i)
    if (!text) return
    const where = l.position ?? (stacked ? 'ctr' : 'outEnd'), sign = (p.swap ? x2 < x1 : y2 > y1) ? -1 : 1, half = l.font.size * 0.9
    if (p.swap) {
      const y = (y1 + y2) / 2
      if (where === 'ctr') labels.push([l, text, (x1 + x2) / 2, y])
      else if (where === 'inBase') labels.push([l, text, x1 + 4 * sign, y, sign > 0 ? 'left' : 'right'])
      else labels.push([l, text, x2 + (where === 'inEnd' ? -4 : 4) * sign, y, (where === 'inEnd') === sign > 0 ? 'right' : 'left'])
    } else labels.push([l, text, (x1 + x2) / 2, where === 'ctr' ? (y1 + y2) / 2 : where === 'inBase' ? y1 - half * sign : y2 + (where === 'inEnd' ? half : -half) * sign])
  }))
  g.series.forEach((s, k) => errors(k, i => p.xs.slot(i) === null ? null : start(k, p.xs.slot(i)) + width / 2))
}

const middle = p => i => p.xs.slot(i) === null ? null : p.xs.at(p.xs.slot(i))

function drawAreas(ctx, g, p, point, labels, errors, blanks) {
  const base = p.ys.min > 0 ? p.ys.min : 0, stacked = /stacked/i.test(g.grouping)
  g.series.forEach((s, k) => {
    const spots = g.spans[k].map((span, i) => [p.xs.slot(i), span ?? [base, base], s.values[i] === null]).filter(([at]) => at !== null).sort((a, b) => a[0] - b[0])
    // As in Excel for Mac, an area ends at a gap, but not in a stack.
    const runs = [[]]
    for (const spot of spots) if (spot[2] && blanks === 'gap' && !stacked) runs.push([]); else runs.at(-1).push(spot)
    for (const run of runs) {
      if (!run.length) continue
      ctx.beginPath()
      const over = run.map(([at, span]) => point(p.xs.at(at), span[1])), under = run.reverse().map(([at, span]) => point(p.xs.at(at), stacked ? span[0] : base))
      trace(ctx, over, false)
      trace(ctx, under, false, false)
      ctx.closePath()
      fillPath(ctx, s.fill, bounds([...over, ...under]))
      stroke(ctx, s)
    }
    s.values.forEach((v, i) => {
      const l = labelOf(s, i), text = labelText(l, s, i), at = p.xs.slot(i)
      if (text && v !== null && at !== null) labels.push([l, text, ...point(p.xs.at(at), (g.spans[k][i][1] + (stacked ? g.spans[k][i][0] : base)) / 2)])
    })
  })
  g.series.forEach((s, k) => errors(k, middle(p)))
}

const beside = (l, text, [x, y], gap) => {
  const half = l.font.size * 0.9, where = l.position ?? 'r'
  return where === 't' ? [l, text, x, y - half - gap] : where === 'b' ? [l, text, x, y + half + gap] : where === 'ctr' ? [l, text, x, y] : where === 'l' ? [l, text, x - gap - 4, y, 'right'] : [l, text, x + gap + 4, y, 'left']
}

/** Draws one line with its markers and labels. `spots`: [canvas point or null, index]. */
function drawLine(ctx, s, spots, labels, span) {
  const runs = [[]]
  for (const [at] of spots) if (at) runs.at(-1).push(at); else if (!span && runs.at(-1).length) runs.push([])
  ctx.lineJoin = 'round'
  // Points can have a line of their own, so such lines go piece by piece.
  if (s.points.size && !s.smooth) {
    let last = null
    for (const [at, i] of spots) {
      if (at && last) { ctx.beginPath(); trace(ctx, [last, at], false); stroke(ctx, s.points.get(i) ?? s) }
      if (at || !span) last = at
    }
  } else { ctx.beginPath(); for (const run of runs) trace(ctx, run, s.smooth); stroke(ctx, s) }
  for (const [at, i] of spots) {
    if (!at) continue
    const marker = s.points.get(i)?.marker || s.marker
    drawMarker(ctx, marker, ...at)
    const l = labelOf(s, i), text = labelText(l, s, i)
    if (text) labels.push(beside(l, text, at, marker.symbol === 'none' ? 0 : marker.size / 2))
  }
}

function drawSeriesLines(ctx, g, p, point, labels, errors, blanks) {
  const tops = g.series.map((s, k) => g.spans[k].map((span, i) => {
    const at = p.xs.slot(i)
    return at === null || (s.values[i] === null && blanks !== 'zero') ? null : point(p.xs.at(at), span?.[1] ?? 0)
  }))
  if (g.high) {
    const count = Math.max(0, ...tops.map(t => t.length))
    for (let i = 0; i < count; i++) {
      const spots = tops.map(t => t[i]).filter(Boolean).sort((a, b) => a[1] - b[1])
      if (spots.length > 1) { ctx.beginPath(); trace(ctx, [spots[0], spots.at(-1)], false); stroke(ctx, g.high) }
    }
  }
  if (g.bars && tops.length > 1) {
    const width = Math.abs(point(1 / p.xs.count, 0)[0] - point(0, 0)[0]) / 2.5
    tops[0].forEach((a, i) => {
      const b = tops.at(-1)[i]
      if (!a || !b) return
      const style = g.bars[b[1] <= a[1] ? 0 : 1]
      ctx.beginPath()
      const box = [a[0] - width / 2, Math.min(a[1], b[1]), width, Math.abs(a[1] - b[1])]
      ctx.rect(...box)
      fillPath(ctx, style.fill, box)
      stroke(ctx, style)
    })
  }
  g.series.forEach((s, k) => {
    const spots = tops[k].map((at, i) => [at, i])
    if (p.x.kind === 'dateAx') spots.sort((a, b) => (p.xs.slot(a[1]) ?? 0) - (p.xs.slot(b[1]) ?? 0))
    errors(k, middle(p))
    drawLine(ctx, s, spots, labels, blanks === 'span')
  })
}

/** x of a scatter point: its position when the file has no usable x values. */
const xValue = (s, i) => !s.cats || s.cats.values.every(v => typeof v !== 'number') ? i + 1 : typeof s.cats.values[i] === 'number' ? s.cats.values[i] : null

function drawPoints(ctx, g, p, point, labels, errors, size) {
  const biggest = Math.sqrt(g.series.flatMap(s => s.sizes ?? []).reduce((most, v) => Math.max(most, Math.abs(+v) || 0), 1e-9))
  for (const [k, s] of g.series.entries()) {
    errors(k, i => xValue(s, i) === null ? null : p.xs.at(xValue(s, i)))
    const spots = s.values.map((v, i) => { const x = xValue(s, i); return [v === null || x === null ? null : point(p.xs.at(x), v), i] })
    if (g.type !== 'bubbleChart') {
      drawLine(ctx, s, spots, labels, false)
      continue
    }
    for (const [at, i] of spots) {
      const radius = Math.sqrt(Math.max(0, +s.sizes?.[i] || 0)) / biggest * size / 8 * Math.sqrt(g.bubble), style = s.color(i)
      if (!at || !radius) continue
      ctx.beginPath()
      ctx.arc(...at, radius, 0, 2 * Math.PI)
      fillPath(ctx, style.fill, [at[0] - radius, at[1] - radius, 2 * radius, 2 * radius], 'ellipse')
      stroke(ctx, style)
      const l = labelOf(s, i), text = labelText(l, s, i)
      if (text) labels.push(beside(l, text, at, radius))
    }
  }
}

function drawPie(ctx, m, g, area) {
  const cx = (area.l + area.r) / 2, cy = (area.t + area.b) / 2, series = g.series.filter(s => s.values.some(v => v > 0)), rings = g.hole ? series : series.slice(0, 1)
  const outside = rings.some(s => s.values.some((_, i) => { const l = labelOf(s, i); return labelText(l, s, i, 0) && (l.position === 'outEnd') }))
  const most = Math.max(0, ...rings.flatMap(s => [s.explosion, ...[...s.points.values()].map(p => p.explosion ?? 0)])) / 100
  const radius = g.radius ?? Math.max(1, (Math.min(area.r - area.l, area.b - area.t) / 2 - (outside ? 24 : 2)) / (1 + most)), labels = g.labels ?? []
  rings.forEach((s, k) => {
    const sum = s.values.reduce((a, v) => a + Math.max(0, v ?? 0), 0), whole = g.whole ?? wholeShares(s.values), thick = radius * (1 - g.hole) / rings.length, inner = g.hole ? radius * g.hole + k * thick : 0, outer = g.hole ? inner + thick : radius
    let angle = (g.start - 90) * Math.PI / 180
    s.values.forEach((v, i) => {
      if (!(v > 0)) return
      const turn = v / sum * 2 * Math.PI, middle = angle + turn / 2, style = s.color(i), off = (s.points.get(i)?.explosion ?? s.explosion) / 100 * radius, x = cx + Math.cos(middle) * off, y = cy + Math.sin(middle) * off
      ctx.beginPath()
      if (inner) ctx.arc(x, y, inner, angle + turn, angle, true); else ctx.moveTo(x, y)
      ctx.arc(x, y, outer, angle, angle + turn)
      ctx.closePath()
      const edge = [inner, outer].flatMap(r => Array.from({ length: 33 }, (_, j) => [x + Math.cos(angle + turn * j / 32) * r, y + Math.sin(angle + turn * j / 32) * r]))
      fillPath(ctx, style.fill, bounds(edge), 'circle')
      stroke(ctx, style)
      angle += turn
      const l = labelOf(s, i), text = labelText(l, s, i, v / (g.total ?? sum), whole[i])
      if (!text) return
      const widest = Math.max(...text.split('\n').map(t => widthOf(ctx, l.font, t))), fits = turn * outer * 0.65 > widest
      const beyond = !g.hole && (l.position === 'outEnd' || ((l.position ?? 'bestFit') === 'bestFit' && !fits)), at = g.hole ? (inner + outer) / 2 : beyond ? outer + 12 : l.position === 'inEnd' ? outer * 0.8 : outer * 0.6
      labels.push([l, text, x + Math.cos(middle) * at, y + Math.sin(middle) * at, beyond && Math.abs(Math.cos(middle)) > 0.3 ? Math.cos(middle) > 0 ? 'left' : 'right' : 'center'])
    })
  })
  if (!g.labels) drawLabels(ctx, m, labels)
}

function drawRadar(ctx, m, groups, area) {
  const series = groups.flatMap(g => g.series), count = Math.max(3, ...series.map(s => s.values.length)), axes = groups[0].axes.map(id => m.axes.get(id)), axis = axes.find(a => a?.kind === 'valAx') ?? { font: m.font, units: 1 }, names = axes.find(a => a && a !== axis)
  const cx = (area.l + area.r) / 2, cy = (area.t + area.b) / 2 + 5, radius = Math.max(5, Math.min(area.r - area.l, area.b - area.t) / 2 - 24), values = series.flatMap(s => s.values.filter(v => v !== null))
  const scale = valueScale(axis, values.reduce((a, b) => Math.min(a, b), 0), values.reduce((a, b) => Math.max(a, b), -Infinity), radius)
  const at = (i, t) => { const a = i / count * 2 * Math.PI - Math.PI / 2; return [cx + Math.cos(a) * t * radius, cy + Math.sin(a) * t * radius] }
  const ring = points => { ctx.beginPath(); trace(ctx, points, false); ctx.closePath() }
  const grid = axis.grid ?? { line: '#868686', lineWidth: 1 }
  for (const v of scale.ticks) { ring(Array.from({ length: count }, (_, i) => at(i, scale.at(v)))); stroke(ctx, grid) }
  if (!axis.hidden) for (let i = 0; i < count; i++) { ctx.beginPath(); trace(ctx, [[cx, cy], at(i, 1)], false); stroke(ctx, axis.line ? axis : { line: null }) }
  const labels = []
  for (const g of groups) for (const s of g.series) {
    const points = Array.from({ length: count }, (_, i) => at(i, scale.at(s.values[i] ?? 0)))
    ring(points)
    if (g.filled) fillPath(ctx, s.fill, bounds(points), 'circle'); else stroke(ctx, s)
    points.forEach((q, i) => { if (!g.filled) drawMarker(ctx, s.marker, ...q); const l = labelOf(s, i), text = labelText(l, s, i); if (text) labels.push(beside(l, text, q, 3)) })
  }
  if (!axis.hidden && axis.labels !== 'none') for (const v of scale.ticks) label(ctx, axis.font, formatValue(v / axis.units, axis.code ?? series[0].codes[0] ?? 'General'), cx - 5, at(0, scale.at(v))[1], 'right')
  const cats = series.find(s => s.cats)?.cats.text
  if (!names?.hidden) for (let i = 0; i < count; i++) {
    const [x, y] = at(i, 1 + 12 / radius), side = Math.cos(i / count * 2 * Math.PI - Math.PI / 2)
    label(ctx, names?.font ?? m.font, cats?.[i] ?? String(i + 1), x, y, Math.abs(side) < 0.1 ? 'center' : side > 0 ? 'left' : 'right')
  }
  drawLabels(ctx, m, labels)
}

export { drawLabels, drawPie, labelOf, labelText, wholeShares } // for of-pie.js
