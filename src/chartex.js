import { drawTitle, label, textFont, textSize, valueScale, widthOf } from './chart.js'
import { seriesColor, shapeColor } from './color.js'
import { baseFont, readFill, readFont, readLine, readText, stroke } from './drawing.js'
import { shapeLineHeight } from './fonts.js'
import { formatValue } from './format.js'
import { isOn, kid, kids, number } from './xml.js'

// The chart kinds of Excel 2016 and later ([MS-ODRAWXML] 2.24): a part of its own kind, without cached values and with
// most of its look in a style part next to it. Distances were measured in pictures of Excel.

// ---- Reading ----

const KINDS = ['waterfall', 'clusteredColumn', 'paretoLine', 'funnel', 'treemap', 'sunburst', 'boxWhisker']
const MAX_POINTS = 100000, MAX_LEVELS = 20, MAX_BINS = 1000, MAX_VALUE = 1e300 // so that sums stay finite
const MAX_CELLS = 2e6 // of all series together, which may show the same cells
const MARGIN = 9.5
const sum = values => values.reduce((a, b) => a + b, 0)
const least = values => values.reduce((a, b) => Math.min(a, b), Infinity), most = values => values.reduce((a, b) => Math.max(a, b), -Infinity)

/** All formulas of a chart, so that the cells they name can be read. */
export const chartExFormulas = node => node.kids.flatMap(k => k.name === 'f' ? [k.text] : chartExFormulas(k))

/** Levels of a dimension, outermost first: [{ values, codes }]. */
function readDim(node, lookup) {
  const cached = kids(node, 'lvl').filter(l => kid(l, 'pt')).slice(0, MAX_LEVELS)
  if (cached.length) {
    return cached.map(l => {
      const count = Math.min(MAX_POINTS, number(l.attrs.ptCount, 0)), values = Array(Math.max(0, Math.trunc(count))).fill(null)
      for (const p of kids(l, 'pt')) if (number(p.attrs.idx, -1) in values) values[+p.attrs.idx] = node.name === 'numDim' ? number(p.text.trim() || undefined, null) : p.text
      return { values, codes: Array(values.length).fill(l.attrs.formatCode ?? 'General') }
    }).reverse()
  }
  const f = kid(node, 'f'), cells = lookup(f?.text ?? '')
  if (!cells) return []
  const { values, codes, cols: width } = cells, rowwise = f.attrs.dir === 'row', count = rowwise ? Math.ceil(values.length / width) : width
  const pick = (list, j) => rowwise ? list.slice(j * width, (j + 1) * width) : list.filter((_, i) => i % width === j)
  return Array.from({ length: Math.min(MAX_LEVELS, count) }, (_, j) => ({ values: pick(values, j), codes: pick(codes, j) }))
}

/** Text of a <cx:tx> that is not rich, or null. */
function plainText(tx, lookup) {
  const data = kid(tx, 'txData')
  return data ? kid(data, 'v')?.text ?? lookup(kid(data, 'f')?.text ?? '')?.values.join(' ') ?? '' : null
}

/** What the style and colour parts say, or Excel's defaults: fonts, fills and lines for the elements of a chart. */
function readLook(style, palette, theme, root) {
  const grey = shapeColor({ kids: [{ name: 'schemeClr', attrs: { val: 'tx1' }, kids: [{ name: 'lumMod', attrs: { val: 65000 } }, { name: 'lumOff', attrs: { val: 35000 } }] }] }, theme.colors) ?? '#595959'
  const entries = (palette?.kids ?? []).filter(k => k.name.endsWith('Clr')), variations = kids(palette, 'variation')
  return {
    font(name, node, color = grey) {
      const own = kid(style, name), base = baseFont(theme, 'mn', name === 'title' ? 14 : 9, shapeColor(kid(own, 'fontRef'), theme.colors) ?? color)
      return textFont(node, theme, textFont(root, theme, readFont(kid(own, 'defRPr'), theme, base)))
    },
    /** `color` stands for the placeholder colour of a style. */
    paint(name, spPr, color, line = null, width = 1) {
      const own = kid(kid(style, name), 'spPr'), filled = { ...theme, colors: Object.assign([...theme.colors], { [-1]: color?.slice(1, 7) }) } // where shapeColor finds names it does not know, such as phClr
      const styled = own ? readLine(kid(own, 'ln'), filled) : { line, lineWidth: width }, ln = kid(spPr, 'ln')
      return { fill: readFill(spPr, theme, own ? readFill(own, filled) : color), ...(ln ? readLine(ln, theme, styled.line, styled.lineWidth) : styled), ownLine: !!ln }
    },
    color(i) {
      // ponytail: the shades of the monochromatic palettes (withinLinear) are drawn as one colour
      const entry = entries[i % entries.length], change = variations[Math.floor(i / entries.length) % variations.length]
      return (entry && shapeColor({ kids: [{ ...entry, kids: [...entry.kids, ...change?.kids ?? []] }] }, theme.colors)) ?? seriesColor(i, theme.colors, 0)
    }
  }
}

const UNITS = { hundreds: 100, thousands: 1e3, tenThousands: 1e4, hundredThousands: 1e5, millions: 1e6, tenMillions: 1e7, hundredMillions: 1e8, billions: 1e9, trillions: 1e12 }

/** Whether a text of the part is marked as Japanese; unlike older charts, these do not say the language of the chart itself. */
function isJapanese(root) {
  for (const nodes = [root]; nodes.length;) {
    const node = nodes.pop()
    if (node.attrs.lang) return /^ja/i.test(node.attrs.lang)
    for (const k of node.kids) nodes.push(k)
  }
  return false
}

/** Model of a chartEx part, or null. `parts`: { chart, style, colors }, the last two may be missing. */
export function readChartEx({ chart: root, style, colors }, theme, lookup, warn) {
  const chart = kid(root, 'chart'), plot = kid(chart, 'plotArea'), look = readLook(style, colors, theme, root)
  const data = new Map(kids(kid(root, 'chartData'), 'data').map(d => [d.attrs.id, d])), all = kids(kid(plot, 'plotAreaRegion'), 'series')
  const code = node => { const f = kid(node, 'numFmt')?.attrs; return f && !isOn(f.sourceLinked) ? f.formatCode : undefined }
  /** Excel keeps the font of a title in the first run of its <cx:txPr>. */
  const title = (node, name, bare) => {
    const run = kid(kid(kid(kid(node, 'txPr'), 'p'), 'r'), 'rPr'), base = readFont(run, theme, look.font(name, node)), rich = kid(kid(node, 'tx'), 'rich'), text = rich ? readText(rich, theme, base, 'center') : null
    const plain = plainText(kid(node, 'tx'), lookup) ?? bare
    return node && { text: text ?? [{ align: 'center', runs: [{ text: plain, font: { ...base, name: /[^\0-\u024f]/.test(plain) ? base.ea : base.latin } }] }], overlay: isOn(node.attrs.overlay), pos: node.attrs.pos ?? 't', align: node.attrs.align ?? 'ctr' }
  }
  const readSeries = (node, i) => {
    const kind = node.attrs.layoutId, index = number(node.attrs.formatIdx, i), tree = kind === 'treemap' || kind === 'sunburst', source = data.get(kid(node, 'dataId')?.attrs.val)
    const cats = kids(source, 'strDim').find(d => d.attrs.type === 'cat'), nums = readDim(kids(source, 'numDim').find(d => ['val', 'size'].includes(d.attrs.type)), lookup).at(-1) ?? { values: [], codes: [] }
    const props = kid(node, 'layoutPr'), shapes = new Map(kids(node, 'dataPt').map(p => [number(p.attrs.idx, -1), kid(p, 'spPr')])), spPr = kid(node, 'spPr')
    const paint = (own, color) => look.paint(kind === 'paretoLine' ? 'dataPointLine' : 'dataPoint', own, color, tree ? shapeColor({ kids: [{ name: 'schemeClr', attrs: { val: 'lt1' }, kids: [] }] }, theme.colors) : kind === 'paretoLine' ? color : null, kind === 'paretoLine' ? 3 : 2)
    const labels = kid(node, 'dataLabels'), one = (n, base) => {
      const show = kid(n, 'visibility')?.attrs, plain = look.font('dataLabel', null, tree ? '#ffffff' : undefined), font = kid(n, 'txPr') || !base.font ? look.font('dataLabel', n, tree ? '#ffffff' : undefined) : base.font
      return {
        show: show ? ['seriesName', 'categoryName', 'value'].map(k => isOn(show[k])) : base.show, separator: kid(n, 'separator')?.text ?? base.separator, pos: n.attrs.pos ?? base.pos, code: code(n) ?? base.code, font, auto: font.color === plain.color
      }
    }
    const main = labels && one(labels, { show: [false, false, true], separator: ', ' }), hidden = new Set(kids(labels, 'dataLabelHidden').map(l => number(l.attrs.idx, -1))), items = new Map(kids(labels, 'dataLabel').map(l => [number(l.attrs.idx, -1), one(l, main)]))
    const name = plainText(kid(node, 'tx'), lookup), visible = kid(props, 'visibility')?.attrs ?? {}, binning = kid(props, 'binning')
    const values = nums.values.slice(0, MAX_POINTS).map(v => typeof v === 'number' && Math.abs(v) < MAX_VALUE ? v : null)
    return {
      kind, index, name: name || `系列${i + 1}`, values, code: nums.codes.find((_, k) => values[k] !== null) ?? 'General', levels: cats ? readDim(cats, lookup).map(l => l.values.map((v, k) => v === null ? '' : typeof v === 'number' ? formatValue(v, l.codes[k]) : String(v))) : [],
      /** `path`: the index of a point, or those of a node of a tree and its parents, whose formats it takes over. */
      style(path, color = look.color(index)) {
        const own = [path].flat().map(k => shapes.get(k)).findLast(Boolean), base = paint(spPr, color)
        return own ? paint(own, base.fill ?? color) : base
      },
      label(k, category, value, format = this.code) {
        const l = hidden.has(k) ? null : items.get(k) ?? main
        return l && { ...l, text: [l.show[0] && this.name, l.show[1] && category, l.show[2] && formatValue(value, l.code ?? format)].filter(t => typeof t === 'string' && t).join(l.separator) }
      },
      totals: new Set(kids(kid(props, 'subtotals'), 'idx').map(x => number(x.attrs.val, -1))), connected: isOn(visible.connectorLines ?? '1'), parents: kid(props, 'parentLabelLayout')?.attrs.val ?? 'none',
      grouped: !!kid(props, 'aggregation') || (!binning && !!cats), binning: { size: number(kid(binning, 'binSize')?.attrs.val ?? kid(binning, 'binSize')?.text, 0), count: number(kid(binning, 'binCount')?.attrs.val ?? kid(binning, 'binCount')?.text, 0), under: binning?.attrs.underflow, over: binning?.attrs.overflow, left: binning?.attrs.intervalClosed === 'l' },
      inclusive: kid(props, 'statistics')?.attrs.quartileMethod === 'inclusive', mean: isOn(visible.meanMarker ?? '1'), meanLine: isOn(visible.meanLine), inner: isOn(visible.nonoutliers), outer: isOn(visible.outliers ?? '1'),
      owner: number(node.attrs.ownerIdx), axes: kids(node, 'axisId').map(a => a.attrs.val ?? a.text.trim()), number: i
    }
  }
  let left = MAX_CELLS
  const series = all.flatMap((node, i) => {
    if (isOn(node.attrs.hidden) || isOn(all[number(node.attrs.ownerIdx)]?.attrs.hidden)) return []
    if (KINDS.includes(node.attrs.layoutId)) {
      if (left < 0) return []
      const s = readSeries(node, i)
      left -= s.values.length * (1 + s.levels.length)
      return [s]
    }
    warn(node.attrs.layoutId === 'regionMap' ? 'a map chart is not drawn' : `chart type not supported: ${node.attrs.layoutId}`)
    return []
  })
  if (!series.length) return null
  const axes = kids(plot, 'axis').map(node => {
    const scale = kid(node, 'valScaling') ?? kid(node, 'catScaling'), category = scale?.name !== 'valScaling', unit = kid(node, 'units')?.attrs.unit, grid = kid(node, 'majorGridlines')
    return {
      id: node.attrs.id, category, hidden: isOn(node.attrs.hidden), gap: Math.min(100, Math.max(0, number(scale?.attrs.gapWidth, 0.5))), min: number(scale?.attrs.min), max: number(scale?.attrs.max), major: number(scale?.attrs.majorUnit),
      labels: !!kid(node, 'tickLabels'), tick: kid(node, 'majorTickMarks')?.attrs.type ?? 'none', grid: grid && look.paint('gridlineMajor', kid(grid, 'spPr'), null, '#d9d9d9'), code: code(node) ?? (unit === 'percentage' ? '0%' : undefined), units: UNITS[unit] ?? 1,
      font: look.font(category ? 'categoryAxis' : 'valueAxis', node), ...look.paint('categoryAxis', kid(node, 'spPr'), null, '#d9d9d9'), title: title(kid(node, 'title'), 'axisTitle', '軸ラベル')
    }
  })
  const legend = kid(chart, 'legend')
  return {
    draw: drawChartEx, series, axes, font: look.font('categoryAxis'), title: title(kid(chart, 'title'), 'title', 'グラフ タイトル'), color: look.color,
    legend: legend && { pos: legend.attrs.pos ?? 'r', align: legend.attrs.align ?? 'ctr', overlay: isOn(legend.attrs.overlay), font: look.font('legend', legend) }, japanese: isJapanese(root),
    area: look.paint('chartArea', kid(root, 'spPr'), '#ffffff', '#d9d9d9'), plot: look.paint('plotArea', kid(kid(plot, 'plotAreaRegion'), 'plotSurface') && kid(kid(kid(plot, 'plotAreaRegion'), 'plotSurface'), 'spPr'), null),
    connector: look.paint('seriesLine', null, null, '#d9d9d9'), banner: look.paint('axisTitle', null, '#a6a6a6')
  }
}

// ---- Data ----

/** Bins of a histogram: [{ name, value }]. */
export function histogram(values, { size, count, under, over, left }, show) {
  const data = values.filter(v => v !== null), low = least(data), high = most(data), n = data.length
  if (!n) return []
  const mean = sum(data) / n, spread = Math.sqrt(sum(data.map(v => (v - mean) ** 2)) / Math.max(1, n - 1))
  under = under === 'auto' ? mean - 3 * spread : number(under)
  over = over === 'auto' ? mean + 3 * spread : number(over)
  const from = under ?? low, to = Math.max(from, over ?? high), range = to - from
  // Scott's rule; Excel rounds the width it finds to two digits.
  let step = size > 0 ? size : count > 0 ? range / Math.max(1, count - (under !== undefined) - (over !== undefined)) : +(3.5 * spread / Math.cbrt(n)).toPrecision(2)
  if (!(step > 0) || !Number.isFinite(step)) step = range || 1
  if (range / step > MAX_BINS) step = range / MAX_BINS
  const bins = Math.max(1, Math.ceil(range / step - 1e-9)), counts = Array(bins).fill(0), digits = Math.min(12, Math.max(2, 2 - Math.floor(Math.log10(step))))
  let below = 0, above = 0
  for (const v of data) {
    if (under !== undefined && (left ? v < under : v <= under)) below++
    else if (over !== undefined && (left ? v >= over : v > over)) above++
    else counts[Math.min(bins - 1, Math.max(0, left ? Math.floor((v - from) / step + 1e-9) : Math.ceil((v - from) / step - 1e-9) - 1))]++
  }
  const text = v => show(+v.toFixed(digits)), edge = i => text(over === undefined ? from + i * step : Math.min(over, from + i * step))
  const out = counts.map((value, i) => ({ value, name: `${left || (!i && under === undefined) ? '[' : '('}${edge(i)}, ${edge(i + 1)}${!left || (i === bins - 1 && over === undefined) ? ']' : ')'}` }))
  if (under !== undefined) out.unshift({ value: below, name: `${left ? '<' : '≤'} ${text(under)}` })
  if (over !== undefined) out.push({ value: above, name: `${left ? '≥' : '>'} ${text(over)}` })
  return out
}

/** Quartiles, mean, whiskers and outliers of one box, or null. */
export function boxStats(values, inclusive) {
  const v = values.filter(x => x !== null).sort((a, b) => a - b), n = v.length
  if (!n) return null
  const quartile = p => { const at = Math.min(n - 1, Math.max(0, inclusive ? (n - 1) * p : (n + 1) * p - 1)), i = Math.floor(at); return v[i] + (at - i) * ((v[i + 1] ?? v[i]) - v[i]) }
  const q1 = quartile(0.25), q3 = quartile(0.75), reach = 1.5 * (q3 - q1), inside = v.filter(x => x >= q1 - reach && x <= q3 + reach)
  return { q1, median: quartile(0.5), q3, mean: sum(v) / n, low: Math.min(q1, inside[0] ?? q1), high: Math.max(q3, inside.at(-1) ?? q3), inside, outliers: v.filter(x => x < q1 - reach || x > q3 + reach) }
}

/** Tree of a treemap or sunburst. Blank cells before a name repeat the row above, those after it end the branch early. */
export function hierarchy({ levels, values }) {
  const root = { kids: [], path: [], value: 0, depth: 0 }
  let path = [], index = 0
  values.forEach((value, i) => {
    const row = levels.map(l => l[i] ?? ''), last = row.findLastIndex(t => t !== '')
    row.length = Math.max(0, last) + 1
    const first = row.findIndex(t => t !== '')
    row.forEach((t, j) => { if (t === '' && j < first && path[j] !== undefined) row[j] = path[j] })
    path = row
    if (!(value > 0)) return
    let node = root
    node.value += value
    row.forEach((name, j) => {
      const same = node.kids.at(-1), leaf = j === row.length - 1
      const next = same && !leaf && same.kids.length && same.name === name ? same : { name: name ?? '', kids: [], value: 0, index, path: [...node.path, index], top: j ? node.top : root.kids.length, depth: j + 1 }
      if (next !== same) { node.kids.push(next); index++ }
      next.value += value
      node = next
    })
  })
  return root
}
const bySize = nodes => [...nodes].sort((a, b) => b.value - a.value)

/** Squarified treemap: rows of nodes along the shorter side, each as square as possible. Calls place(node, x, y, w, h). */
export function squarify(nodes, x, y, w, h, place) {
  const list = bySize(nodes)
  let left = sum(list.map(n => n.value))
  for (let i = 0; i < list.length;) {
    const side = Math.min(w, h), area = left > 0 ? w * h / left : 0
    let total = 0, count = 0, worst = Infinity
    while (i + count < list.length) {
      const next = total + list[i + count].value, deep = next * area / (side || 1), ratio = v => { const long = v * area / (deep || 1); return Math.max(long / deep, deep / long) }
      const now = Math.max(ratio(list[i].value), ratio(list[i + count].value))
      if (count && !(now <= worst)) break
      worst = now; total = next; count++
    }
    const deep = side ? total * area / side : 0
    let at = 0
    for (const n of list.slice(i, i + count)) {
      const long = total ? n.value / total * side : 0
      if (w >= h) place(n, x, y + at, deep, long); else place(n, x + at, y, long, deep)
      at += long
    }
    if (w >= h) { x += deep; w = Math.max(0, w - deep) } else { y += deep; h = Math.max(0, h - deep) }
    left -= total
    i += count
  }
}

// ---- Drawing ----

const fill = (ctx, style) => { if (style.fill) { ctx.fillStyle = style.fill; ctx.fill() } }
const lineOf = font => shapeLineHeight({ ...font, name: font.latin })
const darker = hex => '#' + [1, 3, 5].map(i => Math.round(parseInt(hex.slice(i, i + 2), 16) * 0.8).toString(16).padStart(2, '0')).join('')

const luminance = hex => sum([1, 3, 5].map((i, k) => { const c = parseInt(hex.slice(i, i + 2), 16) / 255; return (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4) * [0.2126, 0.7152, 0.0722][k] })) + 0.05
/** Font of a label on top of `color`. Excel makes it white where that is easier to read, unless the file gives a colour. */
const onto = ({ font, auto }, color) => auto && color && 1.05 / luminance(color) > luminance(color) / luminance(font.color) ? { ...font, color: '#ffffff' } : font

/** Latin text keeps its font next to an ellipsis or a sign of comparison. */
const suited = (font, text) => /[^\0-\u024f\u2026\u2264\u2265]/.test(text) ? font : { ...font, ea: font.latin }
const write = (ctx, font, text, ...place) => label(ctx, suited(font, text), text, ...place)
const measure = (ctx, font, text) => widthOf(ctx, suited(font, text), text)

/** Text cut to a width with an ellipsis; '' when not even one letter is left. */
function fit(ctx, font, text, width) {
  if (!(width > 0)) return ''
  if (text.length > 300) text = text.slice(0, 300)
  if (measure(ctx, font, text) <= width) return text
  const chars = [...text]
  let [low, high] = [0, chars.length - 1] // the most letters with room for them
  while (low < high) { const n = Math.ceil((low + high) / 2); if (measure(ctx, font, chars.slice(0, n).join('') + '…') <= width) low = n; else high = n - 1 }
  return low ? chars.slice(0, low).join('').trimEnd() + '…' : ''
}

function drawChartEx(ctx, m, w, h) {
  ctx.save()
  ctx.beginPath()
  ctx.rect(0, 0, w, h)
  fill(ctx, m.area)
  stroke(ctx, m.area)
  ctx.clip()
  const area = { l: MARGIN, t: MARGIN, r: w - MARGIN, b: h - MARGIN }
  if (m.title) {
    const [tw, th] = textSize(ctx, m.title.text, w * 0.8), { align, pos } = m.title
    // ponytail: titles at the left and right side go to the top
    drawTitle(ctx, m.title, align === 'min' ? area.l : align === 'max' ? area.r - tw : (w - tw) / 2 - 1, pos === 'b' ? h - 7 - th : 7, tw + 2, th)
    if (!m.title.overlay) { if (pos === 'b') area.b -= th + 5; else area.t = 7 + th + 7 }
  }
  const s = m.series[0], tree = ['treemap', 'sunburst'].includes(s.kind) ? hierarchy(s) : null
  if (m.legend) drawLegend(ctx, m, area, tree)
  if (area.r - area.l > 10 && area.b - area.t > 10) {
    if (s.kind === 'treemap') drawTreemap(ctx, m, s, tree, area)
    else if (s.kind === 'sunburst') drawSunburst(ctx, m, s, tree, area)
    else if (s.kind === 'funnel') drawFunnel(ctx, m, s, area)
    else if (s.kind === 'waterfall') drawWaterfall(ctx, m, s, area)
    else if (s.kind === 'boxWhisker') drawBoxes(ctx, m, area)
    else drawColumns(ctx, m, area)
  }
  ctx.restore()
}

function drawLegend(ctx, m, area, tree) {
  const { font, pos, align, overlay } = m.legend, line = lineOf(font), s = m.series[0], side = pos === 'l' || pos === 'r'
  const entries = (tree ? tree.kids.slice(0, 500).map(n => [n.name, s.style(n.path, m.color(n.top))]) : s.kind === 'waterfall' ? (m.japanese ? ['増加', '減少', '合計'] : ['Increase', 'Decrease', 'Total']).map((t, i) => [t, s.style(-1, m.color(i))]) : m.series.map(x => [x.name, x.kind === 'paretoLine' ? { fill: x.style(-1).line } : x.style(-1)]))
    .map(([text, style]) => { const t = fit(ctx, font, text, side ? (area.r - area.l) * 0.35 : area.r - area.l - 13); return { text: t, style, width: 13 + measure(ctx, font, t) } })
  const rows = [[]]
  let used = 0
  for (const e of entries) {
    if (rows.at(-1).length && (side || used + e.width > area.r - area.l)) { rows.push([]); used = 0 }
    rows.at(-1).push(e)
    used += e.width + 10
  }
  const place = (free, start) => start + (align === 'min' ? 0 : align === 'max' ? free : free / 2), tall = rows.length * line, wide = most(rows.map(r => sum(r.map(e => e.width + 10)) - 10))
  let y = side ? place(area.b - area.t - tall, area.t) : pos === 'b' ? area.b - tall : area.t + 7
  for (const row of rows) {
    const width = sum(row.map(e => e.width + 10)) - 10
    let x = side ? pos === 'l' ? area.l : area.r - wide : place(area.r - area.l - width, area.l)
    for (const e of row) {
      ctx.beginPath()
      ctx.rect(x, y + line / 2 - 4, 8, 8)
      fill(ctx, e.style)
      write(ctx, font, e.text, x + 13, y + line / 2, 'left')
      x += e.width + 10
    }
    y += line
  }
  if (overlay) return
  if (pos === 'l') area.l += wide + 10
  else if (pos === 'r') area.r -= wide + 10
  else if (pos === 'b') area.b -= tall + 7
  else area.t += tall + 21
}

/** Draws axes and gridlines around `count` slots, and calls inside(plot, Y, slot width, Y of the second axis) between the two. */
function withAxes(ctx, m, area, names, low, high, code, inside) {
  const none = { hidden: true, gap: 0.5, font: m.font, units: 1 }
  const cat = m.axes.find(a => a.category) ?? none, values = m.axes.filter(a => !a.category), line = m.series.find(s => s.kind === 'paretoLine')
  const second = line && (values.find(a => line.axes.includes(a.id)) ?? values[1]), first = values.find(a => a !== second) ?? none, count = Math.max(1, names.length)
  const show = a => a && !a.hidden && a.labels, room = a => a?.title && !a.hidden ? textSize(ctx, a.title.text, area.b - area.t)[1] + 4 : 0
  const text = (a, v, fallback) => formatValue(v / a.units, a.code ?? fallback), wide = (a, scale, fallback) => show(a) ? most(scale.ticks.map(v => measure(ctx, a.font, text(a, v, fallback)))) + 6 : 0
  const height = lineOf(cat.font), plot = { ...area, t: area.t + (show(first) || show(second) ? 5 : 0) }, texts = names.slice(0, 5000), widest = show(cat) ? most(texts.map(t => measure(ctx, cat.font, t.slice(0, 300)))) : 0
  let scale, other, mode, slot
  const layout = () => {
    scale = valueScale(first, low, high, plot.b - plot.t)
    other = second && valueScale(second, 0, 1, plot.b - plot.t)
    plot.l = area.l + wide(first, scale, code) + room(first)
    plot.r = area.r - (second ? wide(second, other, '0%') + room(second) : 0)
    slot = (plot.r - plot.l) / count
    // Too wide for one row: every other name goes to a second one. Too narrow for that: they are turned.
    mode = widest <= slot ? 'row' : slot >= 3 * height ? 'two' : 'turned'
    plot.b = area.b - (show(cat) ? mode === 'turned' ? Math.min(widest, (area.b - area.t) * 0.35) + 9 : (mode === 'two' ? 2 : 1) * height + 7 : 0) - room(cat)
  }
  layout()
  layout()
  if (plot.r - plot.l < 5 || plot.b - plot.t < 5) return
  const at = s => v => plot.b - Math.min(20, Math.max(-20, s.at(v))) * (plot.b - plot.t), Y = at(scale)
  const segment = (x1, y1, x2, y2, style) => { ctx.beginPath(); ctx.moveTo(x1, y1); ctx.lineTo(x2, y2); stroke(ctx, style) }
  ctx.beginPath()
  ctx.rect(plot.l, plot.t, plot.r - plot.l, plot.b - plot.t)
  fill(ctx, m.plot)
  stroke(ctx, m.plot)
  if (first.grid) for (const v of scale.ticks) segment(plot.l, Y(v), plot.r, Y(v), first.grid)
  if (second?.grid) for (const v of other.ticks) segment(plot.l, at(other)(v), plot.r, at(other)(v), second.grid)
  if (cat.grid) for (let i = 0; i <= Math.min(count, 5000); i++) segment(plot.l + i * slot, plot.t, plot.l + i * slot, plot.b, cat.grid)
  ctx.save()
  ctx.beginPath()
  ctx.rect(plot.l, plot.t, plot.r - plot.l, plot.b - plot.t)
  ctx.clip()
  const labels = inside(plot, Y, slot, other && at(other)) ?? []
  ctx.restore()
  const ticks = { out: [0, 4], in: [-4, 0], cross: [-4, 4] }
  for (const [a, s, x, dir, fallback] of [[first, scale, plot.l, -1, code], [second, other, plot.r, 1, '0%']]) {
    if (!a || a.hidden) continue
    segment(x, plot.t, x, plot.b, a)
    for (const v of s.ticks) {
      if (ticks[a.tick]) segment(x + dir * ticks[a.tick][0], at(s)(v), x + dir * ticks[a.tick][1], at(s)(v), a)
      if (a.labels) write(ctx, a.font, text(a, v, fallback), x + dir * 8.5, at(s)(v), dir < 0 ? 'right' : 'left')
    }
    if (a.title) { const [tw, th] = textSize(ctx, a.title.text, plot.b - plot.t); drawTitle(ctx, a.title, dir < 0 ? area.l - 3 : area.r - th + 3, (plot.t + plot.b - tw) / 2, th, tw + 2, -90) }
  }
  if (!cat.hidden) {
    const base = Y(Math.min(scale.max, Math.max(scale.min, 0)))
    segment(plot.l, base, plot.r, base, cat)
    if (ticks[cat.tick]) for (let i = 0; i <= Math.min(count, 5000); i++) segment(plot.l + i * slot, base + ticks[cat.tick][0], plot.l + i * slot, base + ticks[cat.tick][1], cat)
    const every = mode === 'turned' ? Math.max(1, Math.ceil(height / slot)) : 1
    if (cat.labels) texts.forEach((t, i) => {
      if (i % every) return
      const x = plot.l + (i + 0.5) * slot
      if (mode === 'turned') write(ctx, cat.font, fit(ctx, cat.font, t, (area.b - area.t) * 0.35), x, plot.b + 7, 'right', -90)
      else write(ctx, cat.font, fit(ctx, cat.font, t, mode === 'two' ? slot * 1.15 : slot), x, plot.b + 9.5 + height * (mode === 'two' && i % 2 === 0 ? 1.5 : 0.5))
    })
    if (cat.title) { const [tw, th] = textSize(ctx, cat.title.text, plot.r - plot.l); drawTitle(ctx, cat.title, (plot.l + plot.r - tw) / 2, area.b - th + 3, tw + 2, th) }
  }
  // Labels stay inside the plot, even on top of their bar.
  for (const [l, x, y] of labels) { const half = lineOf(l.font) / 2; write(ctx, l.font, l.text, x, Math.max(plot.t + half - 1, Math.min(plot.b - half, y))) }
}

/** Label of a bar from y1 (its base) to y2, at its end unless the file says something else. */
function barLabel(l, x, y1, y2, color) {
  if (['ctr', 'inEnd', 'inBase'].includes(l.pos)) l = { ...l, font: onto(l, color) }
  const half = l.font.size * 96 / 72 * 0.61, down = y2 > y1 ? 1 : -1
  return [l, x, l.pos === 'ctr' ? (y1 + y2) / 2 : l.pos === 'inEnd' ? y2 - down * half : l.pos === 'inBase' ? y1 - down * -half : y2 + down * half]
}

function drawWaterfall(ctx, m, s, area) {
  const names = s.levels.at(-1) ?? s.values.map((_, i) => String(i + 1)), gap = m.axes.find(a => a.category)?.gap ?? 0.5
  let run = 0
  const bars = s.values.map((value, i) => {
    const v = value ?? 0, total = s.totals.has(i), from = total ? 0 : run
    run = total ? v : run + v
    return { v, from, to: run, kind: total ? 2 : v < 0 ? 1 : 0, empty: value === null }
  })
  const ends = bars.map(b => b.to)
  withAxes(ctx, m, area, s.values.map((_, i) => names[i] ?? ''), Math.min(0, least(ends)), Math.max(0, most(ends)), s.code, (plot, Y, slot) => {
    const width = slot / (1 + gap), labels = []
    bars.forEach((b, i) => {
      const x = plot.l + i * slot + (slot - width) / 2, y1 = Y(b.from), y2 = Y(b.to), style = s.style(i, m.color(b.kind))
      if (s.connected && i < bars.length - 1) { ctx.beginPath(); ctx.moveTo(x + width, y2); ctx.lineTo(x + slot, y2); stroke(ctx, m.connector) }
      ctx.beginPath()
      ctx.rect(x, Math.min(y1, y2), width, Math.abs(y2 - y1))
      fill(ctx, style)
      stroke(ctx, style)
      const l = !b.empty && s.label(i, names[i] ?? '', b.v)
      if (l?.text) labels.push(barLabel(l, x + width / 2, y1, y2, style.fill))
    })
    return labels
  })
}

/** Histograms, sums per category, and Pareto charts of either. */
function drawColumns(ctx, m, area) {
  const line = m.series.find(s => s.kind === 'paretoLine'), columns = m.series.filter(s => s.kind === 'clusteredColumn'), s = columns.find(c => c.number === line?.owner) ?? columns[0]
  if (!s) return
  const cat = m.axes.find(a => a.category), gap = cat?.gap ?? 0
  let bars
  if (s.grouped) {
    const sums = new Map(), names = s.levels.at(-1) ?? []
    s.values.forEach((v, i) => { const name = names[i] ?? ''; sums.set(name, (sums.get(name) ?? 0) + (v ?? 0)) })
    bars = [...sums].map(([name, value]) => ({ name, value }))
  } else bars = histogram(s.values, s.binning, v => formatValue(v, cat?.code ?? s.code))
  bars = bars.map((b, i) => ({ ...b, i }))
  if (line) bars = bySize(bars)
  const total = sum(bars.map(b => b.value)), code = s.grouped ? s.code : 'General' // numbers of points have no format of their own
  withAxes(ctx, m, area, bars.map(b => b.name), Math.min(0, least(bars.map(b => b.value))), Math.max(0, most(bars.map(b => b.value))), code, (plot, Y, slot, percent) => {
    const width = slot / (1 + gap), labels = []
    let run = 0
    const points = bars.map((b, k) => {
      const x = plot.l + k * slot + (slot - width) / 2, y1 = Y(0), y2 = Y(b.value), style = s.style(b.i), thin = Math.min(0.5, width / 4), l = s.label(b.i, b.name, b.value, code)
      ctx.beginPath()
      ctx.rect(x + thin, Math.min(y1, y2), width - 2 * thin, Math.abs(y2 - y1))
      fill(ctx, style)
      stroke(ctx, style)
      if (l?.text) labels.push(barLabel(l, x + width / 2, y1, y2, style.fill))
      run += b.value
      return [x + width / 2, run]
    })
    if (line && total > 0) {
      const y = percent ?? (t => plot.b - t * (plot.b - plot.t))
      ctx.beginPath()
      points.forEach(([x, v]) => ctx.lineTo(x, y(v / total)))
      ctx.lineJoin = 'round'
      stroke(ctx, line.style(-1))
      points.forEach(([x, v], k) => { const l = line.label(bars[k].i, bars[k].name, v / total, '0%'); if (l?.text) labels.push([l, x, y(v / total) - l.font.size]) })
    }
    return labels
  })
}

function drawBoxes(ctx, m, area) {
  const series = m.series.filter(s => s.kind === 'boxWhisker'), names = [...new Set(series.flatMap(s => s.levels.at(-1) ?? []))]
  const boxes = series.map(s => {
    const own = s.levels.at(-1), groups = new Map()
    s.values.forEach((v, i) => { const name = own ? own[i] ?? '' : names[0] ?? ''; if (!groups.has(name)) groups.set(name, []); groups.get(name).push(v) })
    return (names.length ? names : ['']).map(name => boxStats(groups.get(name) ?? [], s.inclusive))
  })
  const ends = boxes.flatMap((list, k) => list.flatMap(b => b ? [b.low, b.high, b.mean, ...series[k].outer ? b.outliers : []] : [])), gap = m.axes.find(a => a.category)?.gap ?? 1
  withAxes(ctx, m, area, names.length ? names : ['1'], least(ends), most(ends), series.find(s => s.values.length)?.code ?? 'General', (plot, Y, slot) => {
    const width = slot / (1 + gap) / series.length
    series.forEach((s, k) => {
      const style = s.style(-1), edge = { ...style, line: style.ownLine || !style.fill ? style.line : darker(style.fill), lineWidth: style.lineWidth || 1 }, half = Math.max(0.5, width / 2 - 0.5), cap = half / 3
      const x = c => plot.l + (c + 0.5) * slot + (k - (series.length - 1) / 2) * width
      const path = (...lines) => { ctx.beginPath(); for (const [x1, y1, x2, y2] of lines) { ctx.moveTo(x1, y1); ctx.lineTo(x2, y2) } stroke(ctx, edge) }
      if (s.meanLine) { ctx.beginPath(); boxes[k].forEach((b, c) => { if (b) ctx.lineTo(x(c), Y(b.mean)) }); stroke(ctx, edge) }
      boxes[k].forEach((b, c) => {
        if (!b) return
        const at = x(c), [y1, y2, low, high, mean, median] = [b.q1, b.q3, b.low, b.high, b.mean, b.median].map(Y)
        path([at, y1, at, low], [at - cap, low, at + cap, low], [at, y2, at, high], [at - cap, high, at + cap, high])
        ctx.beginPath()
        ctx.rect(at - half, y2, half * 2, y1 - y2)
        fill(ctx, style)
        stroke(ctx, edge)
        path([at - half, median, at + half, median])
        for (const v of [...s.inner ? b.inside : [], ...s.outer ? b.outliers : []]) { ctx.beginPath(); ctx.arc(at, Y(v), 2.5, 0, 2 * Math.PI); fill(ctx, style); stroke(ctx, edge) }
        if (s.mean) path([at - 3.5, mean - 3.5, at + 3.5, mean + 3.5], [at - 3.5, mean + 3.5, at + 3.5, mean - 3.5])
      })
    })
  })
}

function drawFunnel(ctx, m, s, area) {
  const axis = m.axes.find(a => a.category), count = s.values.length, names = s.levels.at(-1) ?? s.values.map((_, i) => String(i + 1)), biggest = most(s.values.map(v => Math.abs(v ?? 0)))
  if (!count || !(biggest > 0)) return
  const show = axis && !axis.hidden, room = show && axis.title ? textSize(ctx, axis.title.text, area.b - area.t)[1] + 4 : 0, limit = (area.r - area.l) * 0.4
  const left = area.l + room + (show && axis.labels ? Math.min(limit, most(names.slice(0, 5000).map(t => measure(ctx, axis.font, t.slice(0, 300))))) + 6 : 0), slot = (area.b - area.t) / count, height = slot / (1 + (axis?.gap ?? 0.06)), cx = (left + area.r) / 2
  const every = Math.max(1, Math.ceil(lineOf(axis?.font ?? m.font) / slot))
  s.values.forEach((v, i) => {
    const width = Math.abs(v ?? 0) / biggest * (area.r - left), y = area.t + i * slot, style = s.style(i), l = v !== null && s.label(i, names[i] ?? '', v)
    ctx.beginPath()
    ctx.rect(cx - width / 2, y + (slot - height) / 2, width, height)
    fill(ctx, style)
    stroke(ctx, style)
    if (l?.text) write(ctx, onto(l, style.fill), l.text, cx, y + slot / 2)
    if (show && axis.labels && i % every === 0) write(ctx, axis.font, fit(ctx, axis.font, names[i] ?? '', limit), left - 8.5, y + slot / 2, 'right')
  })
  if (!show) return
  ctx.beginPath()
  ctx.moveTo(left, area.t)
  ctx.lineTo(left, area.b)
  stroke(ctx, axis)
  if (axis.title) { const [tw, th] = textSize(ctx, axis.title.text, area.b - area.t); drawTitle(ctx, axis.title, area.l - 3, (area.t + area.b - tw) / 2, th, tw + 2, -90) }
}

function drawTreemap(ctx, m, s, tree, area) {
  const names = [], font = s.label(-1, '', 0)?.font
  /** A line of text at the left of a tile, `y` its middle. */
  const put = (font, text, x, y, w) => { const t = fit(ctx, font, text, w - 8); if (t) names.push([font, t, x + 5, y]) }
  const place = (node, x, y, w, h) => {
    const top = node.depth === 1 && node.kids.length > 0
    if (top && s.parents === 'banner') {
      const high = Math.min(h, 24)
      ctx.beginPath()
      ctx.rect(x, y, w, high)
      fill(ctx, m.banner)
      stroke(ctx, { ...m.banner, ...m.banner.line ? {} : { line: '#ffffff', lineWidth: 2 } })
      if (font && h >= 24) put(font, node.name, x, y + high / 2, w)
      y += high
      h -= high
    }
    if (node.kids.length) squarify(node.kids, x, y, w, h, place)
    else {
      const style = s.style(node.path, m.color(node.top)), l = s.label(node.index, node.name, node.value), line = l && lineOf(l.font)
      ctx.beginPath()
      ctx.rect(x, y, w, h)
      fill(ctx, style)
      stroke(ctx, style)
      // No room for the name of a tile below that of its parent.
      const covered = s.parents === 'overlapping' && node.depth > 1 && corners.some(([cx, cy]) => Math.abs(cx - x) < 0.01 && Math.abs(cy - y) < 0.01)
      if (l?.text && h >= line * (covered ? 2 : 1)) put(l.font, l.text, x, y + h - Math.min(h / 2, 10.5), w)
    }
    if (top && s.parents === 'overlapping' && font && h >= lineOf(font)) put(font, node.name, x, y + Math.min(h / 2, 12.5), w)
  }
  const corners = []
  squarify(tree.kids, area.l, area.t, area.r - area.l, area.b - area.t, (n, x, y) => { if (corners.length < 1000) corners.push([x, y]) })
  squarify(tree.kids, area.l, area.t, area.r - area.l, area.b - area.t, place)
  for (const [font, text, x, y] of names) write(ctx, font, text, x, y, 'left')
}

function drawSunburst(ctx, m, s, tree, area) {
  const depth = node => node.kids.reduce((d, k) => Math.max(d, depth(k)), node.depth), rings = depth(tree), cx = (area.l + area.r) / 2, cy = (area.t + area.b) / 2
  const thick = Math.min(area.r - area.l, area.b - area.t) / 2 / (rings + 1), names = []
  const branch = (node, start) => {
    for (const k of bySize(node.kids)) {
      const turn = k.value / tree.value * 2 * Math.PI, inner = thick * k.depth, style = s.style(k.path, m.color(k.top)), l = s.label(k.index, k.name, k.value), middle = start + turn / 2
      ctx.beginPath()
      ctx.arc(cx, cy, inner + thick, start, start + turn)
      ctx.arc(cx, cy, inner, start + turn, start, true)
      ctx.closePath()
      fill(ctx, style)
      stroke(ctx, style)
      // Names run along the radius, where the inner arc is long enough for one line.
      if (l?.text && inner * turn >= lineOf(l.font)) {
        const t = fit(ctx, l.font, l.text, thick + 2), at = inner + thick / 2, flip = Math.cos(middle) < -1e-9
        if (t) names.push([l.font, t, cx + Math.cos(middle) * at, cy + Math.sin(middle) * at, 'center', middle * 180 / Math.PI + (flip ? 180 : 0)])
      }
      branch(k, start)
      start += turn
    }
  }
  if (tree.value > 0) branch(tree, -Math.PI / 2)
  for (const n of names) write(ctx, ...n)
}
