import { drawLabels, drawPie, labelOf, labelText, wholeShares } from './chart.js'
import { readLine, stroke } from './drawing.js'
import { fillPath } from './fill.js'
import { kid, kids, number } from './xml.js'

const clamp = (v, low, high) => Math.min(high, Math.max(low, v))

/** What a pie-of-pie or bar-of-pie chart has beyond a pie chart. */
export function readOfPie(node, theme, language) {
  const value = name => kid(node, name)?.attrs.val, percent = (name, fallback, low, high) => clamp(number(value(name)?.replace('%', ''), fallback), low, high) / 100, lines = kid(node, 'serLines')
  return {
    other: /^ja/i.test(language) ? 'その他' : 'Other', bar: value('ofPieType') === 'bar', split: value('splitType') ?? 'auto', at: number(value('splitPos')), points: new Set(kids(kid(node, 'custSplit'), 'secondPiePt').map(p => number(p.attrs.val, -1))),
    size: percent('secondPieSize', 75, 5, 200), gap: percent('gapWidth', 150, 0, 500), lines: lines && readLine(kid(kid(lines, 'spPr'), 'ln'), theme, '#000000', 1)
  }
}

/** For each point, whether it is in the second part. */
export function splitPoints({ split, at, points }, values) {
  const count = values.length, total = values.reduce((a, v) => a + Math.max(0, v ?? 0), 0)
  if (split === 'cust') return values.map((_, i) => points.has(i))
  if (at !== undefined && split === 'val') return values.map(v => v !== null && v < at)
  if (at !== undefined && split === 'percent') return values.map(v => v !== null && v * 100 / total < at)
  // The last points; by default a third of them, without the first point.
  const last = split === 'pos' && at !== undefined ? Math.trunc(at) : Math.min(count - 1, Math.ceil(count / 3))
  return values.map((_, i) => i >= count - last)
}

/** Draws the first pie, whose slice on the right stands for the points of the second pie or bar. */
export function drawOfPie(ctx, m, g, area) {
  const { bar, size, gap, lines } = g.of, s = g.series.find(s => s.values.some(v => v > 0))
  if (!s) return
  const n = s.values.length, second = splitPoints(g.of, s.values), sum = values => values.reduce((a, v) => a + Math.max(0, v ?? 0), 0), total = sum(s.values), rest = s.values.map((v, i) => second[i] ? v : null), other = sum(rest)
  // The slice "Other" is one more point after the last one: it has the next colour, and the file can format it by that index.
  const all = { ...s, codes: [...Array.from({ length: n }, (_, i) => s.codes[i]), s.codes[0]], cats: { text: [...Array.from({ length: n }, (_, i) => s.cats?.text[i] ?? String(i + 1)), g.of.other] } }
  const first = { ...all, values: [...s.values.map((v, i) => second[i] ? null : v), other || null] }, rests = { ...all, values: rest }

  const pad = [first, rests].some(p => p.values.some((v, i) => { const l = labelOf(p, i); return v > 0 && l?.position === 'outEnd' && labelText(l, p, i, 0) })) ? 24 : 2
  const space = gap * (bar ? 0.5 : 1), wide = 2 + space + size * (bar ? 1 : 2)
  const outer = Math.max(1, Math.min((area.r - area.l - 2 * pad) / wide, (area.b - area.t - 2 * pad) / 2 / Math.max(1, size))), outer2 = outer * size
  // Pulling out "Other" itself does not make the pies smaller.
  const most = Math.max(0, s.explosion, ...[...s.points].map(([i, p]) => i < n ? p.explosion ?? 0 : 0)) / 100, radius = outer / (1 + most)
  const left = (area.l + area.r - wide * outer) / 2, x1 = left + outer, x2 = left + outer * (2 + space) + (bar ? 0 : outer2), y = (area.t + area.b) / 2, half = other / total * Math.PI
  const shares = wholeShares(s.values), whole = [...shares, shares.reduce((a, v, i) => second[i] ? a + v : a, 0)]

  if (other && lines) {
    const up = Math.sin(Math.min(half, Math.PI / 2)) * radius, x = x1 + (s.points.get(n)?.explosion ?? s.explosion) / 100 * radius + Math.cos(Math.min(half, Math.PI / 2)) * radius
    // To the corners of the bar, or to where the line touches the second pie.
    const far = Math.hypot(x2 - x, up), turn = Math.atan2(up, x - x2) - Math.acos(Math.min(1, outer2 / far)), to = bar ? [x2, outer2] : [x2 + Math.cos(turn) * outer2, Math.sin(turn) * outer2]
    ctx.beginPath()
    for (const side of [-1, 1]) { ctx.moveTo(x, y + side * up); ctx.lineTo(to[0], y + side * to[1]) }
    stroke(ctx, lines)
  }
  const labels = [], pie = (series, x, radius) => drawPie(ctx, m, { ...g, series: [series], start: 90 + (other === total ? 0 : half * 180 / Math.PI), radius, total, whole, labels }, { l: x, r: x, t: y, b: y })
  pie(first, x1, radius)
  if (!bar) pie(rests, x2, radius * size)
  let top = y - outer2
  if (bar) rest.forEach((v, i) => {
    if (!(v > 0)) return
    const height = v / other * outer2 * 2, style = s.color(i), middle = top + height / 2
    ctx.beginPath()
    ctx.rect(x2, top, outer2, height)
    fillPath(ctx, style.fill, [x2, top, outer2, height])
    stroke(ctx, style)
    top += height
    const l = labelOf(rests, i), text = labelText(l, rests, i, v / total, whole[i])
    if (text) labels.push(l.position === 'outEnd' ? [l, text, x2 + outer2 + 5, middle, 'left'] : l.position === 'inEnd' ? [l, text, x2 + outer2 - 4, middle, 'right'] : [l, text, x2 + outer2 / 2, middle])
  })
  drawLabels(ctx, m, labels)
}
