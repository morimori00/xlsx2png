import { label, on, readLayout, num, textFont, val, widthOf } from './chart.js'
import { readFill, readLine } from './drawing.js'
import { formatValue } from './format.js'
import { isOn, kid, kids } from './xml.js'

// Excel does not store these names: English ones, and Japanese ones for a chart in that language.
const NAMES = { linear: ['Linear', '線形'], exp: ['Expon.', '指数'], log: ['Log.', '対数'], poly: ['Poly.', '多項式'], power: ['Power', '累乗'] }
const STEPS = 100

/** Model of a <c:trendline>, or null for an unknown type. */
export function readTrend(node, theme, font) {
  const type = val(node, 'trendlineType', 'linear'), box = kid(node, 'trendlineLbl'), format = kid(box, 'numFmt')?.attrs, rich = kid(kid(box, 'tx'), 'rich')
  if (type !== 'movingAvg' && !Object.hasOwn(NAMES, type)) return null
  const intercept = num(node, 'intercept'), equation = on(node, 'dispEq', theme), fit = on(node, 'dispRSqr', theme)
  return {
    type, name: kid(node, 'name')?.text, ...readLine(kid(kid(node, 'spPr'), 'ln'), theme, '#000000', 1),
    degree: type === 'poly' ? Math.min(6, Math.max(2, Math.round(num(node, 'order', 2)))) : 1, period: Math.max(2, Math.round(num(node, 'period', 2))),
    forward: Math.max(0, num(node, 'forward', 0)), backward: Math.max(0, num(node, 'backward', 0)),
    intercept: type === 'exp' && intercept <= 0 || type === 'log' || type === 'power' ? undefined : intercept,
    note: type !== 'movingAvg' && (equation || fit) ? {
      equation, fit, layout: readLayout(box), fill: readFill(kid(box, 'spPr'), theme), code: format && !isOn(format.sourceLinked) && format.formatCode !== 'General' ? format.formatCode : null,
      font: rich ? textFont({ kids: [{ ...rich, name: 'txPr' }] }, theme, font) : textFont(box, theme, font),
      // Once edited by hand, Excel stores the text instead of the equation.
      lines: rich && kids(rich, 'p').map(p => kids(p, 'r').map(r => [kid(r, 't')?.text ?? '', +kid(r, 'rPr')?.attrs.baseline > 0]))
    } : null
  }
}

export const trendName = (t, series, japanese) => t.name || `${t.type === 'movingAvg' ? t.period + (japanese ? ' 区間移動平均' : ' per. Mov. Avg.') : NAMES[t.type][japanese ? 1 : 0]} (${series})`

const most = a => a.reduce((x, y) => Math.max(x, y), -Infinity), least = a => a.reduce((x, y) => Math.min(x, y), Infinity)
const dot = (a, b) => a.reduce((sum, v, i) => sum + v * b[i], 0), mean = a => a.reduce((x, y) => x + y, 0) / a.length

/** Least-squares polynomial, through `fixed` at x = 0 if given: { at(x), coefs } with coefs[k] for x^k. */
function fitPolynomial(xs, ys, degree, fixed) {
  // Powers of large numbers lose all precision, so x is moved and scaled to -1..1 and the powers are made orthogonal.
  const middle = fixed === undefined ? mean(xs) : 0, scale = most(xs.map(x => Math.abs(x - middle)))
  if (!(scale > 0)) return null
  const ts = xs.map(x => (x - middle) / scale), base = [], c = Array(degree + 1).fill(0)
  let rest = ys.map(y => y - (fixed ?? 0))
  for (let k = fixed === undefined ? 0 : 1; k <= degree; k++) {
    let q = ts.map(t => t ** k)
    const size = Math.sqrt(dot(q, q)), powers = Array(degree + 1).fill(0) // q as a polynomial of t
    powers[k] = 1
    for (let pass = 0; pass < 2; pass++) for (const b of base) {
      const f = dot(q, b.q)
      q = q.map((v, i) => v - f * b.q[i])
      b.powers.forEach((v, i) => { powers[i] -= f * v })
    }
    const length = Math.sqrt(dot(q, q))
    if (!(length > size * 1e-10)) continue // too few points for this power
    const b = { q: q.map(v => v / length), powers: powers.map(v => v / length) }, f = dot(rest, b.q)
    base.push(b)
    rest = rest.map((v, i) => v - f * b.q[i])
    b.powers.forEach((v, i) => { c[i] += f * v })
  }
  c[0] += fixed ?? 0
  let coefs = []
  for (let k = degree; k >= 0; k--) coefs = [0, ...coefs].map((v, i) => (v - (coefs[i] ?? 0) * middle) / scale).map((v, i) => i ? v : v + c[k])
  if (![...c, ...coefs].every(Number.isFinite)) return null
  // Rounding errors are not terms of the equation.
  const reach = most(xs.map(Math.abs)), high = most(ys.map(Math.abs))
  return { at: x => c.reduceRight((sum, v) => sum * (x - middle) / scale + v, 0), coefs: coefs.map((v, k) => Math.abs(v) * reach ** k < high * 1e-12 ? 0 : +v.toPrecision(12)) }
}

/** A number of the equation, without its sign: General in six characters. */
function short(v, code) {
  v = Math.abs(v)
  if (code) return formatValue(v, code)
  if (v && (v < 1e-4 || v >= 999999.5)) return v.toExponential(0).replace(/e([+-])(\d)$/, 'E$10$2').replace('e', 'E')
  return String(+v.toFixed(Math.max(0, 5 - String(Math.floor(v)).length)))
}

/** The equation as [text, raised] runs. */
function equation(type, coefs, code) {
  const factor = v => (v < 0 ? '-' : '') + (Math.abs(v) === 1 ? '' : short(v, code)), whole = v => (v < 0 ? '-' : '') + short(v, code)
  if (type === 'exp') return [[`y = ${factor(Math.exp(coefs[0]))}e`], [`${factor(coefs[1])}x`, true]]
  if (type === 'power') return [[`y = ${factor(Math.exp(coefs[0]))}x`], [whole(coefs[1]), true]]
  const runs = [['y = ']]
  for (let k = coefs.length - 1; k >= 0; k--) {
    if (!coefs[k]) continue
    const lead = runs.length === 1 && runs[0][0] === 'y = ' ? '' : coefs[k] < 0 ? ' - ' : ' + ', v = lead ? Math.abs(coefs[k]) : coefs[k]
    runs.push([lead + (k ? factor(v) + (type === 'log' ? 'ln(x)' : 'x') : whole(v))])
    if (k > 1) runs.push([String(k), true])
  }
  return runs.length > 1 ? runs : [['y = 0']]
}

/** R-squared as Excel shows it since version 2104: of the values themselves, for every type. */
function rSquared(t, ys, zs) {
  if (least(ys) === most(ys)) return null
  if (t.type === 'linear' && t.intercept === 0) return dot(zs, zs) / dot(ys, ys)
  const [my, mz] = [mean(ys), mean(zs)], dy = ys.map(y => y - my), dz = zs.map(z => z - mz)
  return dot(dy, dz) ** 2 / (dot(dy, dy) * dot(dz, dz)) || 0
}

/**
 * A trendline through [x, y] pairs: { points, lines } with the text of its label, or null where it cannot be drawn.
 * `category`: x counts categories; `logX`, `logY`: the axis is logarithmic.
 */
export function trendCurve(t, pairs, { category, logX, logY } = {}) {
  const { type } = t, xs = pairs.map(p => p[0]), ys = pairs.map(p => p[1]), { log, exp } = Math
  if (type === 'movingAvg') {
    const points = []
    let sum = 0
    pairs.forEach(([x, y], i) => { sum += y - (ys[i - t.period] ?? 0); if (i >= t.period - 1) points.push([x, sum / t.period]) })
    return points.length ? { points } : null
  }
  const logOfX = type === 'log' || type === 'power', logOfY = type === 'exp' || type === 'power'
  if (pairs.length < 2 || logOfX && xs.some(x => x <= 0) || logOfY && ys.some(y => y <= 0)) return null
  const fit = fitPolynomial(logOfX ? xs.map(log) : xs, logOfY ? ys.map(log) : ys, t.degree, type === 'exp' && t.intercept ? log(t.intercept) : t.intercept)
  if (!fit) return null
  const at = x => { const y = fit.at(logOfX ? log(x) : x); return logOfY ? exp(y) : y }
  const from = least(xs) - (category ? Math.min(0.5, t.backward) : t.backward), to = most(xs) + t.forward, steps = type === 'linear' && !logX && !logY ? 1 : STEPS
  const points = Array.from({ length: steps + 1 }, (_, i) => { const x = logX && from > 0 ? from * (to / from) ** (i / steps) : from + (to - from) * i / steps; return [x, at(x)] }).filter(p => p.every(Number.isFinite))
  if (points.length < 2) return null
  if (!t.note || t.note.lines) return { points, lines: t.note?.lines }
  const lines = [], square = t.note.fit && rSquared(t, ys, xs.map(at))
  if (t.note.equation) lines.push(equation(type, fit.coefs, t.note.code))
  if (t.note.fit) lines.push([['R'], ['2', true], [` = ${square === null ? '#N/A' : short(square, t.note.code)}`]])
  return { points, lines }
}

/** Draws the label of a trendline to the left of its end (x, y), inside a chart of w x h. */
export function drawTrendLabel(ctx, { note: { font, fill, layout } }, lines, [x, y], w, h) {
  const small = { ...font, size: font.size * 0.67 }, height = font.size * 1.6, tall = height * lines.length
  const widths = lines.map(line => line.reduce((sum, [text, raised]) => sum + widthOf(ctx, raised ? small : font, text), 0)), wide = most(widths)
  const left = Math.max(4, Math.min(w - 4, x - 9) - wide) + (layout?.x ?? 0) * w, top = Math.max(4, Math.min(h - 4 - tall, y - tall / 2)) + (layout?.y ?? 0) * h
  if (fill) { ctx.fillStyle = fill; ctx.fillRect(left - 3, top, wide + 6, tall) }
  lines.forEach((line, i) => {
    let at = left + (wide - widths[i]) / 2
    for (const [text, raised] of line) {
      const f = raised ? small : font
      label(ctx, f, text, at, top + (i + 0.5) * height - (raised ? font.size * 0.4 : 0), 'left')
      at += widthOf(ctx, f, text)
    }
  })
}
