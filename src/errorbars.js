import { readLine, stroke } from './drawing.js'
import { isOn, kid, kids, number } from './xml.js'

const CAP = 7 // px, whatever the length of the bar and the size of the chart

/** Error bars of a series. `read(node)` gives the { values } of a <c:plus> or <c:minus>. */
export function readErrorBars(series, type, theme, read) {
  // Only scatter and bubble charts have them along x; bars ask for no direction because they have just one.
  const scatter = /scatter|bubble/.test(type), used = kids(series, 'errBars').slice(0, 2).filter(e => scatter || type === 'barChart' || kid(e, 'errDir')?.attrs.val !== 'x')
  return used.map(e => {
    const val = name => kid(e, name)?.attrs.val, kind = val('errValType') ?? 'fixedVal', sides = val('errBarType') ?? 'both'
    // As for other switches, only Excel 2007 means "off" when it leaves the element out.
    const bare = isOn(val('noEndCap') ?? (kid(e, 'noEndCap') || !theme.excel2007 ? '1' : '0')), custom = name => kind === 'cust' ? read(kid(e, name))?.values ?? [] : null
    return {
      x: scatter && val('errDir') === 'x', kind, amount: number(val('val'), 1), cap: !bare, sides: [sides !== 'minus' && [1, custom('plus')], sides !== 'plus' && [-1, custom('minus')]].filter(Boolean),
      ...readLine(kid(kid(e, 'spPr'), 'ln'), theme, '#000000', 1)
    }
  })
}

/**
 * For each point null or [from, ends] on the axis. `places` are the points on the axis: the values, or the tops of a stack.
 * `unit(i)` is how much of the axis a value of 1 takes (not 1 in charts stacked to 100%).
 */
export function errorSpans({ kind, amount, sides }, values, places, log, unit = () => 1) {
  // Statistics are about the places on the axis, so in a stack about the sums: as measured in Excel for Mac 16.94.
  const known = places.filter((p, i) => values[i] !== null && typeof p === 'number'), n = known.length, mean = known.reduce((a, v) => a + v / n, 0), deviation = n > 1 ? Math.sqrt(known.reduce((a, v) => a + (v - mean) ** 2, 0) / (n - 1)) : 0
  const statistic = kind === 'stdDev' ? deviation * amount : kind === 'stdErr' ? deviation / Math.sqrt(n) * amount : null
  return values.map((v, i) => {
    if (v === null || typeof places[i] !== 'number') return null
    // Excel puts standard deviations around the mean of the series, not around each point.
    const from = kind === 'stdDev' ? mean : places[i], ends = []
    for (const [sign, custom] of sides) {
      // One custom value is for all points; a negative one turns the bar round.
      const length = custom ? custom[custom.length === 1 ? 0 : i] : statistic ?? (kind === 'percentage' ? v * amount / 100 : amount), end = from + sign * length * (statistic === null ? unit(i) : 1)
      if (typeof length === 'number' && Number.isFinite(end)) ends.push(log && end <= 0 ? from : end)
    }
    return ends.length ? [from, ends] : null
  })
}

/** Draws the bars of one series. `place(e, i, v)`: canvas point of value v on the axis of e for point i, or null; `sideways(e)`: whether e is drawn level. */
export function drawErrorBars(ctx, bars, place, limits, sideways) {
  for (const e of bars) {
    const { min, max } = limits(e), level = sideways(e), inside = v => Math.min(max, Math.max(min, v))
    ctx.beginPath()
    e.spans.forEach((span, i) => {
      if (!span) return
      for (const end of span[1]) {
        const a = inside(span[0]), b = inside(end), p = place(e, i, a), q = place(e, i, b)
        // A bar that leaves the plot stops at its edge, without a cap.
        if (!p || !q || (a === b && b !== end)) continue
        if (a !== b) { ctx.moveTo(...p); ctx.lineTo(...q) }
        if (!e.cap || b !== end) continue
        ctx.moveTo(q[0] - (level ? 0 : CAP / 2), q[1] - (level ? CAP / 2 : 0))
        ctx.lineTo(q[0] + (level ? 0 : CAP / 2), q[1] + (level ? CAP / 2 : 0))
      }
    })
    stroke(ctx, e)
  }
}
