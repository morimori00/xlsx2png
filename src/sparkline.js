import { CellError, parseRange } from './formula.js'
import { isOn, kid, kids, number } from './xml.js'

const MAX_POINTS = 100000, MAX_TOTAL = 2e6 // per sparkline, and of all sparklines of a sheet

/** Like parseRange, but null for what is off the sheet or only a name, such as Sales. */
const areaOf = text => {
  const a = /[\d:]/.test(text) ? parseRange(text) : null
  return a && Math.min(a.r, a.r2, a.c, a.c2) >= 0 && Math.max(a.r, a.r2) < 1048576 && Math.max(a.c, a.c2) < 16384 ? a : null
}

// ---- Reading ----

/** The sparkline groups in the <extLst> of a <worksheet>, each with the cells it is shown in. */
export function readSparklines(root, color) {
  return kids(kid(root, 'extLst'), 'ext').flatMap(ext => kids(kid(ext, 'sparklineGroups'), 'sparklineGroup')).map(node => {
    const a = node.attrs, series = color(kid(node, 'colorSeries')) ?? '#376092', limit = side => ({ type: a[`${side}AxisType`] ?? 'individual', manual: number(a[`manual${side === 'min' ? 'Min' : 'Max'}`]) })
    const mark = (flag, name) => isOn(a[flag]) ? color(kid(node, name)) ?? series : null
    return {
      type: /^(column|stacked)$/.test(a.type) ? a.type : 'line', weight: Math.min(1584, Math.max(0, number(a.lineWeight, 0.75))) * 96 / 72, empty: a.displayEmptyCellsAs ?? 'zero', hidden: isOn(a.displayHidden),
      rtl: isOn(a.rightToLeft), dates: isOn(a.dateAxis) ? kid(node, 'f')?.text ?? null : null, min: limit('min'), max: limit('max'), series,
      axis: isOn(a.displayXAxis) ? color(kid(node, 'colorAxis')) ?? '#000000' : null,
      marks: { low: mark('low', 'colorLow'), high: mark('high', 'colorHigh'), first: mark('first', 'colorFirst'), last: mark('last', 'colorLast'), negative: mark('negative', 'colorNegative'), all: mark('markers', 'colorMarkers') },
      items: kids(kid(node, 'sparklines'), 'sparkline').flatMap(s => {
        const at = areaOf((kid(s, 'sqref')?.text ?? '').trim()), f = kid(s, 'f')?.text.trim()
        return f && at && at.r === at.r2 && at.c === at.c2 ? [{ r: at.r, c: at.c, f }] : []
      })
    }
  })
}

/** All references of the groups, to find out which sheets they read. */
export const sparklineTexts = groups => [...new Set(groups.flatMap(g => [...g.items.map(i => i.f), g.dates ?? '']).map(f => f.replace(/![^!]*$/, cells => areaOf(cells.slice(1)) ? '!' : cells)))]

/** Reads the cells the groups name -> one entry per cell with a sparkline, ready to draw. */
export function fillSparklines(groups, book, name, warn) {
  const out = new Map()
  let left = MAX_TOTAL

  /** Calls back for each cell of a single row or column: index, value, whether it is hidden. */
  const each = (ref, visit) => {
    const split = text => /^(?:(.*)!)?(.*)$/s.exec(text.trim())
    let [, sheet, cells] = split(ref), area = areaOf(cells)
    if (!area) { [, sheet, cells] = split(book.names.get(cells.toLowerCase()) ?? ''); area = areaOf(cells) }
    const data = area && book.values(sheet ? sheet.replace(/^'|'$/g, '').replaceAll("''", "'") : name)
    if (!data) return
    const r = Math.min(area.r, area.r2), c = Math.min(area.c, area.c2), down = Math.abs(area.r2 - area.r), across = Math.abs(area.c2 - area.c)
    if (down && across) return
    const count = Math.min(MAX_POINTS, down + across + 1)
    if ((left -= count) < 0) return
    for (let i = 0; i < count; i++) {
      const row = r + (down && i), col = c + (down ? 0 : i)
      visit(i, data.map.get(row * 16384 + col) ?? null, data.isHidden(row, col))
    }
  }

  for (const g of groups) {
    const days = [], drawn = []
    if (g.dates) each(g.dates, (i, v) => { if (typeof v === 'number') days[i] = Math.floor(v) })
    for (const { r, c, f } of g.items) {
      const points = []
      let slots = 0 // each point: its slot, and its value, null for a gap or undefined for a cell the line just passes
      each(f, (i, v, hidden) => {
        if ((hidden && !g.hidden) || (g.dates && days[i] === undefined)) return
        // As in charts, text counts as zero; an error such as #N/A is not a point, but no gap either.
        const value = typeof v === 'number' ? v : v instanceof CellError || (v === null && g.empty === 'span') ? undefined : v === null && g.empty === 'gap' ? null : 0
        points.push({ at: g.dates ? days[i] : slots, value })
        slots++
      })
      if (g.dates && points.length) {
        points.sort((a, b) => a.at - b.at)
        const first = points[0].at, last = points.at(-1).at
        let unit = Infinity // the smallest distance between two dates is one slot
        for (let i = 1; i < points.length; i++) if (points[i].at > points[i - 1].at) unit = Math.min(unit, points[i].at - points[i - 1].at)
        for (const p of points) p.at = (p.at - first) / unit
        slots = (last - first) / unit + 1
      }
      if (g.rtl) for (const p of points) p.at = slots - 1 - p.at
      const real = points.filter(p => typeof p.value === 'number')
      let low = Infinity, high = -Infinity
      for (const { value } of real) { low = Math.min(low, value); high = Math.max(high, value) }
      if (real.length) drawn.push({ r, c, group: g, points, slots, low, high, first: real[0], last: real.at(-1) })
    }
    const all = { low: Infinity, high: -Infinity }
    for (const s of drawn) { all.low = Math.min(all.low, s.low); all.high = Math.max(all.high, s.high) }
    for (const s of drawn) {
      const limit = ({ type, manual }, side) => type === 'custom' ? manual ?? s[side] : (type === 'group' ? all : s)[side]
      Object.assign(s, scaleOf(limit(g.min, 'low'), limit(g.max, 'high'), g.type))
      out.set(s.r * 16384 + s.c, s)
    }
  }
  if (left < 0) warn('some sparklines are not drawn: they have too many points')
  return [...out.values()]
}

/** Without a range between the limits, a line runs through the middle and columns have their full height. */
function scaleOf(min, max, type) {
  if (min < max) return { min, max }
  if (min > max) return { min: max - 1, max }
  return type === 'line' ? { min: min - 1, max: max + 1 } : { min: Math.min(0, min), max: Math.max(0, max) || +(min === 0) }
}

// ---- Drawing ----

/** A sparkline in the cell box x, y, w, h. Sizes and rounding are measured from Excel for Windows at 100%. */
export function drawSparkline(ctx, { group, points, slots, low, high, first, last, min, max }, x, y, w, h, scale) {
  const { type, marks, axis, series } = group, left = x + 3, top = y + 5, width = w - 5, height = h - 8
  const down = v => Math.floor(v * scale + 1e-6) / scale, up = v => Math.ceil(v * scale - 1e-6) / scale, near = v => Math.round(v * scale - 0.1) / scale
  const wins = type === 'stacked'
  if (width < 1 || height < 1 || (!wins && group.min.type === 'custom' && high <= group.min.manual)) return
  const yOf = v => top + height * (wins ? 0.5 : (max - v) / (max - min)), xOf = at => left + width * at / slots
  const colorOf = p => (p.value === low && marks.low) || (p.value === high && marks.high) || (p === first && marks.first) || (p === last && marks.last) || (p.value < 0 && marks.negative)
  ctx.save()
  ctx.beginPath()
  ctx.rect(x + 1, y + 1, w - 1, h - 1)
  ctx.clip()

  if (axis && (wins || (min <= 0 && max >= 0))) {
    ctx.fillStyle = axis
    ctx.globalAlpha = 0.6 // Excel's axis is thinner than a pixel
    ctx.fillRect(left, down(yOf(0)), width, 1)
    ctx.globalAlpha = 1
  }

  if (type !== 'line') {
    const base = near(yOf(Math.min(max, Math.max(min, 0))))
    for (const p of points) {
      if (!p.value) continue
      const from = down(xOf(p.at + 1 / 6)), to = up(xOf(p.at + 5 / 6)), negative = p.value < 0 && (wins || max <= 0 || min < 0)
      const end = near(wins ? top + (negative ? height : 0) : yOf(Math.min(max, Math.max(min, p.value)))), size = Math.max(1, Math.abs(end - base))
      ctx.fillStyle = colorOf(p) || series
      ctx.fillRect(from, negative ? base : base - size, to - from, size)
    }
    ctx.restore()
    return
  }

  // Excel puts the points on whole pixels: lines run through the middle of them, markers sit on their corner. The small numbers fit its rounding.
  const pixel = 1 / scale, place = p => [down(xOf(p.at + 0.5)), Math.round(yOf(p.value) * scale - 0.2 - 0.6 * (max - p.value) / (max - min)) / scale]
  ctx.save()
  ctx.beginPath()
  ctx.rect(x, top - group.weight / 2 - 0.5, w, height + group.weight + 1) // what lies beyond custom limits is cut off
  ctx.clip()
  ctx.beginPath()
  let open = false
  for (const p of points) {
    if (p.value === null) open = false
    if (typeof p.value !== 'number') continue
    const [px, py] = place(p)
    ctx[open ? 'lineTo' : 'moveTo'](px + pixel / 2, py + pixel / 2)
    open = true
  }
  ctx.strokeStyle = series
  ctx.lineWidth = Math.max(0.25, group.weight)
  ctx.lineJoin = 'round'
  ctx.stroke()
  ctx.restore()
  const size = Math.max(2, 2 * group.weight)
  for (const p of points) {
    const color = typeof p.value === 'number' && p.value >= min && p.value <= max && (colorOf(p) || marks.all)
    if (!color) continue
    const [px, py] = place(p)
    ctx.fillStyle = color
    ctx.beginPath()
    for (const [dx, dy] of [[0, -size], [size, 0], [0, size], [-size, 0]]) ctx.lineTo(px + dx, py + dy)
    ctx.fill()
  }
  ctx.restore()
}
