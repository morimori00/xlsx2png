import { kid, kids, number } from './xml.js'

// ---- Category axes with several levels ----

const MAX_LEVELS = 10

/**
 * Groups of the outer levels, from the inside out, each as [first category, text]. `lists` has the filled cells of each
 * level as [category, text]. A group ends where the next one starts, and never reaches beyond the group around it.
 */
function group(lists) {
  const levels = []
  for (const list of lists.reverse()) {
    const groups = new Map([[0, ''], ...(levels[0] ?? []).map(([from]) => [from, ''])])
    for (const [i, text] of list) groups.set(i, text)
    levels.unshift([...groups].sort((a, b) => a[0] - b[0]))
  }
  return levels
}

/** Outer levels of a <multiLvlStrCache>, whose first <lvl> is the innermost. */
export const readLevels = (cache, count) => group(kids(cache, 'lvl').slice(1, MAX_LEVELS).map(level =>
  kids(level, 'pt').map(p => [number(p.attrs.idx, -1), kid(p, 'v')?.text ?? '']).filter(([i]) => Number.isInteger(i) && i >= 0 && i < count)))

/**
 * Categories read from a block of cells, because the file has no cache: its last column has the innermost level, or its
 * last row when the block is as wide as the `count` values of the series.
 */
export function splitLevels(data, count, format) {
  const { values, codes, cols } = data ?? {}, rows = Math.floor(values?.length / cols)
  if (!(cols > 1 && rows > 1)) return data
  const across = cols === count && rows !== count, size = across ? cols : rows, depth = across ? rows : cols, cell = (i, level) => across ? level * cols + i : i * cols + level
  const pick = (from, level) => Array.from({ length: size }, (_, i) => from[cell(i, level)])
  const lists = Array.from({ length: Math.min(depth, MAX_LEVELS) - 1 }, (_, k) => pick(values, depth - 2 - k).flatMap((v, i) => v === null ? [] : [[i, format(v, codes[cell(i, depth - 2 - k)])]]))
  return { values: pick(values, depth - 1), codes: pick(codes, depth - 1), levels: group(lists) }
}

/** Text of each category for noMultiLvlLbl: the first category of a group also names the group. */
export function flatten(text, levels) {
  const out = [...text]
  for (const groups of levels) for (const [from, name] of groups) if (name) out[from] = out[from] ? `${out[from]} ${name}` : name
  return out
}

/** Adds the room of the outer levels to the layout of an axis; `most` is what they may take. */
export function addLevels(a, most) {
  if (!a.scale.levels || !a.items.length) return a
  const row = a.axis.font.size * 1.6 + (a.vertical ? 13 : 9)
  a.inner = a.extent + (a.vertical ? 6 : 5)
  a.levels = a.scale.levels.slice(0, Math.max(0, Math.floor(most / row)))
  a.extent = a.inner + a.levels.length * row
  return a
}

/** Draws the names of the groups and the lines between them. `X` and `Y` give the canvas place for 0..1 on the plot. */
export function drawLevels(ctx, a, X, Y, { label, widthOf, stroke }) {
  const { axis, vertical, scale: { count, between }, levels, inner } = a, dir = a.far ? 1 : -1, row = axis.font.size * 1.6 + (vertical ? 13 : 9)
  /** Canvas point at a place along the axis (0..1) and a distance from it. */
  const spot = (t, away) => vertical ? [X(a.edge) + dir * away, Y(t)] : [X(t), Y(a.edge) - dir * away]
  const border = i => { const t = between ? i / count : Math.min(1, Math.max(0, (i - 0.5) / (count - 1))); return +(axis.reverse ? 1 - t : t).toFixed(9) }
  // How far the line at each border goes. Between the innermost categories there are lines only with tick marks.
  const lines = new Map()
  if (axis.tick === 'out' || axis.tick === 'cross') for (const t of between ? a.ticks : a.ticks.slice(1).map((t, k) => (t + a.ticks[k]) / 2)) lines.set(+t.toFixed(9), inner)
  levels.forEach((groups, k) => { for (const [from] of [...groups, [count]]) lines.set(border(from), inner + (k + 1) * row) })
  ctx.beginPath()
  for (const [t, reach] of lines) { ctx.moveTo(...spot(t, 0)); ctx.lineTo(...spot(t, reach)) }
  stroke(ctx, { ...axis, dash: null })

  const size = Math.abs(vertical ? Y(1) - Y(0) : X(1) - X(0))
  levels.forEach((groups, k) => groups.forEach(([from, text], i) => {
    const start = border(from), end = border(groups[i + 1]?.[0] ?? count), room = Math.abs(end - start) * size
    if (!text || room < axis.font.size) return
    const chars = [...text.slice(0, 500)]
    let n = chars.length, t = chars.join('')
    while (n && widthOf(ctx, axis.font, t) > room) t = chars.slice(0, --n).join('').trimEnd() + '...'
    if (n) label(ctx, axis.font, t, ...spot((start + end) / 2, inner + k * row + (vertical ? 11 : 8) + axis.font.size * 0.8), 'center', vertical ? -90 : 0)
  }))
}
