import { drawLabels, label, labelOf, labelText, wholeShares, widthOf } from './chart.js'
import { readFill, readLine, stroke } from './drawing.js'
import { isOn, kid } from './xml.js'

const clamp = (n, low, high) => Math.min(high, Math.max(low, n))
const RAD = Math.PI / 180
const MAX_SOLIDS = 100000 // in one chart: many series can show the same cells

// ---- Reading ----

/** Number of an element such as <c:rotX val="15"/>, also with a percent sign. */
export const amount = (node, name, fallback, low, high) => { const v = parseFloat(kid(node, name)?.attrs.val); return clamp(Number.isFinite(v) ? v : fallback, low, high) }

/** How a 3-D chart is looked at, and its walls. The defaults are those of Excel: elevation 15 and rotation 20, for pies 30 and 0. */
export function readView(chart, theme, horizontal, pie) {
  const v = kid(chart, 'view3D'), right = kid(v, 'rAngAx'), most = horizontal ? 44 : 360
  const wall = name => { const props = kid(kid(chart, name), 'spPr'); return { fill: readFill(props, theme), ...readLine(kid(props, 'ln'), theme) } }
  return {
    tilt: amount(v, 'rotX', pie ? 30 : 15, horizontal || pie ? 0 : -90, Math.min(90, most)) * RAD, turn: amount(v, 'rotY', pie ? 0 : 20, 0, most) * RAD,
    right: right ? isOn(right.attrs.val ?? '1') : !v || !theme.excel2007, field: amount(v, 'perspective', 30, 0, 240) / 2 * RAD, // stored in half degrees
    height: kid(v, 'hPercent') ? amount(v, 'hPercent', 100, 5, 500) / 100 : null, depth: amount(v, 'depthPercent', 100, 20, 2000) / 100,
    floor: wall('floor'), side: wall('sideWall'), back: wall('backWall')
  }
}

// ---- Projection ----

/**
 * The box of the plot, placed so that it fills `plot`. World: x to the right, y up, z away from the viewer, around the centre
 * of the box, which is 1 wide. Without a height of its own the box gets the one that fills the rectangle.
 */
export function scene3d(ctx, view, pairs, plot) {
  const { groups, xs, swap, x: names } = pairs[0], { turn, tilt, right } = view, rows = Math.max(1, ...groups.map(g => g.deep ? g.series.length : 1))
  const sin = Math.sin(turn), cos = right ? Math.cos(turn) < 0 ? -1 : 1 : Math.cos(turn), up = Math.sin(tilt), level = right ? 1 : Math.cos(tilt)
  const eye = [sin * level, up, -cos * level] // direction to the viewer
  // At 100% a column is as deep as it is wide, and a row of points of lines and areas as deep as a category is wide.
  const unit = g => g.type === 'barChart' ? (1 + g.gapDepth) / (clusterOf(g) + g.gap) : 1
  const deep = clamp(unit(groups[0]) / (xs.between ? xs.count : Math.max(1, xs.count - 1)) * view.depth * rows, 0.001, 20)
  const build = tall => {
    const size = [1, tall, deep * (swap ? tall : 1)], far = right || !view.field ? 0 : Math.hypot(...size) / 2 / Math.sin(view.field / 2)
    const flat = ([x, y, z]) => {
      const q = -(eye[0] * x + eye[1] * y + eye[2] * z), f = far ? far / (far + q) : 1
      return [(cos * x + sin * z) * f, -(level * y + up * (cos * z - (right ? 0 : sin * x))) * f, far ? -f : q]
    }
    const corners = [0, 1, 2, 3, 4, 5, 6, 7].map(i => flat(size.map((s, k) => (i >> k & 1 ? s : -s) / 2))), range = k => { const v = corners.map(c => c[k]); return [Math.min(...v), Math.max(...v)] }
    return { size, far, flat, x: range(0), y: range(1) }
  }
  const [wide, high] = [plot.r - plot.l, plot.b - plot.t]
  let box = build(view.height ?? 1)
  if (view.height === null) {
    let low = 0.05, top = 5
    for (let i = 0; i < 30; i++) {
      const middle = Math.sqrt(low * top)
      box = build(middle)
      if ((box.y[1] - box.y[0]) / (box.x[1] - box.x[0]) < high / wide) low = middle; else top = middle
    }
  }
  const { size, far, flat, x: [x0, x1], y: [y0, y1] } = box, scale = Math.min(wide / (x1 - x0), high / (y1 - y0)), cx = (plot.l + plot.r) / 2, cy = (plot.t + plot.b) / 2
  /** World point -> canvas point and a depth that grows away from the viewer. */
  const project = p => { const [x, y, q] = flat(p); return [cx + (x - (x0 + x1) / 2) * scale, cy + (y - (y0 + y1) / 2) * scale, q] }
  /** World point for fractions of the width, height and depth. */
  const at = (x, y, z) => [x - 0.5, (y - 0.5) * size[1], (z - 0.5) * size[2]]
  const farX = sin < 0 ? 1 : 0, nearZ = cos < 0 ? 1 : 0, screen = (...p) => project(at(...p)), length = (a, b, k) => Math.max(1, Math.abs(a[k] - b[k]))
  const scene = {
    view, swap, rows, sin, cos, project, screen, at, farX, nearZ, camera: eye.map(e => e * (far || 1e6)), names: m => m.axes.get(groups[0].deep ? groups[0].axes[2] : undefined),
    /** A plain rectangle with sides as long as the axes, to lay out their labels. */
    frame: { l: 0, t: 0, r: length(screen(0, 0, nearZ), screen(1, 0, nearZ), 0), b: length(screen(farX, 0, nearZ), screen(farX, 1, nearZ), 1) }
  }
  /** In 3-D the value axis stands at the outer edge of the side wall. */
  scene.settle = a => { if (a.vertical && !swap) { a.at = a.edge = farX; a.far = screen(farX, 0, nearZ)[0] > screen(1 - farX, 0, 1 - nearZ)[0] } return a }
  /** Room for the names on the series axis, outside `plot`. */
  scene.room = m => {
    const axis = scene.names(m), room = { l: 0, r: 0 }
    if (!axis || axis.hidden || axis.labels === 'none') return room
    groups[0].series.slice(0, 200).forEach((s, k) => {
      const x = screen(1 - farX, 0, rowOf(scene, groups[0], k)[2])[0], w = Math.min(widthOf(ctx, axis.font, s.name ?? ''), wide * 0.3) + 10
      if (x < cx) room.l = Math.max(room.l, plot.l - x + w); else room.r = Math.max(room.r, x + w - plot.r)
    })
    return room
  }
  return scene
}
/** Columns side by side in one category. */
const clusterOf = g => g.deep || /stacked/i.test(g.grouping) ? 1 : g.series.length
/** Front, back and middle of the row a series stands in, 0..1. */
function rowOf({ rows }, g, k) {
  const i = g.deep ? k : 0, half = 0.5 / (1 + g.gapDepth), middle = i + 0.5
  return [(middle - half) / rows, (middle + half) / rows, middle / rows]
}

/** A colour with less light, e.g. of a side face. */
const shade = (color, light) => '#' + [1, 3, 5].map(i => Math.round(parseInt(color.slice(i, i + 2), 16) * light).toString(16).padStart(2, '0')).join('') + color.slice(7)
/** Normal of a polygon, however many of its corners fall together. */
const normal = points => points.reduce((n, a, i) => {
  const b = points[(i + 1) % points.length]
  return [n[0] + (a[1] - b[1]) * (a[2] + b[2]), n[1] + (a[2] - b[2]) * (a[0] + b[0]), n[2] + (a[0] - b[0]) * (a[1] + b[1])]
}, [0, 0, 0])

/** Fills a polygon given in world points. With a point `inside` its solid, only if it faces the viewer. */
function face(ctx, { project, view, sin, cos }, points, style, inside, outlined = true) {
  const flat = points.map(project)
  if (inside) {
    const n = normal(flat), c = project(inside), side = n.reduce((s, v, k) => s + v * (c[k] - flat[0][k]), 0) * n[2]
    if (!(side > 0)) return
  }
  ctx.beginPath()
  for (const [x, y] of flat) ctx.lineTo(x, y)
  ctx.closePath()
  if (style.fill) {
    // ponytail: light by the direction of the face only: full from the front, less from above, least from the side
    const [x, y, z] = normal(points), [nx, nz] = view.right ? [x, z] : [cos * x + sin * z, cos * z - sin * x], sum = nx * nx + y * y + nz * nz
    ctx.fillStyle = shade(style.fill, sum ? (nz * nz + 0.85 * y * y + 0.7 * nx * nx) / sum : 1)
    ctx.fill()
    // Without it the background shines through between two faces.
    if (style.fill.length === 7) stroke(ctx, { line: ctx.fillStyle, lineWidth: 0.6 })
  }
  if (outlined) stroke(ctx, style)
}

// ---- Drawing ----

/** Everything inside the axes of a 3-D chart, and the axes with their labels but without titles. */
export function drawPlot3d(ctx, m, scene, pairs, axes, labels) {
  const { view, swap, at, farX, nearZ, camera, screen } = scene, farZ = 1 - nearZ, [across, upright] = axes, names = scene.names(m)
  const line = (a, b, style) => { ctx.beginPath(); ctx.moveTo(...screen(...a).slice(0, 2)); ctx.lineTo(...screen(...b).slice(0, 2)); stroke(ctx, style) }
  // The floor is where the category axis crosses the values: level under columns, standing beside bars.
  const cats = swap ? upright.isX ? upright : across : across, ground = clamp(cats.at, 0, 1), level = swap ? 0 : ground, stand = swap ? ground : farX
  const plane = (points, style) => { ctx.beginPath(); for (const p of points) ctx.lineTo(...screen(...p).slice(0, 2)); ctx.closePath(); if (style.fill) { ctx.fillStyle = style.fill; ctx.fill() } stroke(ctx, style) }
  const lower = style => {
    plane([[0, level, 0], [1, level, 0], [1, level, 1], [0, level, 1]], style)
    for (const a of axes) if (!a.vertical && a.axis.grid) for (const t of a.ticks) line([t, level, 0], [t, level, 1], a.axis.grid)
    if (names?.grid) for (let k = 0; k <= scene.rows; k++) line([0, level, k / scene.rows], [1, level, k / scene.rows], names.grid)
  }
  const side = style => {
    plane([[stand, 0, 0], [stand, 1, 0], [stand, 1, 1], [stand, 0, 1]], style)
    for (const a of axes) if (a.vertical && a.axis.grid) for (const t of a.ticks) line([stand, t, 0], [stand, t, 1], a.axis.grid)
    if (names?.grid) for (let k = 0; k <= scene.rows; k++) line([stand, 0, k / scene.rows], [stand, 1, k / scene.rows], names.grid)
  }
  ctx.save()
  ctx.lineJoin = 'round'
  plane([[0, 0, farZ], [1, 0, farZ], [1, 1, farZ], [0, 1, farZ]], view.back)
  for (const a of axes) if (a.axis.grid) for (const t of a.ticks) if (a.vertical) line([0, t, farZ], [1, t, farZ], a.axis.grid); else line([t, 0, farZ], [t, 1, farZ], a.axis.grid)
  if (swap) lower(view.side); else side(view.side)

  // Solids stand in rows, categories and layers, so they can be sorted along one axis after the other: the farthest first.
  // ponytail: beyond the limit the rest is left out
  const solids = [], full = () => solids.length >= MAX_SOLIDS, [c, v] = swap ? [1, 0] : [0, 1], limit = at(ground, ground, 0)[v], above = camera[v] > limit
  for (const p of pairs) for (const g of p.groups) {
    /** World point for a place on the category axis, a value and a depth. */
    const point = (t, value, z) => {
      const u = clamp(p.ys.at(value), 0, 1), a = p.x.reverse ? 1 - t : t, b = p.y.reverse ? 1 - u : u
      return swap ? at(b, a, z) : at(a, b, z)
    }
    const add = (a, b, layer, draw) => {
      const gap = k => Math.max(0, Math.min(a[k], b[k]) - camera[k], camera[k] - Math.max(a[k], b[k]))
      // The cut side of an area hides the rest of its slab, so it comes last.
      solids.push(layer === 'cut' ? { key: [gap(2), -1, 0], under: !above, draw } : { key: [gap(2), gap(c), layer ?? gap(v)], under: (a[v] + b[v]) / 2 < limit - 1e-9, draw })
    }
    const row = k => { const [a, b, z] = rowOf(scene, g, k); return names?.reverse ? [1 - b, 1 - a, 1 - z] : [a, b, z] }
    if (g.type === 'barChart') addBars(ctx, scene, g, p, point, row, add, full, labels); else addAreas(ctx, scene, g, p, point, row, add, full, labels, m.blanks)
  }
  solids.sort((a, b) => b.key[0] - a.key[0] || b.key[1] - a.key[1] || b.key[2] - a.key[2])
  for (const s of solids) if (s.under === above) s.draw()
  if (swap) side(view.floor); else lower(view.floor)
  for (const s of solids) if (s.under !== above) s.draw()

  const list = axes.filter(a => !a.axis.hidden).map(a => ({ ...a, on: a.vertical ? t => [a.at, t, nearZ] : t => [t, a.at, nearZ], beside: a.vertical ? t => [a.edge, t, nearZ] : t => [t, a.edge, nearZ], out: a.vertical ? [a.far ? 1 : -1, 0] : [0, a.far ? -1 : 1] }))
  if (names && !names.hidden) {
    const on = z => [1 - farX, level, z], g = pairs[0].groups[0], [a, b] = [on(0), on(1 / scene.rows)].map(q => screen(...q)), widest = g.series.slice(0, 200).reduce((most, s) => Math.max(most, widthOf(ctx, names.font, s.name ?? '')), 0)
    // Names that would overlap are left out.
    const every = Math.ceil(1 / clamp(Math.max(Math.abs(b[1] - a[1]) / (names.font.size * 1.1), Math.abs(b[0] - a[0]) / (widest + 4)), 1e-3, 1))
    list.push({ axis: names, vertical: true, on, beside: on, ticks: Array.from({ length: scene.rows + 1 }, (_, k) => k / scene.rows), out: [screen(...on(0.5))[0] > screen(0.5, 0.5, 0.5)[0] ? 1 : -1, 0.5], items: names.labels === 'none' ? [] : g.series.flatMap((s, k) => k % every ? [] : [{ t: names.reverse ? 1 - (k + 0.5) / scene.rows : (k + 0.5) / scene.rows, lines: [s.name ?? ''] }]) })
  }
  for (const a of list) {
    const { axis, on, beside } = a, [x0, y0] = screen(...on(0)), [x1, y1] = screen(...on(1)), long = Math.hypot(x1 - x0, y1 - y0) || 1
    // Labels and tick marks stand square to the axis, on the side that `out` tells.
    let nx = (y1 - y0) / long, ny = (x0 - x1) / long
    if (nx * a.out[0] + ny * a.out[1] < 0) { nx = -nx; ny = -ny }
    line(on(0), on(1), axis)
    const reach = { out: [0, 4], in: [-4, 0], cross: [-4, 4] }[axis.tick]
    if (reach) {
      ctx.beginPath()
      for (const t of a.ticks) { const [x, y] = screen(...on(t)); ctx.moveTo(x + nx * reach[0], y + ny * reach[0]); ctx.lineTo(x + nx * reach[1], y + ny * reach[1]) }
      stroke(ctx, { ...axis, dash: null })
    }
    const row = axis.font.size * 1.6, sideways = a.vertical || Math.abs(nx) > 0.5
    for (const item of a.items) {
      const [x, y] = screen(...beside(item.t)), angle = a.angle ?? 0
      if (angle || sideways) {
        let t = item.lines.join(' ')
        const most = angle ? a.longest + 1 : a.vertical && a.scale ? Infinity : ctx.canvas.width
        while (t.length > 1 && widthOf(ctx, axis.font, t) > most) t = t.replace(/.…?$/u, '…').replace(/^…$/, '')
        label(ctx, axis.font, t, x + nx * 7, y + ny * 7, angle ? (angle < 0) === ny > 0 ? 'right' : 'left' : nx > 0 ? 'left' : 'right', angle)
      } else item.lines.forEach((t, k) => label(ctx, axis.font, t, x + nx * 5, y + Math.sign(ny) * (5 + (ny < 0 ? item.lines.length - k - 0.5 : k + 0.5) * row)))
    }
  }
  ctx.restore()
}

const ROUND = /^(cylinder|cone)/, POINTED = /^(cone|pyramid)/

function addBars(ctx, scene, g, p, point, row, add, full, labels) {
  const stacked = /stacked/i.test(g.grouping), n = clusterOf(g), slot = 1 / p.xs.count, width = slot / (n + g.gap), low = p.ys.min, high = p.ys.max, base = low > 0 ? low : high < 0 ? high : 0, many = p.xs.count * g.series.length
  // The top of the stack in a category, for shapes that end in a point there, and the furthest one of all.
  const tops = [{}, {}], most = [0, 0]
  for (const spans of g.spans) spans.forEach((s, i) => { if (s) { const k = s[1] < 0 ? 1 : 0; tops[k][i] = Math.max(tops[k][i] ?? 0, Math.abs(s[1])); most[k] = Math.max(most[k], Math.abs(s[1])) } })
  g.series.forEach((s, k) => {
    const [z0, z1, middle] = row(k), shape = s.shape ?? g.shape, corners = ROUND.test(shape) ? many > 500 ? 4 : many > 50 ? 12 : 36 : 4
    g.spans[k].forEach((span, i) => {
      const slotAt = p.xs.slot(i)
      if (!span || slotAt === null || full()) return
      const start = slotAt * slot + width * (g.gap / 2 + (n > 1 ? k : 0)), from = stacked ? span[0] : base, to = span[1], style = s.color(i)
      if (Math.max(from, to) < low || Math.min(from, to) > high) return
      const down = to < 0 ? 1 : 0, end = /ToMax$/.test(shape) ? most[down] : stacked ? tops[down][i] : Math.abs(to)
      const [a, b] = [clamp(from, low, high), clamp(to, low, high)]
      const radius = value => POINTED.test(shape) && end ? clamp(1 - Math.abs(value) / end, 0, 1) : 1
      const ring = (value, r = radius(value)) => Array.from({ length: corners }, (_, j) => {
        const angle = (j + (corners === 4 ? 0.5 : 0)) / corners * 2 * Math.PI, reach = corners === 4 ? Math.SQRT1_2 : 0.5
        return point(start + width * (0.5 + Math.cos(angle) * reach * r), value, middle + (z1 - z0) * Math.sin(angle) * reach * r)
      })
      const v = scene.swap ? 0 : 1, first = ring(a), last = ring(b)
      // A value of zero is a thin plate.
      if (Math.abs(first[0][v] - last[0][v]) < 1e-4) for (const q of last) q[v] += 1e-4
      add(point(start, a, z0), point(start + width, b, z1), undefined, () => {
        const all = [...first, ...last], inside = [0, 1, 2].map(j => all.reduce((sum, q) => sum + q[j], 0) / all.length)
        first.forEach((q, j) => { const next = (j + 1) % corners; face(ctx, scene, [q, first[next], last[next], last[j]], style, inside, corners === 4) })
        face(ctx, scene, first, style, inside)
        face(ctx, scene, last, style, inside)
      })
      const l = labelOf(s, i), text = labelText(l, s, i)
      if (!text) return
      const [x, y] = scene.project(point(start + width / 2, stacked ? (a + b) / 2 : b, stacked ? scene.nearZ ? z1 : z0 : middle)), sign = p.y.reverse !== !!down ? -1 : 1
      labels.push(stacked ? [l, text, x, y] : scene.swap ? [l, text, x + 6 * sign, y, sign > 0 ? 'left' : 'right'] : [l, text, x, y - l.font.size * 0.9 * sign])
    })
  })
}

/** Areas are slabs with a depth, lines ribbons. */
function addAreas(ctx, scene, g, p, point, row, add, full, labels, blanks) {
  const base = p.ys.min > 0 ? p.ys.min : p.ys.max < 0 ? p.ys.max : 0, stacked = /stacked/i.test(g.grouping), camera = scene.camera, higher = camera[scene.swap ? 0 : 1] > 0 ? -1 : 1
  g.series.forEach((s, k) => {
    if (full()) return
    const [z0, z1, middle] = row(k), spots = []
    g.spans[k].forEach((span, i) => {
      const slot = p.xs.slot(i), empty = s.values[i] === null
      if (slot === null || (g.ribbon && empty && blanks === 'span')) return
      spots.push({ t: p.xs.at(slot), i, gap: g.ribbon && empty && blanks !== 'zero', from: stacked && span ? span[0] : base, to: span?.[1] ?? base })
    })
    spots.sort((a, b) => a.t - b.t)
    if (!spots.length) return
    const strip = (a, b, key, layer, style = s) => {
      const quad = [point(a.t, a[key], z0), point(b.t, b[key], z0), point(b.t, b[key], z1), point(a.t, a[key], z1)]
      add(quad[0], quad[2], layer, () => face(ctx, scene, quad, style))
    }
    spots.forEach((b, j) => {
      const a = spots[j - 1]
      if (!a || a.gap || b.gap) return
      if (g.ribbon) { strip(a, b, 'to', 0, s.points.get(b.i) ?? s); return }
      const flip = a.to + b.to < a.from + b.from
      strip(a, b, 'from', higher * (2 * k + (flip ? 1 : 0)))
      strip(a, b, 'to', higher * (2 * k + (flip ? 0 : 1)))
    })
    if (!g.ribbon) {
      for (const e of [spots[0], spots.at(-1)]) {
        const quad = [point(e.t, e.from, z0), point(e.t, e.to, z0), point(e.t, e.to, z1), point(e.t, e.from, z1)]
        add(quad[0], quad[2], -1e9, () => face(ctx, scene, quad, s))
      }
      const cut = scene.nearZ ? z1 : z0, outline = [...spots.map(e => point(e.t, e.to, cut)), ...spots.map(e => point(e.t, e.from, cut)).reverse()]
      add(outline[0], point(0, base, z0 + z1 - cut), 'cut', () => face(ctx, scene, outline, s, point(0, base, middle)))
    }
    for (const e of spots) {
      const l = labelOf(s, e.i), text = s.values[e.i] === null ? '' : labelText(l, s, e.i)
      if (!text) continue
      const [x, y] = scene.project(point(e.t, g.ribbon ? e.to : (e.from + e.to) / 2, g.ribbon ? middle : scene.nearZ ? z1 : z0))
      labels.push(g.ribbon ? [l, text, x, y - l.font.size * 0.9] : [l, text, x, y])
    }
  })
}

/** A pie seen from above at the angle `tilt`: the slices are cut from a disc, `turn` says where the first one starts. */
export function drawPie3d(ctx, m, g, area) {
  const s = g.series.find(s => s.values.some(v => v > 0)), { tilt, turn, height } = m.view
  if (!s) return
  const wide = area.r - area.l, high = area.b - area.t, flat = Math.max(0.01, Math.sin(tilt)), off = i => Math.max(0, s.points.get(i)?.explosion ?? s.explosion) / 100
  const outside = s.values.some((_, i) => { const l = labelOf(s, i); return labelText(l, s, i, 0) && l.position === 'outEnd' }) ? 24 : 2, most = 1 + s.values.reduce((a, _, i) => Math.max(a, off(i)), 0)
  // ponytail: no source says how thick the disc is at 100%; 0.3 of the radius is an estimate
  const thick = 0.3 * (height ?? 1) * Math.cos(tilt), radius = Math.max(1, Math.min((wide / 2 - outside) / most, (high - 2 * outside) / (2 * most * flat + thick))), drop = radius * thick
  const cx = (area.l + area.r) / 2, cy = (area.t + area.b - drop) / 2, sum = s.values.reduce((a, v) => a + Math.max(0, v ?? 0), 0), whole = wholeShares(s.values), slices = [], walls = [], labels = []
  let angle = turn - Math.PI / 2
  s.values.forEach((v, i) => {
    if (!(v > 0)) return
    const from = angle, to = angle += v / sum * 2 * Math.PI, middle = (from + to) / 2, whole = to - from > 2 * Math.PI - 1e-9
    const slice = { i, from, to, middle, style: s.color(i), x: cx + Math.cos(middle) * off(i) * radius, y: cy + Math.sin(middle) * off(i) * radius * flat }
    slices.push(slice)
    // A wall is a stretch of the rim that faces the viewer, or one of the two cuts.
    for (let half = Math.floor(from / Math.PI); half * Math.PI < to; half++) {
      const a = Math.max(from, half * Math.PI), b = Math.min(to, (half + 1) * Math.PI)
      if (half % 2 === 0 && b - a > 1e-9) for (const [p, q] of a < (half + 0.5) * Math.PI && b > (half + 0.5) * Math.PI ? [[a, (half + 0.5) * Math.PI], [(half + 0.5) * Math.PI, b]] : [[a, b]]) walls.push({ slice, depth: Math.sin((p + q) / 2), rim: [p, q] })
    }
    if (!whole && Math.cos(from) < 0) walls.push({ slice, depth: Math.sin(from) / 2, cut: from })
    if (!whole && Math.cos(to) > 0) walls.push({ slice, depth: Math.sin(to) / 2, cut: to })
  })
  ctx.save()
  ctx.lineJoin = 'round'
  const paint = (style, light) => {
    if (style.fill) { ctx.fillStyle = shade(style.fill, light); ctx.fill(); if (style.fill.length === 7) stroke(ctx, { line: ctx.fillStyle, lineWidth: 0.6 }) }
  }
  for (const { slice: { x, y, from, to, style }, rim, cut } of walls.sort((a, b) => a.depth - b.depth)) {
    ctx.beginPath()
    if (rim) {
      ctx.ellipse(x, y, radius, radius * flat, 0, ...rim)
      ctx.ellipse(x, y + drop, radius, radius * flat, 0, rim[1], rim[0], true)
    } else {
      const px = x + Math.cos(cut) * radius, py = y + Math.sin(cut) * radius * flat
      for (const q of [[x, y], [px, py], [px, py + drop], [x, y + drop]]) ctx.lineTo(...q)
    }
    ctx.closePath()
    paint(style, 0.75)
    if (rim) {
      ctx.beginPath()
      ctx.ellipse(x, y + drop, radius, radius * flat, 0, ...rim)
      for (const end of rim) if (end === from || end === to) { const px = x + Math.cos(end) * radius, py = y + Math.sin(end) * radius * flat; ctx.moveTo(px, py); ctx.lineTo(px, py + drop) }
    }
    stroke(ctx, style)
  }
  for (const { i, from, to, middle, style, x, y } of slices) {
    ctx.beginPath()
    if (to - from < 2 * Math.PI - 1e-9) ctx.moveTo(x, y)
    ctx.ellipse(x, y, radius, radius * flat, 0, from, to)
    ctx.closePath()
    paint(style, 1)
    stroke(ctx, style)
    const l = labelOf(s, i), text = labelText(l, s, i, s.values[i] / sum, whole[i])
    if (!text) continue
    const cos = Math.cos(middle), sin = Math.sin(middle), widest = Math.max(...text.split('\n').map(t => widthOf(ctx, l.font, t))), fits = (to - from) * radius * 0.65 > widest
    const beyond = l.position === 'outEnd' || ((l.position ?? 'bestFit') === 'bestFit' && !fits), at = beyond ? radius + 12 : radius * (l.position === 'inEnd' ? 0.8 : 0.6)
    labels.push([l, text, x + cos * at, y + sin * (beyond ? radius * flat + 12 : at * flat) + (beyond && sin > 0 ? drop * sin : 0), beyond && Math.abs(cos) > 0.3 ? cos > 0 ? 'left' : 'right' : 'center'])
  }
  ctx.restore()
  drawLabels(ctx, m, labels)
}
