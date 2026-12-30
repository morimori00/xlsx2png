import { categoryScale, drawTitle, label, textSize, valueScale, widthOf } from './chart.js'
import { seriesColor } from './color.js'
import { readFill, readLine, stroke } from './drawing.js'
import { fillPath } from './fill.js'
import { formatValue } from './format.js'
import { wrap, cssFont } from './text.js'
import { isOn, kid, kids, number } from './xml.js'

const clamp = (n, low, high) => Math.min(high, Math.max(low, n)), rad = degrees => degrees * Math.PI / 180

/** What only surface charts have: the view, the walls and the format of the bands. `node` is the chart type element. */
export function readSurface(node, chart, theme) {
  const view = kid(chart, 'view3D'), num = (name, fallback) => number(kid(view, name)?.attrs.val?.replace('%', ''), fallback)
  const wireframe = isOn(kid(node, 'wireframe') ? kid(node, 'wireframe').attrs.val ?? '1' : '0'), top = node.name === 'surfaceChart'
  const formats = new Map(kids(kid(node, 'bandFmts'), 'bandFmt').map(f => [number(kid(f, 'idx')?.attrs.val, -1), kid(f, 'spPr')]))
  return {
    wireframe,
    // <surfaceChart> is the contour chart: the same surface, seen from above.
    tilt: top ? 90 : clamp(num('rotX', 15), -90, 90), turn: num('rotY', top ? 0 : 20), oblique: !top && isOn(kid(view, 'rAngAx') ? kid(view, 'rAngAx').attrs.val ?? '1' : view ? '0' : '1'),
    perspective: top ? 0 : clamp(num('perspective', 30) / 2, 0, 60), depth: clamp(num('depthPercent', 100), 20, 2000) / 100, height: num('hPercent') && clamp(num('hPercent'), 5, 500) / 100,
    walls: ['floor', 'sideWall', 'backWall'].map(n => { const p = kid(kid(chart, n), 'spPr'); return { fill: readFill(p, theme), ...readLine(kid(p, 'ln'), theme) } }),
    band(i, count) {
      const p = formats.get(i), color = seriesColor(i, theme.colors, count)
      return { fill: wireframe ? null : readFill(p, theme, color), ...readLine(kid(p, 'ln'), theme, wireframe ? color : null, 1), flat: kid(p, 'sp3d')?.attrs.prstMaterial === 'flat' }
    }
  }
}

const parts = (m, g) => {
  const [names, values, depth] = ['catAx', 'valAx', 'serAx'].map(kind => g.axes.map(id => m.axes.get(id)).find(a => a && (a.kind === kind || a.kind === 'dateAx' && kind === 'catAx')) ?? { hidden: true, font: m.font, units: 1 })
  return { names: { ...names, kind: 'catAx' }, values, depth }
}

/** Works out the value axis and the bands between its major units, which the legend lists. */
export function scaleSurface(m, g, area) {
  const { values: axis, names } = parts(m, g), below = m.legend && !m.legend.overlay && /^[bt]$/.test(m.legend.side) ? m.legend.font.size * 1.6 + 5 : 0
  let low = Infinity, high = -Infinity
  for (const s of g.series) for (const v of s.values) { low = Math.min(low, v ?? 0); high = Math.max(high, v ?? 0) }
  const scale = valueScale(axis, low, high, 60 + (area.b - area.t - below) / 5, 0), { ticks, max } = scale
  const levels = ticks.at(-1) < max - (max - scale.min) * 1e-6 ? [...ticks, max] : ticks, code = axis.code ?? g.series.find(s => s.codes.length)?.codes[0] ?? 'General'
  g.text = v => formatValue(v / axis.units, code, m.date1904)
  g.scale = { ...scale, levels: levels.map(scale.at) }
  g.names = categoryScale(names, g.series, m.date1904)
  g.bands = levels.slice(1).map((v, i) => ({ ...g.surface.band(i, levels.length), text: `${g.text(levels[i])}-${g.text(v)}` }))
}

/** The turned box of the chart. `at` gives [right, down] of a point 0..1 in width, height and depth. */
function camera({ turn, tilt, oblique, perspective }, [w, h, d]) {
  const sa = Math.sin(rad(turn)), ca = Math.cos(rad(turn)), sb = Math.sin(rad(tilt)), cb = Math.cos(rad(tilt)), side = ca < 0 ? -1 : 1
  /** Right, up and towards the viewer. */
  const rotate = ([x, y, z]) => { const back = z * ca - x * sa; return [x * ca + z * sa, y * cb + back * sb, y * sb - back * cb] }
  // The field of view is that of a sphere around the box.
  const far = perspective ? Math.hypot(w, h, d) / 2 / Math.sin(rad(perspective)) : 1e6
  return {
    rotate, eye: [far * cb * sa, -far * cb * ca],
    at(x, y, z) {
      const p = [(x - 0.5) * w, (y - 0.5) * h, (z - 0.5) * d]
      if (oblique) return [p[0] * side + p[2] * sa, -p[1] - p[2] * side * sb]
      const [right, up, near] = rotate(p), k = far / (far - near)
      return [right * k, -up * k]
    }
  }
}

// Fitted to pictures of Excel 2007 and 2011: light from the upper right in front, and a small highlight.
const LIGHT = [1, 1, 1].map(v => v / Math.sqrt(3)), HALF = [LIGHT[0], LIGHT[1], LIGHT[2] + 1].map((v, _, a) => v / Math.hypot(...a))
const dot = (a, b) => Math.max(0, a[0] * b[0] + a[1] * b[1] + a[2] * b[2])
function shade(color, normal) {
  const k = 0.4 + 0.74 * dot(normal, LIGHT), shine = 55 * dot(normal, HALF) ** 28
  return '#' + [1, 3, 5].map(i => Math.min(255, Math.round(parseInt(color.slice(i, i + 2), 16) * k + shine)).toString(16).padStart(2, '0')).join('') + color.slice(7)
}

/** The part of a polygon of [x, y, z] points between two heights. */
function slice(points, low, high) {
  const out = []
  points.forEach((p, i) => {
    const q = points[(i + 1) % points.length]
    if (p[1] >= low && p[1] <= high) out.push(p)
    for (const y of p[1] < q[1] ? [low, high] : [high, low]) {
      if ((p[1] - y) * (q[1] - y) < 0) { const u = (y - p[1]) / (q[1] - p[1]); out.push([p[0] + (q[0] - p[0]) * u, y, p[2] + (q[2] - p[2]) * u]) }
    }
  })
  return out
}

function drawFaces(ctx, g, cam, size, point, place) {
  const { levels, at } = g.scale, last = levels.length - 2
  // ponytail: a very fine grid is thinned out, so that the work stays limited
  const most = Math.max(2, Math.min(200, Math.floor(Math.sqrt(1e6 / g.bands.length))))
  const pick = count => { const step = Math.max(1, (count - 1) / (most - 1)); return Array.from({ length: Math.min(count, most) }, (_, i) => Math.round(i * step)) }
  const across = pick(g.names.count), deep = pick(g.series.length), nx = Math.max(1, g.names.count - 1), nz = Math.max(1, g.series.length - 1)
  const grid = deep.map(s => across.map(c => [place.x(c / nx), place.y(at(g.series[s].values[c] ?? 0)), place.z(s / nz)]))
  // From the far cells to the near ones, seen from the eye.
  const order = (list, k, eye, length) => list.slice(1).map((_, i) => i).sort((a, b) => { const off = i => Math.abs((k(list[i]) + k(list[i + 1]) - 1) / 2 * length - eye); return off(b) - off(a) })
  const steps = place.reversed ? levels.map(v => 1 - v).reverse() : levels
  ctx.lineJoin = 'round'
  const polygon = points => { ctx.beginPath(); for (const p of points) ctx.lineTo(...point(...p)) }
  const lines = g.bands.map(() => [])
  for (const s of order(deep, s => place.z(s / nz), cam.eye[1], size[2])) for (const c of order(across, c => place.x(c / nx), cam.eye[0], size[0])) {
    const a = grid[s][c], b = grid[s][c + 1], d = grid[s + 1][c], e = grid[s + 1][c + 1]
    // Of the two ways to fold a cell Excel takes the one that lies higher.
    const up = at(g.series[deep[s]].values[across[c]] ?? 0) + at(g.series[deep[s + 1]].values[across[c + 1]] ?? 0) >= at(g.series[deep[s]].values[across[c + 1]] ?? 0) + at(g.series[deep[s + 1]].values[across[c]] ?? 0)
    // The third side of each triangle is the fold.
    const faces = up ? [[a, b, e], [e, d, a]] : [[d, a, b], [b, e, d]], away = t => Math.hypot(((t[0][0] + t[1][0] + t[2][0]) / 3 - 0.5) * size[0] - cam.eye[0], ((t[0][2] + t[1][2] + t[2][2]) / 3 - 0.5) * size[2] - cam.eye[1])
    for (const face of faces.sort((p, q) => away(q) - away(p))) drawFace(face)
  }
  if (g.surface.wireframe) g.bands.forEach((band, i) => strokeLines(lines[i], band))
  function strokeLines(list, band) {
    ctx.beginPath()
    for (const [p, q] of list) { ctx.moveTo(...point(...p)); ctx.lineTo(...point(...q)) }
    stroke(ctx, band)
  }
  function drawFace(face) {
    const ys = face.map(p => p[1]), min = Math.min(...ys), max = Math.max(...ys), [u, v] = [1, 2].map(i => face[i].map((n, k) => (n - face[0][k]) * size[k]))
    const normal = [u[1] * v[2] - u[2] * v[1], u[2] * v[0] - u[0] * v[2], u[0] * v[1] - u[1] * v[0]], long = Math.hypot(...normal) * Math.sign(normal[1]) || 1
    // What is seen from below is lit from the other side.
    const [o, p, q] = face.map(c => point(...c)), under = ((p[0] - o[0]) * (q[1] - o[1]) - (p[1] - o[1]) * (q[0] - o[0])) * long < 0 ? -1 : 1
    const facing = cam.rotate(normal.map(n => n / long * under))
    for (let i = last; i >= 0; i--) {
      const low = steps[i], high = steps[i + 1], band = g.bands[place.reversed ? last - i : i]
      if (min === max ? min < low || min > high || (min === high && i < last) : low >= max || high <= min) continue
      if (band.fill) {
        polygon(slice(face, low, high))
        ctx.closePath()
        ctx.fillStyle = band.flat ? band.fill : shade(band.fill, facing)
        ctx.fill()
        // Covers the thin gap between neighbours.
        if (ctx.fillStyle.length === 7) { ctx.strokeStyle = ctx.fillStyle; ctx.lineWidth = 1; ctx.stroke() }
      }
      if (!band.line) continue
      const list = [[face[0], face[1]], [face[1], face[2]]].map(pair => slice(pair, low, high)).filter(cut => cut.length > 1)
      const edge = i < last && min !== max ? slice(face, low, high).filter(p => p[1] === high) : []
      if (edge.length === 2) list.push(edge)
      if (g.surface.wireframe) lines[place.reversed ? last - i : i].push(...list)
      else strokeLines(list, band)
    }
  }
}

export function drawSurface(ctx, m, g, area, inner) {
  const { names, values, depth } = parts(m, g), cats = g.names.count, sets = g.series.length
  if (!sets || area.r - area.l < 20 || area.b - area.t < 20) return
  const place = { x: t => names.reverse ? 1 - t : t, y: t => values.reverse ? 1 - t : t, z: t => depth.reverse ? 1 - t : t, reversed: values.reverse }
  const wide = 1, deep = clamp(sets / cats * g.surface.depth, 0.02, 50)
  // Excel does not say how it chooses the height; this comes near to the pictures it was compared with.
  const tall = g.surface.height ?? 0.72 * Math.max(wide, deep) * clamp((area.b - area.t) / (area.r - area.l), 0.2, 1.4), size = [wide, tall, deep]
  const cam = camera(g.surface, size), corners = [0, 1].flatMap(x => [0, 1].flatMap(z => [0, 1].map(y => cam.at(x, y, z))))
  const box = [0, 1].map(i => [Math.min(...corners.map(c => c[i])), Math.max(...corners.map(c => c[i]))])

  // The value axis stands at the left corner, the others lie along the two edges that meet at the near corner.
  const turn = rad(g.surface.turn) + 1e-4, ground = [[0, 0], [1, 0], [1, 1], [0, 1]], least = f => ground.reduce((a, b) => f(b) < f(a) - 1e-9 ? b : a)
  const right = ([x, z]) => (x - 0.5) * wide * Math.cos(turn) + (z - 0.5) * deep * Math.sin(turn), back = ([x, z]) => (z - 0.5) * deep * Math.cos(turn) - (x - 0.5) * wide * Math.sin(turn)
  const left = least(right), near = least(back), beside = right([near[0], 1 - near[1]]) > right(near) ? 1 : -1
  const above = Math.abs(cam.at(0, 1, 0)[1] - cam.at(0, 0, 0)[1]) < tall * 0.1 // seen from above there is no room for the values

  const say = (axis, count, text) => axis.hidden || axis.labels === 'none' ? [] : Array.from({ length: count }, (_, i) => text(i))
  const columns = say(names, cats, i => g.names.text(i)), rows = say(depth, sets, i => g.series[i].name ?? `系列${i + 1}`), marks = above ? [] : say(values, g.scale.ticks.length, i => g.text(g.scale.ticks[i]))
  const widest = (axis, list) => list.reduce((most, t) => Math.max(most, widthOf(ctx, axis.font, t)), 0), line = names.font.size * 1.6
  const limit = (area.r - area.l) * 0.3, rowWidth = Math.min(limit, widest(depth, rows)), markWidth = Math.min(limit, widest(values, marks)), title = axis => axis.title && !axis.hidden ? textSize(ctx, axis.title.text, (area.r - area.l) * 0.8)[1] + 4 : 0

  let scale = 1, x0 = 0, y0 = 0, angle = names.rotation ?? 0, every = 1, folded = columns.map(t => [t]), extent = 0
  const point = (x, y, z) => { const p = cam.at(x, y, z); return [x0 + p[0] * scale, y0 + p[1] * scale] }
  const plot = { ...area }
  for (let pass = 0; pass < 3; pass++) {
    if (!inner) {
      // How far the first (0) and the last (-1) name reach beyond the ends of their axis.
      const half = i => {
        const reach = columns.length ? Math.min(limit, Math.max(...folded.at(i).map(t => widthOf(ctx, names.font, t)))) - 8 : 0
        return !angle ? reach / 2 : (angle < 0) === (i === 0) ? reach * Math.cos(rad(angle)) : 0
      }
      const sides = [Math.max(markWidth && markWidth + 10, half(0)), 0]
      sides[beside > 0 ? 1 : 0] += rowWidth && rowWidth + 10
      sides[1] = Math.max(sides[1], half(-1))
      plot.l = area.l + sides[0] + (above ? 0 : title(values)); plot.r = area.r - sides[1] - title(depth); plot.t = area.t + 4; plot.b = area.b - extent - title(names)
    }
    scale = Math.max(1, Math.min((plot.r - plot.l) / (box[0][1] - box[0][0]), (plot.b - plot.t) / (box[1][1] - box[1][0])))
    x0 = (plot.l + plot.r - (box[0][0] + box[0][1]) * scale) / 2; y0 = (plot.t + plot.b - (box[1][0] + box[1][1]) * scale) / 2
    const slot = Math.abs(point(1, 0, near[1])[0] - point(0, 0, near[1])[0]) / Math.max(1, cats - 1), most = widest(names, columns)
    angle = names.upright ? 90 : names.rotation ?? 0; every = Math.max(1, Math.floor(names.skip ?? 1)); folded = columns.map(t => [t])
    if (!angle && most > slot * every - 2 && names.rotation === null) {
      const lines = columns.map(t => { ctx.font = cssFont({ ...names.font, name: names.font.latin }); return wrap(ctx, t, slot * every - 2) })
      if (lines.every((f, i) => f.length < 4 && f.join('').length >= columns[i].replace(/\s/g, '').length && (f.length === 1 || /\s/.test(columns[i]))) && slot > names.font.size * 2.6) folded = lines
      else angle = -45
    } else if (!angle && most > slot * every) every = Math.ceil((most + 4) / slot)
    if (angle) every = Math.max(every, Math.ceil(line * 0.8 / Math.max(0.1, slot)))
    extent = !columns.length ? 0 : angle ? Math.sin(rad(Math.abs(angle))) * Math.min(most, (area.b - area.t) * 0.4) + Math.cos(rad(angle)) * line / 2 + 6 : Math.max(...folded.map(f => f.length)) * line + 4
  }

  if (m.plot.fill || m.plot.line) {
    ctx.beginPath()
    ctx.rect(area.l, area.t, area.r - area.l, area.b - area.t)
    fillPath(ctx, m.plot.fill, [area.l, area.t, area.r - area.l, area.b - area.t])
    stroke(ctx, m.plot)
  }
  const far = [1 - near[0], 1 - near[1]], path = (...points) => { ctx.beginPath(); for (const p of points) ctx.lineTo(...point(...p)) }
  ;[[[0, 0, 0], [1, 0, 0], [1, 0, 1], [0, 0, 1]], [[far[0], 0, 0], [far[0], 0, 1], [far[0], 1, 1], [far[0], 1, 0]], [[0, 0, far[1]], [1, 0, far[1]], [1, 1, far[1]], [0, 1, far[1]]]].forEach((wall, i) => {
    path(...wall)
    ctx.closePath()
    if (g.surface.walls[i].fill) { ctx.fillStyle = g.surface.walls[i].fill; ctx.fill() }
    stroke(ctx, g.surface.walls[i])
  })
  const heights = g.scale.ticks.map(v => place.y(g.scale.at(v))), columnAt = i => place.x(i / Math.max(1, cats - 1)), rowAt = i => place.z(i / Math.max(1, sets - 1))
  if (values.grid) for (const y of heights) { path([near[0], y, far[1]], [far[0], y, far[1]], [far[0], y, near[1]]); stroke(ctx, values.grid) }
  if (names.grid) for (let i = 0; i < cats; i += every) { path([columnAt(i), 1, far[1]], [columnAt(i), 0, far[1]], [columnAt(i), 0, near[1]]); stroke(ctx, names.grid) }
  if (depth.grid) for (let i = 0; i < sets; i++) { path([far[0], 1, rowAt(i)], [far[0], 0, rowAt(i)], [near[0], 0, rowAt(i)]); stroke(ctx, depth.grid) }

  if (cats > 1 && sets > 1) drawFaces(ctx, g, cam, size, point, place)

  /** An axis line with its tick marks, which point to (dx, dy). */
  const drawAxis = (axis, from, to, spots, dx, dy) => {
    if (axis.hidden) return
    path(from, to)
    if (/^(out|cross)$/.test(axis.tick)) for (const p of spots) { const [x, y] = point(...p); ctx.moveTo(x, y); ctx.lineTo(x + dx * 4, y + dy * 4) }
    stroke(ctx, axis)
  }
  const top = Array.from({ length: Math.ceil(cats / every) }, (_, i) => i * every), cell = i => [columnAt(i), 0, near[1]], row = i => [near[0], 0, rowAt(i)]
  drawAxis(names, [0, 0, near[1]], [1, 0, near[1]], top.map(cell), 0, 1)
  drawAxis(depth, [near[0], 0, 0], [near[0], 0, 1], g.series.map((_, i) => row(i)), beside, 0)
  if (!above) drawAxis(values, [left[0], 0, left[1]], [left[0], 1, left[1]], heights.map(y => [left[0], y, left[1]]), -1, 0)

  if (columns.length) for (const i of top) {
    const [x, y] = point(...cell(i))
    if (angle) label(ctx, names.font, columns[i], x, y + 7, angle < 0 ? 'right' : 'left', angle)
    else folded[i].forEach((t, k) => label(ctx, names.font, t, x, y + 5 + (k + 0.5) * line))
  }
  const [x1, y1] = point(near[0], 0, 0), [x2, y2] = point(near[0], 0, 1), rowStep = Math.max(1, Math.floor(depth.skip ?? Math.ceil(depth.font.size * 4 / 3 / Math.max(0.1, Math.abs(y2 - y1) / Math.max(1, sets - 1)))))
  for (let i = 0; i < rows.length; i += rowStep) { const [x, y] = point(...row(i)); label(ctx, depth.font, rows[i], x + beside * 7, y, beside > 0 ? 'left' : 'right') }
  marks.forEach((t, i) => { const [x, y] = point(left[0], heights[i], left[1]); label(ctx, values.font, t, x - 7, y, 'right') })

  const write = (axis, x, y, angle) => {
    if (!axis.title || axis.hidden) return
    const [tw, th] = textSize(ctx, axis.title.text, (area.r - area.l) * 0.8), turned = axis.title.rotation ?? angle, [w, h] = turned % 180 ? [th, tw + 2] : [tw + 2, th]
    drawTitle(ctx, axis.title, x(w), y(h), w, h, turned)
  }
  const [bottom, low] = [Math.max(point(0, 0, near[1])[1], point(1, 0, near[1])[1]), point(left[0], 0.5, left[1])]
  write(names, w => (point(0, 0, near[1])[0] + point(1, 0, near[1])[0] - w) / 2, () => bottom + extent + 2, 0)
  write(depth, w => beside > 0 ? Math.max(x1, x2) + rowWidth + 12 : Math.min(x1, x2) - rowWidth - 12 - w, h => (y1 + y2 - h) / 2, -90)
  if (!above) write(values, w => low[0] - markWidth - 12 - w, h => low[1] - h / 2, -90)
}
