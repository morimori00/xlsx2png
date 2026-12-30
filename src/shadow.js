// Shadows of shapes, pictures and groups: ECMA-376 Part 1, 20.1.8.40, 20.1.8.45, 20.1.8.49 and 20.1.10.52.
import { shapeColor } from './color.js'
import { drawShape } from './drawing.js'
import { kid, number } from './xml.js'

const TURN = Math.PI / 10800000 // angles are in 1/60000 of a degree
const MAX_LAYER = 4e6 // px; a larger outline is drawn smaller and stretched
const BUDGET = 1e8, OBJECT = 2000 // px for all shadows of a canvas, which get coarser as it runs out, and what drawing an object counts for
const left = new WeakMap() // canvas: what is left of its budget
const clamp = (n, limit) => Math.min(limit, Math.max(-limit, n))

// What the preset shadows add to an outer shadow; the others add nothing. The standard skews shdw3 vertically, surely a slip.
const LEFT = { algn: 'b', kx: 2453400, sy: 50000 }, RIGHT = { ...LEFT, kx: -2453400 }
const PRESETS = {
  shdw3: LEFT, shdw4: RIGHT, shdw7: { ...LEFT, sy: -50000 }, shdw8: { ...RIGHT, sy: -50000 }, shdw9: { algn: 'tl', sx: 75000, sy: 75000 },
  shdw10: { algn: 'br', sx: 125000, sy: 125000 }, shdw11: LEFT, shdw12: RIGHT, shdw15: { ...LEFT, sy: -50000 }, shdw16: { ...RIGHT, sy: -50000 },
  shdw19: { algn: 'b', sy: 50000 }, shdw20: { algn: 'b', sy: -100000 }
}

function readShadow(node, theme, base) {
  const c = node.kids.find(k => k.name.endsWith('Clr')), inner = node.name === 'innerShdw', preset = node.name === 'prstShdw'
  const color = shapeColor(c?.attrs.val === 'phClr' ? { kids: [{ ...c, name: 'srgbClr', attrs: { val: base?.slice(1, 7) } }] } : node, theme.colors)
  if (!color) return []
  const a = { ...node.attrs, ...PRESETS[node.attrs.prst] }, px = v => Math.min(1000, Math.max(0, number(v, 0) / 9525))
  const factor = v => clamp(number(v, 100000) / 100000, 10), slope = v => Math.tan(clamp(number(v, 0) * TURN, 1.5))
  const shadow = { inner, color, blur: px(a.blurRad), dist: px(a.dist), dir: number(a.dir, 0) * TURN,
    sx: factor(a.sx), sy: factor(a.sy), kx: slope(a.kx), ky: slope(a.ky), align: a.algn ?? 'b', turns: !preset && !/^(0|false)$/.test(a.rotWithShape) }
  const more = preset && { shdw13: { dist: 2 * shadow.dist }, shdw17: { dir: shadow.dir + Math.PI }, shdw18: { dir: shadow.dir + Math.PI } }[a.prst]
  if (!more) return [shadow]
  const lighter = [1, 3, 5].map(i => Math.min(255, parseInt(color.slice(i, i + 2), 16) + 102).toString(16).padStart(2, '0')).join('')
  return [{ ...shadow, ...more, color: `#${lighter}${color.slice(7)}` }, shadow]
}

/** Shadows of the shape properties `props`, else of the theme's effect style that `ref` (effectRef) names; back to front. */
export function readShadows(props, ref, theme) {
  const own = kid(props, 'effectLst'), list = own ?? kid(theme.effects[number(ref?.attrs.idx, 0) - 1], 'effectLst')
  const base = own ? null : shapeColor(ref, theme.colors)
  return ['prstShdw', 'outerShdw', 'innerShdw'].flatMap(name => { const node = kid(list, name); return node ? readShadow(node, theme, base) : [] })
}

/** What casts the shadow: a shape as it is, text included. An inner shadow looks only at the fill, and lies below the line. */
const caster = (s, inner) => ({ ...s, shadows: [], kids: s.kids?.map(k => caster(k, inner)), ...inner && { text: [], line: null } })

/** How much there is to draw, in objects. */
const weight = s => (s.kids ?? []).reduce((sum, k) => sum + weight(k), 1 + (s.text ?? []).reduce((sum, { runs }) => sum + runs.reduce((n, r) => n + r.text.length, 0), 0) / 50)

const blank = (ctx, w, h) => new ctx.canvas.constructor(w, h).getContext('2d')

/** [left, top, right, bottom] of what `paint` draws, in px of the canvas. */
function extent(ctx, paint) {
  const probe = blank(ctx, 1, 1), box = [Infinity, Infinity, -Infinity, -Infinity]
  let pad = 1
  const add = (...points) => {
    const { a, b, c, d, e, f } = probe.getTransform()
    for (let i = 0; i + 1 < points.length; i += 2) {
      const x = a * points[i] + c * points[i + 1] + e, y = b * points[i] + d * points[i + 1] + f
      box[0] = Math.min(box[0], x); box[1] = Math.min(box[1], y); box[2] = Math.max(box[2], x); box[3] = Math.max(box[3], y)
    }
  }
  const rect = (x, y, w, h) => add(x, y, x + w, y, x, y + h, x + w, y + h), round = (x, y, rx, ry) => rect(x - rx, y - ry, 2 * rx, 2 * ry)
  const note = {
    moveTo: add, lineTo: add, quadraticCurveTo: add, bezierCurveTo: add, rect, roundRect: rect, fillRect: rect, strokeRect: rect, ellipse: round,
    arc: (x, y, r) => round(x, y, r, r), drawImage: (image, ...at) => rect(...at.slice(-4)),
    fillText: (text, x, y) => { const m = probe.measureText(text); round(x, y, m.width, m.fontBoundingBoxAscent + m.fontBoundingBoxDescent) },
    stroke: () => { const { a, b, c, d } = probe.getTransform(); pad = Math.max(pad, probe.lineWidth * 5 * Math.hypot(a, b, c, d)) } // 5: pointed corners
  }
  paint(new Proxy(probe, {
    get: (_, name) => typeof probe[name] === 'function' ? (...args) => { note[name]?.(...args); return probe[name](...args) } : probe[name],
    set: (_, name, value) => { probe[name] = value; return true }
  }))
  return [box[0] - pad, box[1] - pad, box[2] + pad, box[3] + pad]
}

/** Draws on a canvas of its own, `grow` px larger all round, but no more than can matter within `reach` px around `ctx`: { on, x, y, w, h, k }, or null for nothing. */
function layer(ctx, grow, reach, detail, max, paint) {
  const [l, t, r, b] = extent(ctx, paint), { width, height } = ctx.canvas
  const x = Math.floor(Math.max(l - grow, -reach)), y = Math.floor(Math.max(t - grow, -reach))
  const w = Math.ceil(Math.min(r + grow, width + reach)) - x, h = Math.ceil(Math.min(b + grow, height + reach)) - y
  if (!(w > 0 && h > 0)) return null
  const k = Math.min(1, Math.sqrt(max / (w * h)), detail), on = blank(ctx, Math.ceil(w * k), Math.ceil(h * k))
  on.scale(k, k)
  on.translate(-x, -y)
  paint(on)
  return { on, x, y, w: on.canvas.width / k, h: on.canvas.height / k, k }
}

/** A canvas with only the blurred shadow of another one, moved by x and y. */
function cast({ canvas }, color, sigma, x, y) {
  const { width, height } = canvas, on = blank({ canvas }, width, height), away = 2 * width + Math.abs(x) // the canvas itself stays outside
  on.shadowColor = color
  on.shadowBlur = 2 * sigma
  on.shadowOffsetX = away
  on.drawImage(canvas, x - away, y)
  on.shadowColor = 'transparent'
  return on
}

/** Draws the outer or the inner shadows of `s`, whose box is 0, 0, w, h on `ctx`, turned and scaled but not flipped. */
export function drawShadows(ctx, s, w, h, inner) {
  for (const shadow of s.shadows ?? []) {
    if (shadow.inner !== inner) continue
    const { color, blur, dist, dir, sx, sy, kx, ky, align, turns } = shadow
    const budget = (left.get(ctx.canvas) ?? BUDGET) - weight(s) * OBJECT, max = Math.min(MAX_LAYER, budget / 10)
    if (max < 100) return
    // As in Excel, a shadow that turns with the shape is flipped with it too.
    const fx = s.flipH && (inner || turns) ? -1 : 1, fy = s.flipV && (inner || turns) ? -1 : 1
    const { a, b, c, d, e, f } = ctx.getTransform(), scale = Math.hypot(a, b), turn = Math.atan2(b, a), cos = Math.abs(Math.cos(turn)), sin = Math.abs(Math.sin(turn))
    const sigma = blur * scale / 3, shape = { ...caster(s, inner), rotation: 0 }
    const paint = on => {
      // Aligned in the box of the shape, or in the one around the turned shape if the shadow does not turn with it.
      const place = (w, h) => {
        const ox = /l$/.test(align) ? -w / 2 : /^[tb]?r$/.test(align) ? w / 2 : 0, oy = /^t/.test(align) ? -h / 2 : /^b/.test(align) ? h / 2 : 0
        on.translate(ox + dist * Math.cos(dir), oy + dist * Math.sin(dir))
        on.transform(sx, ky, kx, sy, 0, 0)
        on.translate(-ox, -oy)
      }
      on.translate(a * w / 2 + c * h / 2 + e, b * w / 2 + d * h / 2 + f)
      on.scale(scale, scale)
      if (!inner && !turns) place(w * cos + h * sin, w * sin + h * cos)
      on.rotate(turn)
      if (!inner && turns) { on.scale(fx, fy); place(w, h); on.scale(fx, fy) }
      on.translate(-w / 2, -h / 2)
      drawShape(on, shape, 0, 0, w, h)
    }
    const from = layer(ctx, inner ? 0 : 3 * sigma, 3 * sigma + dist * scale, inner ? 1 : 8 / sigma, max, paint) // a wide blur needs few pixels
    if (!from) continue
    // Excel for Mac 16.94 puts an inner shadow on the side of the shape that `dir` points to: what has none moves the other way.
    const { on, k } = from, move = inner ? -dist * scale * k : 0, mx = move * Math.cos(dir) * fx, my = move * Math.sin(dir) * fy
    left.set(ctx.canvas, budget - on.canvas.width * on.canvas.height)
    const out = cast(on, inner ? '#000000' : color, sigma * k, mx * Math.cos(turn) - my * Math.sin(turn), mx * Math.sin(turn) + my * Math.cos(turn))
    if (inner) { // the colour where the moved, blurred fill is not, but the shape is
      out.globalCompositeOperation = 'source-out'
      out.fillStyle = color
      out.fillRect(0, 0, on.canvas.width, on.canvas.height)
      out.globalCompositeOperation = 'destination-in'
      out.drawImage(on.canvas, 0, 0)
    }
    ctx.save()
    ctx.setTransform(1, 0, 0, 1, 0, 0)
    ctx.drawImage(out.canvas, from.x, from.y, from.w, from.h)
    ctx.restore()
    for (const { canvas } of [on, out]) canvas.width = canvas.height = 1 // the garbage collector comes too late for many of them
  }
}
