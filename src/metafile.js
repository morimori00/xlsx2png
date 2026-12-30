import { cssFont, drawLines } from './text.js'

// Windows metafiles: a list of GDI calls. Offsets and codes are those of [MS-EMF] and [MS-WMF]; the numbers in the tables below are record types.

/** What the metafiles of one sheet may cost in total: about one per record, point, 1000 px of outline or 10000 px of area. */
export const metafileBudget = () => ({ left: 3e6 })

const MAX_SIDE = 32767, FAR = 1e6, NONE = [] // px of a bitmap; largest coordinate; no clipping
const IDENTITY = [1, 0, 0, 1, 0, 0]
/** The transform that does a, then b. */
const chain = (a, b) => [a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3], a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3], a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5]]
const scaleOf = m => Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2]))
const rgb = (r, g, b) => `rgb(${r}, ${g}, ${b})`
const color = (v, o) => rgb(v.getUint8(o), v.getUint8(o + 1), v.getUint8(o + 2))

/** [type, view of the whole record] of every record up to the end marker or the first bad size. */
function* records(bytes, wmf) {
  const all = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  for (let p = wmf ? wmf.start : 0; p + (wmf ? 6 : 8) <= bytes.length;) {
    const type = wmf ? all.getUint16(p + 4, true) : all.getUint32(p, true), size = wmf ? all.getUint32(p, true) * 2 : all.getUint32(p + 4, true)
    if (type === (wmf ? 0 : 14) || size < (wmf ? 6 : 8) || p + size > bytes.length) return
    yield [type, new DataView(bytes.buffer, bytes.byteOffset + p, size)]
    p += size
  }
}

// ---- Objects: { pen }, { brush } or { font }, as they are put into the state when selected ----

const solid = value => ({ brush: { color: value } })
const plainPen = value => ({ pen: { color: value, width: 0, style: 0 } })
const stockFont = { font: { name: 'Arial', height: -13, angle: 0, charset: 0 } }
const STOCK = [solid('#ffffff'), solid('#c0c0c0'), solid('#808080'), solid('#404040'), solid('#000000'), { brush: null }, plainPen('#ffffff'), plainPen('#000000'), { pen: null },
  undefined, stockFont, stockFont, stockFont, stockFont, stockFont, undefined, stockFont, stockFont, solid('#ffffff'), plainPen('#000000')]

const makePen = (style, width, value, lengths = []) => ({ pen: (style & 15) === 5 ? null : { style, width: Math.abs(width), color: value, lengths } })
const makeBrush = (style, value, hatch) => style === 0 || style === 2 && hatch > 5 ? solid(value) : { brush: style === 2 ? { color: value, hatch } : null }

const CHARSETS = { 77: 'macintosh', 128: 'shift_jis', 129: 'euc-kr', 134: 'gbk', 136: 'big5', 161: 'windows-1253', 162: 'windows-1254', 163: 'windows-1258', 177: 'windows-1255', 178: 'windows-1256', 186: 'windows-1257', 204: 'windows-1251', 222: 'windows-874', 238: 'windows-1250' }
const decoder = charset => { try { return new TextDecoder(CHARSETS[charset] ?? 'windows-1252') } catch { return new TextDecoder() } } // some platforms lack code pages
const bytesOf = (v, o, n) => new Uint8Array(v.buffer, v.byteOffset + o, Math.max(0, Math.min(n, v.byteLength - o)))

function makeFont(v, wmf) {
  const o = wmf ? 6 : 12, step = wmf ? 2 : 4, get = i => wmf ? v.getInt16(o + i * 2, true) : v.getInt32(o + i * 4, true), flags = o + 5 * step
  const charset = v.getUint8(flags + 3), name = bytesOf(v, flags + 8, wmf ? 32 : 64)
  return { font: {
    name: (wmf ? decoder(charset) : new TextDecoder('utf-16le')).decode(name).split('\0')[0].replace(/^@/, '') || 'Arial',
    height: get(0) || -16, angle: get(2) / 10, bold: get(4) >= 600, italic: v.getUint8(flags) > 0, underline: v.getUint8(flags + 1) > 0, strike: v.getUint8(flags + 2) > 0, charset
  } }
}

/**
 * Canvas with the pixels of a device-independent bitmap, or null. Without `bits` they follow the header.
 * `colors` replace the colour table, `alpha`: the pixels are premultiplied, `clear`: [r, g, b] that is transparent.
 */
function readDib(v, head, bits, usage, createCanvas, spend, { colors, alpha, clear } = {}) {
  const size = v.getUint32(head, true), core = size === 12
  const w = core ? v.getUint16(head + 4, true) : v.getInt32(head + 4, true), high = core ? v.getUint16(head + 6, true) : v.getInt32(head + 8, true), h = Math.abs(high)
  const depth = v.getUint16(head + (core ? 10 : 14), true), packing = core ? 0 : v.getUint32(head + 16, true), used = core ? 0 : v.getUint32(head + 32, true)
  // ponytail: no run-length, JPEG or PNG packing, no colours from a palette
  if (!(w > 0 && w <= MAX_SIDE && h > 0 && h <= MAX_SIDE) || ![1, 4, 8, 16, 24, 32].includes(depth) || packing && packing !== 3 || usage && depth <= 8 && !colors) return null
  const entry = core ? 3 : 4, count = depth <= 8 ? Math.min(used || 256, 1 << depth) : used, table = head + size + (packing === 3 && size === 40 ? 12 : 0)
  bits ??= table + count * (usage === 1 ? 2 : entry)
  const data = bytesOf(v, bits, Infinity), stride = (w * depth + 31 >> 5) * 4
  if (data.length < stride * h || !spend(w * h / 20)) return null
  const palette = depth > 8 ? null : colors ?? Array.from({ length: count }, (_, i) => [2, 1, 0].map(k => v.getUint8(table + i * entry + k)))
  const masks = packing === 3 ? [0, 4, 8].map(o => v.getUint32(head + 40 + o, true)) : depth === 16 ? [0x7c00, 0x3e0, 0x1f] : [0xff0000, 0xff00, 0xff]
  const parts = masks.map(mask => { const shift = mask ? 31 - Math.clz32(mask & -mask) : 0; return [mask, shift, 255 / (mask >>> shift || 1)] })
  const canvas = createCanvas(w, h), ctx = canvas.getContext('2d'), image = ctx.createImageData(w, h), out = image.data
  for (let y = 0; y < h; y++) {
    for (let x = 0, p = (high > 0 ? h - 1 - y : y) * w * 4, from = y * stride; x < w; x++, p += 4) {
      out[p + 3] = 255
      if (palette) {
        const bit = x * depth, c = palette[data[from + (bit >> 3)] >> 8 - depth - (bit & 7) & (1 << depth) - 1]
        if (c) { out[p] = c[0]; out[p + 1] = c[1]; out[p + 2] = c[2] }
      } else {
        const i = from + x * (depth >> 3), value = data[i] | data[i + 1] << 8 | (depth > 16 ? data[i + 2] << 16 : 0) | (depth > 24 ? data[i + 3] << 24 : 0)
        for (let k = 0; k < 3; k++) out[p + k] = ((value & parts[k][0]) >>> parts[k][1]) * parts[k][2]
        if (alpha && depth === 32) { const a = out[p + 3] = data[i + 3]; for (let k = 0; a && k < 3; k++) out[p + k] = out[p + k] * 255 / a }
      }
      if (clear && out[p] === clear[0] && out[p + 1] === clear[1] && out[p + 2] === clear[2]) out[p + 3] = 0
    }
  }
  ctx.putImageData(image, 0, 0)
  return canvas
}

// ---- Drawing ----

// Raster operations that a canvas has too; those with a bitmap are exact where one side is black or white, as for masks.
const PEN_OP = { 7: 'difference', 9: 'multiply', 15: 'lighter' }
const COPY = 0xcc0020, BITMAP_OP = { 0x8800c6: 'multiply', 0xee0086: 'lighter', 0x660046: 'difference', 0x5a0049: 'difference' }
// Dashes and gaps by pen style, in px for thin pens and in line widths for geometric ones.
const THIN = [, [18, 6], [3, 3], [9, 6, 3, 6], [9, 3, 3, 3, 3, 3], , , , [1, 1]], WIDE = [, [3, 1], [1, 1], [3, 1, 1, 1], [3, 1, 1, 1, 1, 1]]
const HATCH = [(x, y) => y === 3, x => x === 4, (x, y) => x === y, (x, y) => x + y === 7, (x, y) => x === 4 || y === 3, (x, y) => x === y || x + y === 7]
const UNITS = { 2: 10, 3: 100, 4: 100 / 25.4, 5: 1000 / 25.4, 6: 1440 / 25.4 } // units per mm of the map modes with a fixed scale

/** The GDI calls, drawn on `ctx` in a box of w x h px. `frame`: [x, y, w, h] of that box in the px of the recording device. */
function device(ctx, w, h, { frame, perMm, window }, wmf, createCanvas, budget) {
  const spend = n => (budget.left -= n || 0) >= 0, { a, b, c, d } = ctx.getTransform(), zoom = Math.abs(a * d - b * c)
  let dc = {
    ...STOCK[0], ...STOCK[7], ...stockFont, text: rgb(0, 0, 0), back: rgb(255, 255, 255), opaque: true, align: 0, rule: 'evenodd', op: 13, miter: 10, clockwise: false, clip: NONE,
    world: IDENTITY, mode: wmf ? 8 : 1, pos: [0, 0], origin: window.slice(0, 2), extent: window.slice(2), viewOrigin: [0, 0], view: wmf ? frame.slice(2) : [1, 1]
  }
  let path = null, last = null, fresh = true, applied = NONE, m = IDENTITY, out // path: open since BEGINPATH; last: closed by ENDPATH; out: being built
  const stack = []

  /** Scale of the page: device px per unit. */
  const page = () => {
    if (UNITS[dc.mode]) return [perMm[0] / UNITS[dc.mode], -perMm[1] / UNITS[dc.mode]]
    if (dc.mode < 7) return [1, 1]
    const s = [0, 1].map(i => dc.view[i] / (dc.extent[i] || 1)), low = Math.min(...s.map(Math.abs))
    return dc.mode === 7 ? s.map(n => Math.sign(n) * low) : s
  }
  /** Units to px of the box. */
  const matrix = () => {
    const s = page(), k = [w / frame[2], h / frame[3]], shift = [0, 1].map(i => (dc.viewOrigin[i] - dc.origin[i] * s[i] - frame[i]) * k[i])
    m = chain(dc.world, [s[0] * k[0], 0, 0, s[1] * k[1], ...shift])
  }
  const near = n => Math.max(-FAR, Math.min(FAR, n)) || 0
  const at = (x, y) => [near(m[0] * x + m[2] * y + m[4]), near(m[1] * x + m[3] * y + m[5])]

  // A path is a flat list of 'M' x y, 'L' x y, 'C' and 6 numbers, or 'Z', in px of the box.
  const move = (x, y) => { out.push('M', ...at(x, y)) }
  const line = (x, y) => { out.push('L', ...at(x, y)) }
  const curve = (...p) => { out.push('C', ...at(p[0], p[1]), ...at(p[2], p[3]), ...at(p[4], p[5])) }
  const close = () => { out.push('Z') }
  const trace = p => {
    ctx.beginPath()
    for (let i = 0; i < p.length;) {
      const op = p[i++]
      if (op === 'M') ctx.moveTo(p[i++], p[i++])
      else if (op === 'L') ctx.lineTo(p[i++], p[i++])
      else if (op === 'C') ctx.bezierCurveTo(p[i++], p[i++], p[i++], p[i++], p[i++], p[i++])
      else ctx.closePath()
    }
  }
  const box = (l, t, r, b) => { move(l, t); line(r, t); line(r, b); line(l, b); close() }
  const build = steps => { matrix(); out = []; steps(); return out }
  const within = draw => { ctx.save(); try { draw() } finally { ctx.restore() } }

  function applyClip() {
    if (applied === dc.clip) return
    ctx.restore()
    ctx.save()
    applied = dc.clip
    for (const c of applied) { spend(c.path.length + w * h * zoom / 1e5); trace(c.path); ctx.clip(c.rule) }
  }
  function clip(shape, mode, rule = 'nonzero') {
    const { clip } = dc
    spend(clip.length + (shape?.length ?? 0) + (mode === 2 ? clip[0]?.path.length ?? 0 : 0))
    if (mode === 5) dc.clip = shape ? [{ path: shape, rule }] : NONE
    else if (mode === 1) dc.clip = [...clip, { path: shape, rule }]
    else if (mode === 4) dc.clip = [...clip, { path: ['M', -FAR, -FAR, 'L', FAR, -FAR, 'L', FAR, FAR, 'L', -FAR, FAR, 'Z', ...shape], rule: 'evenodd' }]
    else if (clip.length === 1) dc.clip = [{ path: [...clip[0].path, ...shape], rule: 'nonzero' }] // ponytail: a union only with one other shape
  }

  function fillStyle({ color, hatch, tile }) {
    if (hatch === undefined && !tile) return color
    let canvas
    if (tile) canvas = tile(dc)
    else if (spend(50)) {
      canvas = createCanvas(8, 8)
      const small = canvas.getContext('2d')
      if (dc.opaque) { small.fillStyle = dc.back; small.fillRect(0, 0, 8, 8) }
      small.fillStyle = color
      for (let i = 0; i < 64; i++) if (HATCH[hatch](i & 7, i >> 3)) small.fillRect(i & 7, i >> 3, 1, 1)
    }
    return canvas ? ctx.createPattern(canvas, 'repeat') : '#00000000'
  }

  function paint(p, brush, pen, op = PEN_OP[dc.op]) {
    let x, y, l = Infinity, t = Infinity, r = -Infinity, b = -Infinity, length = 0
    for (let i = 0; i < p.length;) {
      if (typeof p[i] === 'string') { i++; continue }
      const [nx, ny] = [p[i++], p[i++]]
      length += Math.abs(nx - (x ?? nx)) + Math.abs(ny - (y ?? ny))
      x = nx; y = ny
      l = Math.min(l, x); t = Math.min(t, y); r = Math.max(r, x); b = Math.max(b, y)
    }
    const scale = scaleOf(m), wide = pen ? Math.min(FAR, Math.max(1, (pen.style & 0x10000 || !pen.fixed) ? pen.width * scale : 1)) : 0, kind = pen?.style & 15
    const lengths = kind === 7 ? pen.lengths.map(n => n * (pen.style & 0x10000 ? scale : 1)) : pen?.style & 0x10000 ? WIDE[kind]?.map(n => n * wide) : wide < 1.5 ? THIN[kind] : null
    const dash = lengths?.reduce((sum, n) => sum + n, 0) >= 1 ? lengths : []
    const area = Math.min(w, r - l + wide) * Math.min(h, b - t + wide)
    if (dc.op === 11 || !p.length || !spend(p.length / 3 + area * zoom / 1e4 + length * Math.sqrt(zoom) / (dash.length ? 20 : 1000) + Math.min(length, FAR) * wide * zoom / 3e4)) return
    applyClip()
    ctx.globalCompositeOperation = op ?? 'source-over'
    ctx.imageSmoothingEnabled = false
    if (brush) {
      trace(p)
      ctx.fillStyle = fillStyle(brush)
      ctx.fill(dc.rule)
    }
    if (pen) within(() => {
      ctx.translate(0.5, 0.5) // a line at x covers the pixel x, not half of two
      trace(p)
      ctx.lineWidth = wide
      ctx.lineCap = dash === THIN[kind] ? 'butt' : ['round', 'square', 'butt'][pen.style >> 8 & 3] ?? 'round'
      ctx.lineJoin = ['round', 'bevel', 'miter'][pen.style >> 12 & 3] ?? 'round'
      ctx.miterLimit = dc.miter
      if (dash.length && dc.opaque && !pen.fixed) { ctx.strokeStyle = dc.back; ctx.stroke() }
      ctx.strokeStyle = pen.color
      ctx.setLineDash(dash)
      ctx.stroke()
    })
  }

  /** Draws what `steps` builds, or adds it to the open path. */
  function shape(steps, fill = true) {
    const p = build(steps)
    if (path) { spend(p.length / 3); for (const n of p) path.push(n); fresh = true } else paint(p, fill && dc.brush, dc.pen)
  }
  /** Lines and curves that go on from the current position. */
  function join(end, steps) {
    const start = fresh || !path
    shape(() => { if (start) move(...dc.pos); steps() }, false)
    fresh = false
    dc.pos = end
  }

  /** Arc from angle a to b, in radians with y down, begun by `first`. */
  function arc(cx, cy, rx, ry, a, b, first) {
    const n = Math.max(1, Math.ceil(Math.abs(b - a) / (Math.PI / 2) - 1e-9)), step = (b - a) / n, k = 4 / 3 * Math.tan(step / 4)
    first(cx + rx * Math.cos(a), cy + ry * Math.sin(a))
    for (let i = 0; i < n; i++) {
      const [c0, s0, c1, s1] = [Math.cos(a), Math.sin(a), Math.cos(a += step), Math.sin(a)]
      curve(cx + rx * (c0 - k * s0), cy + ry * (s0 + k * c0), cx + rx * (c1 + k * s1), cy + ry * (s1 - k * c1), cx + rx * c1, cy + ry * s1)
    }
  }
  /** The box as drawn: in WMF records the right and bottom edges are left out, and some pens stay inside. */
  function edges([l, t, r, b]) {
    const [x, y] = [Math.sign(r - l), Math.sign(b - t)], inset = (dc.pen?.style & 15) === 6 ? dc.pen.width / 2 : 0
    matrix()
    if (wmf) { r -= x / (Math.abs(m[0]) || 1); b -= y / (Math.abs(m[3]) || 1) }
    return [l + x * inset, t + y * inset, r - x * inset, b - y * inset]
  }

  const setExtent = (key, [x, y]) => { if (x && y) dc[key] = [x, y] }
  const api = {
    get dc() { return dc },
    spend, clip,
    end: () => { ctx.restore() },
    save: () => { if (stack.length < 1e4) stack.push({ ...dc }) },
    restore: n => { const i = n < 0 ? stack.length + n : n - 1; if (stack[i]) { dc = stack[i]; stack.length = i } },
    window: value => setExtent('extent', value), view: value => setExtent('view', value),
    transform: (value, mode) => {
      if (mode === 1) dc.world = IDENTITY
      else if (value.every(Number.isFinite)) dc.world = mode === 2 ? chain(value, dc.world) : mode === 3 ? chain(dc.world, value) : value
    },

    moveTo: (x, y) => { dc.pos = [x, y]; fresh = true },
    /** p: x, y, x, y, ... `mode`: 'polygon' | 'polyline' | 'bezier'; `on`: from the current position. */
    poly: (lists, mode, on) => {
      const steps = () => {
        for (const p of lists) {
          if (!on && p.length) move(p[0], p[1])
          if (mode === 'bezier') for (let i = on ? 0 : 2; i + 5 < p.length; i += 6) curve(...p.slice(i, i + 6))
          else for (let i = on ? 0 : 2; i + 1 < p.length; i += 2) line(p[i], p[i + 1])
          if (mode === 'polygon' && p.length) close()
        }
      }
      if (on && lists[0].length) join(lists[0].slice(-2), steps)
      else if (!on) shape(steps, mode === 'polygon')
    },
    polyDraw: (p, types) => join(p.slice(-2), () => {
      for (let i = 0; i < types.length; i++) {
        const kind = types[i] & 6, at = i * 2
        if (kind === 6) move(p[at], p[at + 1])
        else if (kind === 2) line(p[at], p[at + 1])
        else if (kind === 4 && i + 2 < types.length) { curve(...p.slice(at, at + 6)); i += 2 }
        if (types[i] & 1) close()
      }
    }),
    rectangle: at => shape(() => box(...edges(at))),
    roundRect: (at, cw, ch) => {
      const [l, t, r, b] = edges(at), q = Math.PI / 2, x = Math.sign(r - l) * Math.min(Math.abs(cw), Math.abs(r - l)) / 2, y = Math.sign(b - t) * Math.min(Math.abs(ch), Math.abs(b - t)) / 2
      shape(() => { arc(l + x, t + y, x, y, 2 * q, 3 * q, move); arc(r - x, t + y, x, y, 3 * q, 4 * q, line); arc(r - x, b - y, x, y, 0, q, line); arc(l + x, b - y, x, y, q, 2 * q, line); close() })
    },
    /** kind: 'ellipse' | 'arc' | 'arcTo' | 'chord' | 'pie'; from and to give the angles of its ends, counterclockwise: on screen in a WMF, before the axes are flipped in an EMF. */
    ellipse: (at, kind, from, to) => {
      const [l, t, r, b] = edges(at), cx = (l + r) / 2, cy = (t + b) / 2, rx = Math.abs(r - l) / 2, ry = Math.abs(b - t) / 2, turn = 2 * Math.PI
      const angle = p => Math.atan2((p[1] - cy) / (ry || 1), (p[0] - cx) / (rx || 1)), [sx, sy] = page(), way = (Boolean(wmf) && sx * sy < 0) === dc.clockwise ? -1 : 1
      const start = from ? angle(from) : 0, stop = start + way * (from && ((angle(to) - start) * way % turn + turn) % turn || turn)
      if (kind === 'arcTo') return join([cx + rx * Math.cos(stop), cy + ry * Math.sin(stop)], () => arc(cx, cy, rx, ry, start, stop, line))
      shape(() => {
        if (kind === 'pie') move(cx, cy)
        arc(cx, cy, rx, ry, start, stop, kind === 'pie' ? line : move)
        if (kind !== 'arc') close()
      }, kind !== 'arc')
    },
    angleArc: (cx, cy, r, start, sweep) => {
      if (!Number.isFinite(start) || !Number.isFinite(sweep)) return
      const a = -start * Math.PI / 180, b = a - Math.max(-360, Math.min(360, sweep)) * Math.PI / 180
      join([cx + r * Math.cos(b), cy + r * Math.sin(b)], () => arc(cx, cy, r, r, a, b, line))
    },

    beginPath: () => { path = []; fresh = true },
    endPath: () => { last = path ?? last; path = null; fresh = true },
    abortPath: () => { last = path = null },
    closeFigure: () => { if (path?.length) path.push('Z'); fresh = true },
    paintPath: (fill, line) => { matrix(); if (last) paint(last, fill && dc.brush, line && dc.pen); last = null },
    clipPath: mode => { if (last) clip(last, mode, dc.rule); last = null },

    paint, rects: list => build(() => { for (const r of list) box(...r) }),
    pixel: (x, y, value) => { matrix(); const [px, py] = at(x, y); paint(['M', px, py, 'L', px + 1, py, 'L', px + 1, py + 1, 'L', px, py + 1, 'Z'], { color: value }, null) },
    gradient: ([x, y, first], [x2, y2, last], vertical) => {
      const p = api.rects([[x, y, x2, y2]]), fill = ctx.createLinearGradient(...at(x, y), ...(vertical ? at(x, y2) : at(x2, y)))
      fill.addColorStop(0, first)
      fill.addColorStop(1, last)
      paint(p, { color: fill }, null, null)
    },
    /** A bitmap, or without one a rectangle in the brush. dst: [x, y, w, h], which can be negative; src the same in the bitmap. */
    blit: (image, src, [x, y, dw, dh], rop, opacity = 1) => {
      const area = api.rects([[x, y, x + dw, y + dh]])
      if (rop === 0xaa0029 || !dw || !dh) return
      if (!image) {
        const brush = { 0x42: { color: '#000000' }, 0xff0062: { color: '#ffffff' }, 0x550009: { color: '#ffffff' }, 0xf00021: dc.brush, 0x5a0049: dc.brush }[rop]
        return brush && paint(area, brush, null, rop === 0x550009 ? 'difference' : BITMAP_OP[rop] ?? null)
      }
      if (!spend(Math.min(w * h, Math.abs(dw * dh) * scaleOf(m) ** 2) * zoom / 1e4)) return
      applyClip()
      within(() => {
        ctx.globalCompositeOperation = BITMAP_OP[rop] ?? 'source-over'
        ctx.globalAlpha = opacity
        ctx.imageSmoothingEnabled = Math.abs(dw * dh) * scaleOf(m) ** 2 < Math.abs(src[2] * src[3]) // enlarged pixels stay squares
        ctx.transform(...m)
        ctx.translate(x, y)
        ctx.scale(dw, dh)
        ctx.drawImage(image, ...src, 0, 0, 1, 1)
      })
    },
    dib: (v, head, bits, usage, options) => readDib(v, head, bits, usage, createCanvas, spend, options),

    /** pieces: [[text, distance to the next one]]; without the distances one piece. The rectangle can be filled or clip the text. */
    text: (x, y, pieces, options, area) => {
      const { font } = dc, [sx, sy] = page()
      matrix()
      // Text is not mirrored by the direction of the axes, only by a world transform.
      const turned = chain(chain(dc.world, [Math.abs(sx), 0, 0, Math.abs(sy), 0, 0]), [w / frame[2], 0, 0, h / frame[3], 0, 0]), scale = scaleOf(turned)
      if (area && options & 2) paint(api.rects([area]), { color: dc.back }, null, null)
      // ponytail: glyph numbers mean nothing without the very font
      if (options & 16 || !pieces.length || !(scale > 0) || !spend(20 + pieces.length * (5 + Math.min((font.height * scale) ** 2, w * h) * zoom / 1e4))) return
      if (dc.align & 1) [x, y] = dc.pos
      applyClip()
      within(() => {
        ctx.globalCompositeOperation = 'source-over'
        if (area && options & 4) { trace(api.rects([area])); ctx.clip() }
        ctx.textAlign = 'left'
        const measure = () => { const { fontBoundingBoxAscent: up, fontBoundingBoxDescent: down } = ctx.measureText('0'); return [up, down] }
        let em = Math.abs(font.height) * scale
        if (font.height > 0) { ctx.font = cssFont({ ...font, size: 75 }); const [up, down] = measure(); em *= 100 / (up + down) } // of the cell, not the letters
        const own = { ...font, size: Math.max(0.1, Math.min(1e4, em)) * 0.75 }
        ctx.font = cssFont(own)
        const [up, down] = measure(), all = pieces.map(p => p[0]).join('')
        const spaced = pieces.every(p => p[1] !== undefined), width = spaced ? pieces.reduce((sum, p) => sum + p[1] * scale, 0) : ctx.measureText(all).width
        const horizontal = dc.align & 6, vertical = dc.align & 24, left = horizontal === 6 ? -width / 2 : horizontal === 2 ? -width : 0, base = vertical === 24 ? 0 : vertical === 8 ? -down : up
        ctx.translate(...at(x, y))
        ctx.transform(...turned.slice(0, 4).map(n => n / scale), 0, 0)
        ctx.rotate(-font.angle * Math.PI / 180)
        if (dc.opaque) { ctx.fillStyle = dc.back; ctx.fillRect(left, base - up, width, up + down) }
        ctx.fillStyle = dc.text
        // Letters that join or combine are drawn as one text.
        if (!spaced || /[\p{M}\u0590-\u08ff\ufb1d-\ufeff]/u.test(all)) ctx.fillText(all, left, base)
        else { let pen = left; for (const [text, advance] of pieces) { if (text.trim()) ctx.fillText(text, pen, base); pen += advance * scale } }
        drawLines(ctx, own, left, base, width)
        if (dc.align & 1) { const turn = font.angle * Math.PI / 180, go = width / scale; dc.pos = [x + go * Math.cos(turn), y - go * Math.sin(turn) * Math.sign(sy)] }
      })
    }
  }
  ctx.save()
  return api
}

/** Points as x, y, x, y, ...; as many as the record holds. */
function points(v, o, count, short) {
  const step = short ? 2 : 4, n = Math.max(0, Math.min(count * 2, 2 * Math.floor((v.byteLength - o) / step / 2)))
  return Array.from({ length: n }, (_, i) => short ? v.getInt16(o + i * 2, true) : v.getInt32(o + i * 4, true))
}
/** Point lists behind a table with their lengths. */
function lists(v, table, count, short, wide) {
  const size = wide ? 4 : 2, all = []
  count = Math.min(count, Math.floor((v.byteLength - table) / size))
  for (let i = 0, o = table + count * size; i < count && o < v.byteLength; i++) {
    const n = wide ? v.getUint32(table + i * 4, true) : v.getUint16(table + i * 2, true)
    all.push(points(v, o, n, short))
    o += n * (short ? 4 : 8)
  }
  return all
}

// ---- EMF ----

const EMF_POLY = { 2: ['bezier'], 3: ['polygon'], 4: ['polyline'], 5: ['bezier', true], 6: ['polyline', true] }

function playEmf(bytes, g) {
  const objects = new Map()
  for (const [type, v] of records(bytes)) {
    if (!g.spend(1 + v.byteLength / 1000)) break
    const i = o => v.getInt32(o, true), u = o => v.getUint32(o, true), four = o => [i(o), i(o + 4), i(o + 8), i(o + 12)], two = o => [i(o), i(o + 4)], { dc } = g
    const xform = () => [0, 4, 8, 12, 16, 20].map(o => v.getFloat32(8 + o, true))
    const region = o => g.rects(Array.from({ length: Math.min(u(o + 8), Math.floor((v.byteLength - o - 32) / 16)) }, (_, k) => four(o + 32 + k * 16)))
    const pieces = (o, n, small, dx, step) => {
      const list = []
      for (let k = 0; k < n && o + k * (small ? 1 : 2) < v.byteLength; k++) {
        const code = small ? v.getUint8(o + k) : v.getUint16(o + k * 2, true), advance = dx ? i(dx + k * step) : undefined
        if (code >= 0xdc00 && code < 0xe000 && list.length) { list.at(-1)[0] += String.fromCharCode(code); if (dx) list.at(-1)[1] += advance }
        else list.push([String.fromCharCode(code), advance])
      }
      return list
    }
    // The bitmap whose offsets and sizes (header, then pixels) are stored at o.
    const bitmap = (o, usage, options) => u(o) && u(o + 4) ? g.dib(v, u(o), u(o + 8), u(usage), options) : null
    // Rows of these records count from the bottom of a bitmap that is stored bottom-up.
    const upward = ([x, y, w, h], image) => [x, i(u(48) + 8) > 0 && image ? image.height - y - h : y, w, h]
    try {
      const poly = EMF_POLY[type] ?? EMF_POLY[type - 83], short = type > 80
      if (poly) { g.poly([points(v, 28, u(24), short)], ...poly); continue }
      switch (type) {
        case 7: case 8: case 90: case 91: g.poly(lists(v, 32, u(24), short, true), type === 7 || type === 90 ? 'polyline' : 'polygon'); break
        case 56: case 92: { const p = points(v, 28, u(24), short), n = p.length / 2; if (n) g.polyDraw(p, bytesOf(v, 28 + n * (short ? 4 : 8), n)); break }
        case 9: g.window(two(8)); break
        case 10: dc.origin = two(8); break
        case 11: g.view(two(8)); break
        case 12: dc.viewOrigin = two(8); break
        case 31: g.view([dc.view[0] * i(8) / i(12), dc.view[1] * i(16) / i(20)]); break
        case 32: g.window([dc.extent[0] * i(8) / i(12), dc.extent[1] * i(16) / i(20)]); break
        case 17: dc.mode = u(8); break
        case 18: dc.opaque = u(8) !== 1; break
        case 19: dc.rule = u(8) === 2 ? 'nonzero' : 'evenodd'; break
        case 20: dc.op = u(8); break
        case 22: dc.align = u(8); break
        case 24: dc.text = color(v, 8); break
        case 25: dc.back = color(v, 8); break
        case 57: dc.clockwise = u(8) === 2; break
        case 58: dc.miter = Math.max(1, u(8)); break
        case 33: g.save(); break
        case 34: g.restore(Math.min(-1, i(8))); break
        case 35: g.transform(xform(), 4); break
        case 36: g.transform(xform(), u(32)); break

        case 38: objects.set(u(8), makePen(u(12), i(16), color(v, 24))); break
        case 95: {
          const made = makePen(u(28), u(32), u(36) === 0 || u(36) === 2 ? color(v, 40) : '#000000', Array.from({ length: Math.min(16, u(48)) }, (_, k) => u(52 + k * 4)))
          if (made.pen) made.pen.fixed = true // cosmetic ones are always one pixel wide, and never fill their gaps
          objects.set(u(8), made)
          break
        }
        case 39: objects.set(u(8), makeBrush(u(12), color(v, 16), u(20))); break
        case 93: case 94: {
          let tile // the bits of a monochrome brush are drawn in the text and background colours
          const parts = value => value.match(/\d+/g).map(Number)
          objects.set(u(8), { brush: { tile: type === 93 ? state => bitmap(16, 12, { colors: [parts(state.text), parts(state.back)] }) : () => tile ??= bitmap(16, 12) } })
          break
        }
        case 82: objects.set(u(8), makeFont(v)); break
        case 37: Object.assign(dc, u(8) >= 0x80000000 ? STOCK[u(8) - 0x80000000] : objects.get(u(8))); break
        case 40: objects.delete(u(8)); break

        case 27: g.moveTo(...two(8)); break
        case 54: g.poly([two(8)], 'polyline', true); break
        case 41: g.angleArc(...two(8), u(16), v.getFloat32(20, true), v.getFloat32(24, true)); break
        case 42: g.ellipse(four(8), 'ellipse'); break
        case 43: g.rectangle(four(8)); break
        case 44: g.roundRect(four(8), i(24), i(28)); break
        case 45: case 46: case 47: case 55: g.ellipse(four(8), { 45: 'arc', 46: 'chord', 47: 'pie', 55: 'arcTo' }[type], two(24), two(32)); break
        case 15: g.pixel(...two(8), color(v, 16)); break
        case 71: { const object = objects.get(u(28)) ?? STOCK[u(28) - 0x80000000]; if (object?.brush) g.paint(region(32), object.brush, null); break }
        case 74: g.paint(region(28), dc.brush, null); break
        case 118: for (let k = 0, table = 36 + u(24) * 16; k < u(28) && u(32) < 2; k++) {
          const corner = n => { const o = 36 + n * 16; return [i(o), i(o + 4), rgb(...[9, 11, 13].map(p => v.getUint8(o + p)))] }
          g.gradient(corner(u(table + k * 8)), corner(u(table + k * 8 + 4)), u(32) === 1)
        } break

        case 59: g.beginPath(); break
        case 60: g.endPath(); break
        case 61: g.closeFigure(); break
        case 62: g.paintPath(true, false); break
        case 63: g.paintPath(true, true); break
        case 64: g.paintPath(false, true); break
        case 67: g.clipPath(u(8)); break
        case 68: g.abortPath(); break
        case 29: g.clip(g.rects([four(8)]), 4); break
        case 30: g.clip(g.rects([four(8)]), 1); break
        case 75: g.clip(u(8) >= 32 ? region(16) : null, u(8) >= 32 ? u(12) : 5); break

        case 76: case 77: {
          const to = four(24)
          g.blit(bitmap(84, 80), type === 76 ? [i(44), i(48), to[2], to[3]] : [i(44), i(48), i(100), i(104)], to, u(40))
          break
        }
        case 80: { const image = bitmap(48, 64); if (image) g.blit(image, upward(four(32), image), [...two(24), i(40), i(44)], COPY); break }
        case 81: { const image = bitmap(48, 64); g.blit(image, image && upward(four(32), image), [...two(24), i(72), i(76)], u(68)); break }
        case 114: { const image = bitmap(84, 80, { alpha: v.getUint8(43) === 1 }); if (image) g.blit(image, [i(44), i(48), i(100), i(104)], four(24), COPY, v.getUint8(42) / 255); break }
        case 116: { const image = bitmap(84, 80, { clear: [40, 41, 42].map(o => v.getUint8(o)) }); if (image) g.blit(image, [i(44), i(48), i(100), i(104)], four(24), COPY); break }

        case 83: case 84: {
          const options = u(52), n = u(44), text = type === 83 ? ansi(bytesOf(v, u(48), n), dc.font.charset, k => u(72) ? i(u(72) + k * 4) : undefined) : pieces(u(48), n, false, u(72), options & 0x2000 ? 8 : 4)
          g.text(...two(36), text, options, options & 0x100 ? null : four(56))
          break
        }
        case 108: { const options = u(20), bare = options & 0x100; g.text(...two(8), pieces(bare ? 36 : 52, u(16), options & 0x200), options, bare ? null : four(36)); break }
      }
    } catch { /* a record that is too short or makes no sense is left out */ }
  }
}

/** Characters of a text in a code page, with the advances of their bytes. */
function ansi(bytes, charset, advance) {
  const reader = decoder(charset), list = []
  let sum = 0
  for (let k = 0; k < bytes.length; k++) {
    const text = reader.decode(bytes.subarray(k, k + 1), { stream: true })
    sum += advance(k) // NaN without advances
    if (text) { list.push([text, Number.isNaN(sum) ? undefined : sum]); sum = 0 }
  }
  return list
}

// ---- WMF ----

function playWmf(bytes, g, start) {
  const objects = []
  let free = 0
  // A new object takes the lowest free number.
  const add = object => { while (objects[free]) { free++; g.spend(0.01) } objects[free] = object }
  for (const [type, v] of records(bytes, { start })) {
    if (!g.spend(1 + v.byteLength / 1000)) break
    const i = o => v.getInt16(o, true), u = o => v.getUint16(o, true), { dc } = g, back = (o, n = 2) => Array.from({ length: n }, (_, k) => i(o + 2 * (n - 1 - k))) // arguments are stored last to first
    const wide = o => v.getUint32(o, true)
    try {
      switch (type) {
        // ponytail: viewports and map modes are ignored, as the picture is always stretched to its box
        case 0x20b: dc.origin = back(6); break
        case 0x20c: g.window(back(6)); break
        case 0x20f: dc.origin = dc.origin.map((n, k) => n + back(6)[k]); break
        case 0x410: g.window([dc.extent[0] * i(12) / i(10), dc.extent[1] * i(8) / i(6)]); break
        case 0x102: dc.opaque = u(6) !== 1; break
        case 0x104: dc.op = u(6); break
        case 0x106: dc.rule = u(6) === 2 ? 'nonzero' : 'evenodd'; break
        case 0x12e: dc.align = u(6); break
        case 0x201: dc.back = color(v, 6); break
        case 0x209: dc.text = color(v, 6); break
        case 0x1e: g.save(); break
        case 0x127: g.restore(i(6)); break
        case 0x415: g.clip(g.rects([back(6, 4)]), 4); break
        case 0x416: g.clip(g.rects([back(6, 4)]), 1); break
        case 0x12c: g.clip(null, 5); break

        case 0x2fa: add(makePen(u(6), i(8), color(v, 12))); break
        case 0x2fb: add(makeFont(v, true)); break
        case 0x2fc: add(makeBrush(u(6), color(v, 8), u(12))); break
        case 0x142: { let tile; add({ brush: { tile: () => tile ??= g.dib(v, 10, undefined, u(8)) } }); break }
        case 0xf7: case 0x1f9: case 0x6ff: add({}); break // palette, device-dependent pattern, region
        case 0x12d: Object.assign(dc, objects[u(6)]); break
        case 0x1f0: if (objects[u(6)]) { objects[u(6)] = undefined; free = Math.min(free, u(6)) } break

        case 0x214: g.moveTo(...back(6)); break
        case 0x213: g.poly([back(6)], 'polyline', true); break
        case 0x324: g.poly([points(v, 8, u(6), true)], 'polygon'); break
        case 0x325: g.poly([points(v, 8, u(6), true)], 'polyline'); break
        case 0x538: g.poly(lists(v, 8, u(6), true, false), 'polygon'); break
        case 0x41b: g.rectangle(back(6, 4)); break
        case 0x418: g.ellipse(back(6, 4), 'ellipse'); break
        case 0x61c: g.roundRect(back(10, 4), i(8), i(6)); break
        case 0x817: case 0x830: case 0x81a: g.ellipse(back(14, 4), { 0x817: 'arc', 0x830: 'chord', 0x81a: 'pie' }[type], back(10), back(6)); break
        case 0x41f: g.pixel(...back(10), color(v, 6)); break
        case 0x61d: g.blit(null, null, [i(16), i(14), i(12), i(10)], wide(6)); break

        case 0x940: case 0xb41: { // with a bitmap, or one word longer and without
          const stretch = type === 0xb41, bare = v.byteLength === ((type >> 8) + 3) * 2, o = (stretch ? 18 : 14) + (bare ? 2 : 0)
          const to = [i(o + 6), i(o + 4), i(o + 2), i(o)], image = bare ? null : g.dib(v, o + 8, undefined, 0)
          if (image || bare) g.blit(image, stretch ? [i(16), i(14), i(12), i(10)] : [i(12), i(10), to[2], to[3]], to, wide(6))
          break
        }
        case 0xf43: case 0xd33: {
          const o = type === 0xf43 ? 12 : 16, dib = type === 0xf43 ? 28 : 24, image = g.dib(v, dib, undefined, u(type === 0xf43 ? 10 : 6)), high = i(o), wideness = i(o + 2)
          const [x, y] = type === 0xf43 ? [i(18), i(16)] : [i(14), i(12)], from = image && [x, v.getInt32(dib + 8, true) > 0 ? image.height - y - high : y, wideness, high]
          if (image) g.blit(image, from, type === 0xf43 ? [i(26), i(24), i(22), i(20)] : [i(22), i(20), wideness, high], type === 0xf43 ? wide(6) : COPY)
          break
        }
        case 0x521: { const n = u(6), o = 8 + n + (n & 1); g.text(i(o + 2), i(o), ansi(bytesOf(v, 8, n), dc.font.charset, () => undefined), 0); break }
        case 0xa32: {
          const n = u(10), options = u(12), o = options & 6 ? 22 : 14, dx = o + n + (n & 1), has = v.byteLength >= dx + n * 2
          g.text(i(8), i(6), ansi(bytesOf(v, o, n), dc.font.charset, k => has ? i(dx + k * 2) : undefined), options, options & 6 ? points(v, 14, 2, true) : null)
          break
        }
      }
    } catch { /* a record that is too short or makes no sense is left out */ }
  }
}

/**
 * Reads the header of an EMF or WMF file: { fonts: names it uses, play(ctx, w, h) } or null for anything else.
 * `play` draws it in a box of w x h px, as far as its records are known here and the budget lasts.
 */
export function readMetafile(bytes, createCanvas, budget) {
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), four = (o, get, size) => [0, 1, 2, 3].map(i => v[get](o + i * size, true)), fonts = new Set()
  const span = ([l, t, r, b]) => [l, t, r - l, b - t]
  let info, wmf
  if (bytes.length >= 88 && v.getUint32(0, true) === 1 && v.getUint32(40, true) === 0x464d4520) {
    const [pw, ph, mw, mh] = four(72, 'getInt32', 4), perMm = [pw / mw || 0, ph / mh || 0], known = perMm.every(n => n > 0 && Number.isFinite(n))
    // The frame is in 0.01 mm; without a sensible one the bounds are used, which include their last pixels.
    const area = known ? span(four(24, 'getInt32', 4)).map((n, i) => n / 100 * perMm[i % 2]) : [0, 0, 0, 0]
    if (!(area[2] > 0 && area[3] > 0)) { const [l, t, r, b] = four(8, 'getInt32', 4); area.splice(0, 4, l, t, r - l + 1, b - t + 1) }
    info = { frame: area, perMm: known ? perMm : [96 / 25.4, 96 / 25.4], window: [0, 0, 1, 1] }
  } else if (bytes.length >= 24) {
    const placeable = v.getUint32(0, true) === 0x9ac6cdd7, head = placeable ? 22 : 0
    if (bytes.length < head + 18 || ![1, 2].includes(v.getUint16(head, true)) || v.getUint16(head + 2, true) !== 9 || ![0x100, 0x300].includes(v.getUint16(head + 4, true))) return null
    wmf = { start: head + 18 }
    let window = placeable ? span(four(6, 'getInt16', 2)) : [0, 0, 0, 0]
    if (!window[2] || !window[3]) {
      const find = type => { for (const [t, r] of records(bytes, wmf)) if (t === type && r.byteLength >= 10) return [r.getInt16(8, true), r.getInt16(6, true)]; return [0, 0] }
      window = [...find(0x20b), ...find(0x20c)]
    }
    info = { frame: [0, 0, Math.abs(window[2]), Math.abs(window[3])], window }
  }
  if (!info || !(info.frame[2] > 0 && info.frame[3] > 0)) return null
  for (const [type, r] of records(bytes, wmf)) if (type === (wmf ? 0x2fb : 82) && r.byteLength >= (wmf ? 26 : 104) && fonts.size < 100) fonts.add(makeFont(r, wmf).font.name)
  return {
    fonts,
    play(ctx, w, h) {
      if (!(w > 0 && h > 0) || budget.left < 0) return
      const g = device(ctx, w, h, info, wmf, createCanvas, budget)
      if (wmf) playWmf(bytes, g, wmf.start)
      else playEmf(bytes, g)
      g.end()
    }
  }
}
