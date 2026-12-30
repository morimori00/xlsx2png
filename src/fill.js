// Fills that are more than one colour: gradients, patterns and pictures of shapes and chart elements.
// How Office draws gradients is explained by Microsoft at https://learn.microsoft.com/en-us/answers/questions/2248059/
import { shapeColor } from './color.js'
import { emu, readFill } from './drawing.js'
import { readRecolor } from './recolor.js'
import { isOn, kid, kids, number } from './xml.js'

const clamp = (n, low, high) => Math.min(high, Math.max(low, n))

// ---- Reading ----

/** A percentage as a fraction: "50000" or "50%". */
const share = (v, fallback) => clamp(/%$/.test(v ?? '') ? number(v.slice(0, -1), fallback * 100) / 100 : number(v, fallback * 1e5) / 1e5, -100, 100)
/** Distances of a rectangle from the sides of another one: [left, top, right, bottom]. */
const sides = (node, fallback = 0) => ['l', 't', 'r', 'b'].map(k => share(node?.attrs[k], fallback))

/**
 * The fill inside `parent`: null for none, a colour, or { kind, ... } for fillPath. `fallback` when it does not say, or its picture
 * cannot be drawn. `style` is the colour that takes the place of phClr in the fills of a theme.
 */
export function readPaint(parent, theme, fallback = null, group = null, style = null) {
  const node = parent?.kids.find(k => /^(no|solid|grp|grad|patt|blip)Fill$/.test(k.name)), upright = !isOn(node?.attrs.rotWithShape ?? '1')
  if (node?.name === 'gradFill') {
    const stops = kids(kid(node, 'gsLst'), 'gs').slice(0, 100).flatMap(gs => {
      const hex = shapeColor(gs, theme.colors, style ?? '')
      return hex ? [{ pos: clamp(share(gs.attrs.pos, 0), 0, 1), hex, rgba: [1, 3, 5, 7].map(i => parseInt(hex.slice(i, i + 2) || 'ff', 16)) }] : []
    }).sort((a, b) => a.pos - b.pos)
    if (stops.length < 2) return stops[0]?.hex ?? fallback
    const lin = kid(node, 'lin'), path = kid(node, 'path'), tile = sides(kid(node, 'tileRect')), focus = kid(path, 'fillToRect')
    // Two colours, or three with equal ends, from 0 to 100% are not mixed evenly: the brighter one takes more room.
    const curved = stops[0].pos === 0 && stops.at(-1).pos === 1 && (stops.length === 2 || (stops.length === 3 && stops[1].pos > 0 && stops[1].pos < 1 && stops[0].hex === stops[2].hex))
    return {
      kind: 'gradient', upright, stops, curved, tile: tile.some(v => v) ? tile : null, path: path && (path.attrs.path ?? 'shape'), focus: sides(focus, focus ? 0 : 0.5),
      angle: number(lin?.attrs.ang, 0) / 10800000 * Math.PI, scaled: isOn(lin?.attrs.scaled)
    }
  }
  if (node?.name === 'pattFill') {
    return { kind: 'pattern', rows: PATTERNS.get(node.attrs.prst) ?? PATTERNS.get('pct5'), colors: [shapeColor(kid(node, 'bgClr'), theme.colors, style ?? '') ?? '#ffffff', shapeColor(kid(node, 'fgClr'), theme.colors, style ?? '') ?? '#000000'] }
  }
  const blip = kid(node, 'blip')
  // The pictures of a theme are not looked up.
  if (!blip?.attrs.embed || style) return node?.name === 'blipFill' ? fallback : readFill(parent, theme, fallback, group, style)
  const tile = kid(node, 'tile')?.attrs ?? (kid(node, 'stretch') ? undefined : {}), fill = {
    kind: 'picture', upright, fallback, picture: blip.attrs.embed, crop: sides(kid(node, 'srcRect')), rect: sides(kid(kid(node, 'stretch'), 'fillRect')), dpi: number(node.attrs.dpi, 0),
    ...readRecolor(blip, theme),
    tile: tile && { x: emu(tile.tx), y: emu(tile.ty), sx: Math.abs(share(tile.sx, 1)), sy: Math.abs(share(tile.sy, 1)), flip: tile.flip ?? 'none', align: tile.algn === 'ctr' ? '' : tile.algn ?? 'tl' }
  }
  theme.pictures.push(fill)
  return fill
}

/** The fill a shape takes from the theme, in the colour of its <a:fillRef>. */
export function readStyleFill(ref, theme) {
  const i = number(ref?.attrs.idx, 0), color = i > 0 && i !== 1000 ? shapeColor(ref, theme.colors) : null
  const node = i > 1000 ? theme.fills[1][i - 1001] : theme.fills[0][i - 1]
  return color && node ? readPaint({ kids: [node] }, theme, color, null, color) : color
}

/** Resolution in dpi of a PNG or JPEG, 96 if it does not say. */
function imageDpi(b) {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength), n = b.length, sane = d => d.every(x => x >= 1 && x <= 1e4) ? d : [96, 96]
  if (n > 24 && v.getUint32(0) === 0x89504e47) {
    for (let p = 8; p + 21 <= n && v.getUint32(p + 4) !== 0x49444154; p += 12 + v.getUint32(p)) {
      if (v.getUint32(p + 4) === 0x70485973) return b[p + 16] === 1 ? sane([v.getUint32(p + 8) * 0.0254, v.getUint32(p + 12) * 0.0254]) : [96, 96]
    }
  } else if (n > 18 && v.getUint32(0) === 0xffd8ffe0 && v.getUint32(6) === 0x4a464946 && b[13]) return sane([14, 16].map(p => v.getUint16(p) * (b[13] === 2 ? 2.54 : 1)))
  return [96, 96]
}

// ---- Drawing ----

const MAX_CORNERS = 1000 // of an outline that a gradient follows
const canvas = (ctx, w, h) => typeof OffscreenCanvas === 'undefined' ? new ctx.canvas.constructor(w, h) : new OffscreenCanvas(w, h)
const KEEP = 16, MAX_PIXELS = 2e7
const kept = new WeakMap() // by canvas: the last small images, and how many of their pixels may still be calculated
const memory = ctx => { if (!kept.has(ctx.canvas)) kept.set(ctx.canvas, { images: [], left: MAX_PIXELS }); return kept.get(ctx.canvas) }
/** The side of an image that is wanted, much smaller once a drawing has used up what it may calculate. */
const side = (ctx, wanted, most) => clamp(Math.ceil(wanted), 1, memory(ctx).left > 0 ? most : 16)
/** A small image for the fill; the last ones are kept, since columns and the parts of a shape often need the same again. */
function drawn(ctx, fill, w, h, key, paint) {
  const m = memory(ctx), found = m.images.find(i => i.fill === fill && i.key === key)
  if (found) return found.image
  const image = canvas(ctx, w, h)
  paint(image.getContext('2d'))
  m.left -= w * h
  m.images = [{ fill, key, image }, ...m.images.slice(0, KEEP - 1)]
  return image
}

/** Fills the current path, whose bounds are `box` = [x, y, w, h], and keeps it. `form` is what a gradient along the shape follows. */
export function fillPath(ctx, fill, box, form = 'rect', rule = 'nonzero') {
  if (!fill) return
  if (typeof fill === 'string') { ctx.fillStyle = fill; ctx.fill(rule); return }
  if (fill.kind === 'picture' && !fill.image) { fillPath(ctx, fill.fallback, box, form, rule); return }
  if (!(box[2] > 0 && box[3] > 0 && box.every(Number.isFinite))) return
  ctx.save()
  const style = { gradient, pattern, picture }[fill.kind](ctx, fill, box, form, rule)
  if (style) { ctx.fillStyle = style; ctx.fill(rule) }
  ctx.restore()
}

/** The same for a shape of w x h px, made of `paths`, or a group: its fill is turned and flipped with it, unless it is `upright`. */
export function fillShape(ctx, fill, { paths, w, h, flipH, flipV, kind }, rule) {
  if (typeof fill === 'string') { fillPath(ctx, fill, null, null, rule); return }
  const { a, b } = ctx.getTransform(), angle = fill.upright ? Math.atan2(b, a) : 0, cos = Math.cos(angle), sin = Math.sin(angle), box = [Infinity, Infinity, -Infinity, -Infinity]
  let last, count = 0
  const add = (x, y) => {
    last = [x, y]
    count++
    if (fill.upright) { x = flipH ? w - x : x; y = flipV ? h - y : y; [x, y] = [x * cos - y * sin, x * sin + y * cos] }
    ;[[x, 0], [y, 1]].forEach(([v, i]) => { box[i] = Math.min(box[i], v); box[i + 2] = Math.max(box[i + 2], v) })
  }
  const curve = (...n) => {
    const points = [last]
    for (let i = 0; i < n.length; i += 2) points.push(n.slice(i, i + 2))
    for (let k = 1; k <= 16; k++) {
      let p = points
      while (p.length > 1) p = p.slice(1).map(([x, y], i) => [p[i][0] + (x - p[i][0]) * k / 16, p[i][1] + (y - p[i][1]) * k / 16])
      add(...p[0])
    }
  }
  const recorder = {
    moveTo: add, lineTo: add, quadraticCurveTo: curve, bezierCurveTo: curve, closePath() {}, roundRect(x, y, w, h) { for (const p of [[x, y], [x + w, y], [x, y + h], [x + w, y + h]]) add(...p) },
    ellipse(x, y, rx, ry, _, from, to) { for (let k = 0; k <= 32; k++) { const t = from + (to - from) * k / 32; add(x + rx * Math.cos(t), y + ry * Math.sin(t)) } }
  }
  for (const p of paths) p.trace(recorder)
  ctx.save()
  if (fill.upright) ctx.rotate(-angle)
  else { ctx.translate(flipH ? w : 0, flipV ? h : 0); ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1) }
  fillPath(ctx, fill, [box[0], box[1], box[2] - box[0], box[3] - box[1]], /^(rect|roundRect|group)$/.test(kind) ? 'rect' : kind === 'ellipse' ? kind : (fill.upright && (angle || flipH || flipV)) || count > MAX_CORNERS ? 'circle' : { paths, rule }, rule)
  ctx.restore()
}

/** Colour at t = 0..1 as [r, g, b, a], each 0..255. */
function colorAt({ stops, curved }, t) {
  const j = stops.findIndex(s => s.pos > t)
  if (j < 1) return (j ? stops.at(-1) : stops[0]).rgba
  let a = stops[j - 1], b = stops[j], u = (t - a.pos) / (b.pos - a.pos)
  if (curved && j === 2) { [a, b] = [b, a]; u = 1 - u }
  return a.rgba.map((v, i) => v + (b.rgba[i] - v) * (!curved || i === 3 ? u : b.rgba[i] > v ? 1 - (1 - u) ** 1.875 : u ** 1.875))
}

function gradient(ctx, fill, [x, y, w, h], form) {
  const inset = ([l, t, r, b]) => [x + w * l, y + h * t, x + w * (1 - r), y + h * (1 - b)]
  let area = fill.tile ? inset(fill.tile) : [x, y, x + w, y + h]
  if (!(area[2] > area[0] && area[3] > area[1])) area = [x, y, x + w, y + h]
  const [left, top, right, bottom] = area, tw = right - left, th = bottom - top, cx = (left + right) / 2, cy = (top + bottom) / 2
  // Scaled, the lines of one colour are stretched with the rectangle: at 45 degrees they run along its diagonal.
  let dx = Math.cos(fill.angle) * (fill.scaled ? th : 1), dy = Math.sin(fill.angle) * (fill.scaled ? tw : 1)
  const unit = Math.hypot(dx, dy) || 1, length = (Math.abs(dx) * tw + Math.abs(dy) * th) / unit // from the first corner to the last one
  dx /= unit
  dy /= unit
  if (!fill.path && !fill.tile) {
    const g = ctx.createLinearGradient(cx - dx * length / 2, cy - dy * length / 2, cx + dx * length / 2, cy + dy * length / 2)
    for (const { pos, hex } of fill.stops) g.addColorStop(pos, hex)
    if (fill.curved) for (let k = 1; k < 64; k++) { const [r, g2, b, a] = colorAt(fill, k / 64); g.addColorStop(k / 64, `rgba(${Math.round(r)},${Math.round(g2)},${Math.round(b)},${a / 255})`) }
    return g
  }

  // Colours run from the focus, inside of which all is the first one, to an outer rectangle or ellipse. A canvas has no such gradient,
  // so it becomes a small image, one of its pixels wider than the shape on every side.
  const round = fill.path === 'circle' || (fill.path === 'shape' && form !== 'rect'), focus = inset(fill.focus)
  for (const i of [0, 1]) if (focus[i] > focus[i + 2]) focus[i] = focus[i + 2] = (focus[i] + focus[i + 2]) / 2
  const circle = round && (fill.path === 'circle' || form !== 'ellipse') && circles(fill.focus, [x, y, w, h], area)
  const grow = area.map((v, i) => v - focus[i])
  const within = (px, py, t) => {
    const l = focus[0] + grow[0] * t, u = focus[1] + grow[1] * t, r = focus[2] + grow[2] * t, b = focus[3] + grow[3] * t
    return round ? ((2 * px - l - r) / (r - l)) ** 2 + ((2 * py - u - b) / (b - u)) ** 2 <= 1 : px >= l && px <= r && py >= u && py <= b
  }
  const level = (px, py) => {
    if (!fill.path) return ((px - cx) * dx + (py - cy) * dy) / length + 0.5
    let low = 0, high = 1
    if (circle) return circle(px, py)
    if (within(px, py, 0)) return 0
    for (let k = 0; k < 11; k++) { const t = (low + high) / 2; if (within(px, py, t)) high = t; else low = t }
    return high
  }
  // Beyond its tile a gradient goes on mirrored.
  const fold = (v, from, size) => { const u = (v - from) / size, k = Math.floor(u); return from + size * (k % 2 ? 1 - u + k : u - k) }
  const colors = () => Array.from({ length: 1025 }, (_, i) => colorAt(fill, i / 1024))
  const nx = side(ctx, w, 256), ny = side(ctx, h, 256), outlined = fill.path === 'shape' && form.paths, image = drawn(ctx, fill, nx + 2, ny + 2, [x, y, w, h, nx, ny, outlined ? 'outline' : form].join(), pen => {
    if (outlined) { followOutline(pen, form, colors(), [(focus[0] + focus[2]) / 2, (focus[1] + focus[3]) / 2], [1 - x * nx / w, 1 - y * ny / h, nx / w, ny / h]); return }
    const pixels = pen.createImageData(nx + 2, ny + 2), palette = colors()
    for (let j = 0; j < ny + 2; j++) {
      for (let i = 0; i < nx + 2; i++) {
        let px = x + (i - 0.5) / nx * w, py = y + (j - 0.5) / ny * h
        if (fill.tile) { px = fold(px, left, tw); py = fold(py, top, th) }
        pixels.data.set(palette[Math.round(clamp(level(px, py), 0, 1) * 1024)], (j * (nx + 2) + i) * 4)
      }
    }
    pen.putImageData(pixels, 0, 0)
  })
  ctx.translate(x - w / nx, y - h / ny)
  ctx.scale(w / nx, h / ny)
  return ctx.createPattern(image, 'no-repeat')
}

// The patterns are the hatch styles of GDI+: 8 x 8 px, a byte in hex for every row from the top.
const PATTERNS = new Map(`horz ff00000000000000, vert 8080808080808080, dnDiag 8040201008040201, upDiag 0102040810204080, cross ff80808080808080, lgGrid ff80808080808080,
  diagCross 8142241818244281, pct5 8000000008000000, pct10 8000080080000800, pct20 8800220088002200, pct25 8822882288228822, pct30 aa44aa11aa44aa11,
  pct40 aa55aa51aa55aa15, pct50 aa55aa55aa55aa55, pct60 ee55bb55ee55bb55, pct70 77dd77dd77dd77dd, pct75 77ffddff77ffddff, pct80 effffeffeffffeff,
  pct90 fffffff7ffffff7f, ltDnDiag 8844221188442211, ltUpDiag 1122448811224488, dkDnDiag cc663399cc663399, dkUpDiag 3366cc993366cc99,
  wdDnDiag c1e070381c0e0783, wdUpDiag 83070e1c3870e0c1, ltVert 8888888888888888, ltHorz ff000000ff000000, narVert 5555555555555555,
  narHorz ff00ff00ff00ff00, dkVert cccccccccccccccc, dkHorz ffff0000ffff0000, dashDnDiag 0000884422110000, dashUpDiag 0000112244880000,
  dashHorz f00000000f000000, dashVert 8080808008080808, smConfetti 8008400210012004, lgConfetti b130031bd8c00c8d, zigZag 8142241881422418,
  wave 001825c0001825c0, diagBrick 0102040818244281, horzBrick ff808080ff080808, weave 8854224588142251, plaid aa55aa55f0f0f0f0, divot 0010081000800180,
  dotGrid aa00800080008000, dotDmnd 8000220008002200, shingle 038448300c020101, trellis ff66ff99ff66ff99, sphere 77898f8f7798f8f8, smGrid ff888888ff888888,
  smCheck 9966669999666699, lgCheck f0f0f0f00f0f0f0f, openDmnd 8244281028448201, solidDmnd 10387cfe7c381000`.split(/,\s+/).map(p => p.split(' ')))

/**
 * Position of a colour between the focus and the circle through the corners. Measured in Excel: circles grow and move evenly from a
 * point to the outer one, and that point divides the shape as the focus rectangle divides what it leaves over.
 */
function circles(focus, [x, y, w, h], [left, top, right, bottom]) {
  const part = (a, b) => { const v = a / (a + b); return Number.isFinite(v) ? clamp(v, 0, 1) : 0.5 }
  const fx = x + w * part(focus[0], focus[2]), fy = y + h * part(focus[1], focus[3]), mx = (left + right) / 2 - fx, my = (top + bottom) / 2 - fy
  const a = (right - left) ** 2 / 4 + (bottom - top) ** 2 / 4 - mx * mx - my * my
  return (px, py) => {
    const dx = px - fx, dy = py - fy, far = dx * dx + dy * dy, along = dx * mx + dy * my
    const t = a > 1e-6 * (mx * mx + my * my) ? (Math.sqrt(along * along + a * far) - along) / a : along > 0 ? far / (2 * along) : far ? 1 : 0
    return Number.isFinite(t) ? t : 1
  }
}

/** Paints the outline of a shape again and again, each time smaller and nearer to the focus. */
function followOutline(pen, { paths, rule }, colors, [fx, fy], [dx, dy, kx, ky]) {
  const steps = clamp(Math.ceil(Math.max(pen.canvas.width, pen.canvas.height) / 2), 8, 128), color = t => { const [r, g, b, a] = colors[Math.round(t * 1024)]; return `rgba(${Math.round(r)},${Math.round(g)},${Math.round(b)},${a / 255})` }
  pen.globalCompositeOperation = 'copy'
  pen.fillStyle = color(1)
  pen.fillRect(0, 0, pen.canvas.width, pen.canvas.height)
  pen.globalCompositeOperation = 'source-over'
  for (let i = steps - 1; i > 0; i--) {
    const t = i / steps
    pen.setTransform(kx * t, 0, 0, ky * t, dx + fx * kx * (1 - t), dy + fy * ky * (1 - t))
    pen.beginPath()
    for (const p of paths) p.trace(pen)
    pen.fillStyle = color(t - 0.5 / steps)
    pen.fill(rule)
  }
}

function pattern(ctx, fill, [x, y]) {
  const image = drawn(ctx, fill, 8, 8, '', pen => {
    for (let i = 0; i < 64; i++) {
      pen.fillStyle = fill.colors[parseInt(fill.rows.slice((i >> 3) * 2, (i >> 3) * 2 + 2), 16) >> 7 - i % 8 & 1]
      pen.fillRect(i % 8, i >> 3, 1, 1)
    }
  })
  // A pattern never turns, and its pixels stay whole.
  const { a, b, c, d, e, f } = ctx.getTransform(), scale = Math.hypot(a, b)
  ctx.setTransform(scale, 0, 0, scale, Math.round(a * x + c * y + e), Math.round(b * x + d * y + f))
  ctx.imageSmoothingEnabled = false
  return ctx.createPattern(image, 'repeat')
}

function picture(ctx, fill, [x, y, w, h], _, rule) {
  const { image, crop, rect, tile, alpha } = fill
  const [l, t, r, b] = crop.map(v => Math.max(0, v)), sw = image.width * (1 - l - r), sh = image.height * (1 - t - b)
  if (!(sw > 0 && sh > 0)) return null
  ctx.globalAlpha = alpha
  const source = [image, l * image.width, t * image.height, sw, sh]
  if (!tile) {
    // A negative crop leaves a margin around the picture.
    const kx = w * (1 - rect[0] - rect[2]) / (1 - crop[0] - crop[2]), ky = h * (1 - rect[1] - rect[3]) / (1 - crop[1] - crop[3])
    if (!(kx > 0 && ky > 0)) return null
    ctx.clip(rule)
    ctx.drawImage(...source, x + w * rect[0] + (l - crop[0]) * kx, y + h * rect[1] + (t - crop[1]) * ky, (1 - l - r) * kx, (1 - t - b) * ky)
    return null
  }
  const [dx, dy] = fill.dpi > 0 ? [fill.dpi, fill.dpi] : imageDpi(fill.picture), tw = sw * 96 / dx * tile.sx, th = sh * 96 / dy * tile.sy
  if (!(tw > 0.01 && th > 0.01)) return null
  const { a, b: b2 } = ctx.getTransform(), size = (from, to) => side(ctx, Math.round(Math.min(from, to * Math.hypot(a, b2))), 1024)
  const nx = size(sw, tw), ny = size(sh, th), timesX = /x/.test(tile.flip) ? 2 : 1, timesY = /y/.test(tile.flip) ? 2 : 1
  const sheet = drawn(ctx, fill, nx * timesX, ny * timesY, `${nx},${ny}`, pen => {
    for (let k = 0; k < timesX * timesY; k++) {
      const flipX = k % timesX, flipY = k >= timesX
      pen.setTransform(flipX ? -1 : 1, 0, 0, flipY ? -1 : 1, flipX ? 2 * nx : 0, flipY ? 2 * ny : 0)
      pen.drawImage(...source, 0, 0, nx, ny)
    }
  })
  const { align } = tile
  ctx.translate(x + tile.x + (/l$/.test(align) ? 0 : /r$/.test(align) ? w - tw : (w - tw) / 2), y + tile.y + (/^t/.test(align) ? 0 : /^b/.test(align) ? h - th : (h - th) / 2))
  ctx.scale(tw / nx, th / ny)
  return ctx.createPattern(sheet, 'repeat')
}
