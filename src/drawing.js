import { drawEnd, endSize, readEnd } from './arrowheads.js'
import { drawChart } from './chart.js'
import { drawChartShapes } from './chartshapes.js'
import { shapeColor, themeColors } from './color.js'
import { drawControl } from './controls.js'
import { fillShape, readPaint, readStyleFill } from './fill.js'
import { shapeLineHeight } from './fonts.js'
import { flatten, readFreeform } from './freeform.js'
import { calculate, outline } from './outline.js'
import { readRecolor } from './recolor.js'
import { drawShadows, readShadows } from './shadow.js'
import { drawSlicer } from './slicer.js'
import { cssFont, drawLines, UNITS } from './text.js'
import { paragraphReader } from './paragraphs.js'
import { drawVertical, readTurn, turnBox, verticalLength } from './vertical.js'
import { isOn, kid, kids, number } from './xml.js'
import { drawDiagram } from './smartart.js'

export const emu = (value, fallback = 0) => number(value, fallback) / 9525

const clamp = (n, low, high) => Math.min(high, Math.max(low, n))

// ---- Reading ----

/** What drawings take from the theme. `fonts` collects the names of the fonts used, `pictures` the picture fills. */
export function readTheme(root) {
  const colors = themeColors(root), elements = kid(root, 'themeElements'), fonts = new Set()
  return {
    colors, fonts, pictures: [], fills: ['fillStyleLst', 'bgFillStyleLst'].map(name => kid(kid(elements, 'fmtScheme'), name)?.kids ?? []), lines: kids(kid(kid(elements, 'fmtScheme'), 'lnStyleLst'), 'ln').map(ln => emu(ln.attrs.w, 9525)),
    effects: kids(kid(kid(elements, 'fmtScheme'), 'effectStyleLst'), 'effectStyle'),
    /** Font for "+mn-ea"-style names; `script` is 'lt' or 'ea'. */
    font(name, script) {
      if (name[0] === '+') {
        const f = kid(kid(elements, 'fontScheme'), name.startsWith('+mj') ? 'majorFont' : 'minorFont')
        name = script === 'lt' ? kid(f, 'latin')?.attrs.typeface || 'Calibri'
          : kid(f, 'ea')?.attrs.typeface || kids(f, 'font').find(x => x.attrs.script === 'Jpan')?.attrs.typeface || 'Yu Gothic'
      }
      fonts.add(name)
      return name
    }
  }
}

/** Colour of the fill inside `parent`, null for none, `fallback` when it does not say. */
export function readFill(parent, theme, fallback = null, group = null, style) {
  if (kid(parent, 'noFill')) return null
  if (kid(parent, 'grpFill')) return group
  const own = kid(parent, 'solidFill') ?? kid(kid(kid(parent, 'gradFill'), 'gsLst'), 'gs')
  const pattern = kid(parent, 'pattFill')
  return own ? shapeColor(own, theme.colors, style ?? undefined) : pattern ? shapeColor(kid(pattern, 'fgClr'), theme.colors) : fallback
}

/** { line, lineWidth, dash } of an <a:ln>. */
export const readLine = (ln, theme, color = null, width = 1) => ({
  line: readFill(ln, theme, color), lineWidth: clamp(ln?.attrs.w === undefined ? width : emu(ln.attrs.w), 0, 2000), dash: kid(ln, 'prstDash')?.attrs.val
})

/** Font of run properties; what they leave out comes from `base`. */
export function readFont(props, theme, base) {
  const a = props?.attrs ?? {}, face = (tag, script) => { const name = kid(props, tag)?.attrs.typeface; return name ? theme.font(name, script) : base[tag] }
  return {
    latin: face('latin', 'lt'), ea: face('ea', 'ea'), size: a.sz === undefined ? base.size : clamp(number(a.sz, 1000) / 100, 1, 409),
    bold: a.b === undefined ? base.bold : isOn(a.b), italic: a.i === undefined ? base.italic : isOn(a.i),
    underline: a.u === undefined ? base.underline : a.u !== 'none', strike: a.strike === undefined ? base.strike : a.strike !== 'noStrike',
    color: readFill(props, theme, base.color) ?? '#00000000', spacing: a.spc === undefined ? base.spacing : clamp(number(a.spc, 0) / 100 * 96 / 72, -100, 100)
  }
}
export const baseFont = (theme, set, size, color) => ({
  latin: theme.font(`+${set}-lt`, 'lt'), ea: theme.font(`+${set}-ea`, 'ea'), size, bold: false, italic: false, underline: false, strike: false, color
})

/** As in Office, Latin characters use one font and the rest the East Asian one; so do some symbols that both have. */
const LATIN = '\\0-\\xa0\\xa2\\xa3\\xa5\\xa6\\xa9\\xab\\xac\\xae\\xb5\\xbb\\xc0-\\xd6\\xd8-\\xf6\\xf8-\\u024f\\u0370-\\u03ff\\u2026\\u2100-\\u214f\\u2190-\\u2193'
const SCRIPTS = new RegExp(`([${LATIN}]+)|[^${LATIN}]+`, 'g')
const splitFonts = (text, font) => (text ? [...text.matchAll(SCRIPTS)] : [['', undefined]]).map(([t, latin]) => ({ text: t, font: { ...font, name: latin ? font.latin : font.ea } }))

/**
 * Lines of a text body up to their breaks: [{ align, runs: [{ text, font, field? }], look, first, last }]; [] without any text.
 * `look` is that of the whole paragraph, see paragraphs.js; `first` and `last` tell where the line is in it.
 */
export function readText(body, theme, base, align = 'left') {
  const reader = paragraphReader(body, theme, (node, fallback) => readFill({ kids: [{ name: 'solidFill', attrs: {}, kids: node.kids }] }, theme, fallback))
  const paragraphs = kids(body, 'p').flatMap(p => {
    const props = kid(p, 'pPr'), { level, attr, look } = reader.read(props, p.kids.some(k => /^(r|fld)$/.test(k.name) && kid(k, 't')?.text))
    const own = readFont(kid(props, 'defRPr'), theme, readFont(kid(level, 'defRPr'), theme, base)), lines = [[]]
    for (const k of p.kids) {
      if (k.name === 'br') lines.push([])
      else if (k.name === 'r' || k.name === 'fld') lines.at(-1).push(...splitFonts(kid(k, 't')?.text ?? '', readFont(kid(k, 'rPr'), theme, own)).map((run, i) => k.name === 'fld' ? { ...run, field: i ? '' : k.attrs.type } : run))
    }
    const empty = readFont(kid(p, 'endParaRPr') ?? kid(kid(p, 'r'), 'rPr'), theme, own)
    const made = lines.map((l, i) => ({ align: { ctr: 'center', r: 'right', l: 'left' }[attr('algn')] ?? align, runs: l.length ? l : splitFonts('', empty), look, first: !i, last: i === lines.length - 1 }))
    // The text has shrunk to fit into its shape, to whole points; margins and spaces have not.
    if (reader.scale < 1) for (const { runs } of made) for (const run of runs) run.font = { ...run.font, size: Math.max(1, Math.round(run.font.size * reader.scale)) }
    if (look.bullet) {
      const { text, font } = look.bullet(made.flatMap(l => l.runs).find(r => r.text).font)
      look.bullet = splitFonts(text, font)
    }
    return made
  })
  return paragraphs.some(p => p.runs.some(r => r.text)) ? paragraphs : []
}

export const unwrap = node => node.kids.flatMap(k => k.name === 'AlternateContent' ? kid(k, 'Choice')?.kids ?? [] : [k])
const OBJECTS = ['sp', 'cxnSp', 'pic', 'graphicFrame', 'grpSp']
const isHidden = node => node.kids.some(k => /^nv/.test(k.name) && isOn(kid(k, 'cNvPr')?.attrs.hidden))

export function readShape(node, theme, groupFill) {
  // A form control has a hidden shape in the drawing, which gives its place.
  const id = isHidden(node) && kid(node.kids[0], 'cNvPr')?.attrs.id, control = id && theme.controls?.get(id)
  if (id !== false && !control) return null
  const props = kid(node, node.name === 'grpSp' ? 'grpSpPr' : 'spPr'), xfrm = kid(props, 'xfrm') ?? kid(node, 'xfrm')
  const shadows = readShadows(props, kid(kid(node, 'style'), 'effectRef'), theme)
  const common = { shadows, flipH: isOn(xfrm?.attrs.flipH), flipV: isOn(xfrm?.attrs.flipV), rotation: number(xfrm?.attrs.rot, 0) / 60000, xfrm }
  if (control) {
    theme.controls.delete(id)
    return { ...common, ...control }
  }
  if (node.name === 'graphicFrame') {
    const data = kid(kid(node, 'graphic'), 'graphicData'), chart = kid(data, 'chart'), diagram = kid(data, 'relIds'), slicer = kid(data, 'slicer')
    if (diagram) return { ...common, kind: 'diagram', diagram: diagram.attrs.dm }
    if (slicer) return { ...common, kind: 'slicer', slicer: slicer.attrs.name }
    return chart && { ...common, kind: 'chart', chart: chart.attrs.id, uri: data.attrs.uri }
  }
  if (node.name === 'grpSp') {
    const fill = readPaint(props, theme, null, groupFill)
    if (fill?.kind === 'gradient') fill.tile = null // Office ignores it here
    return { ...common, kind: 'group', fill, kids: placeKids(unwrap(node).filter(k => OBJECTS.includes(k.name)).flatMap(k => readShape(k, theme, fill) ?? []), common) }
  }
  const style = kid(node, 'style'), geometry = kid(props, 'prstGeom'), freeform = readFreeform(kid(props, 'custGeom')), kind = geometry?.attrs.prst ?? 'rect'
  const styled = name => { const ref = kid(style, name); return number(ref?.attrs.idx, 0) > 0 ? shapeColor(ref, theme.colors) : null }
  const ln = kid(props, 'ln')
  const blip = kid(node, 'blipFill'), crop = kid(blip, 'srcRect')?.attrs ?? {}
  const body = kid(node, 'txBody'), box = kid(body, 'bodyPr')?.attrs ?? {}, fontRef = kid(style, 'fontRef')
  return {
    ...common, freeform, kind: freeform ? 'freeform' : node.name === 'cxnSp' || /^line$|Connector\d$/.test(kind) ? 'line' : kind, preset: kind,
    adjust: Object.fromEntries(kids(kid(geometry, 'avLst'), 'gd').map(({ attrs }) => [attrs.name, number(/^val (-?\d+)$/.exec(attrs.fmla)?.[1])])),
    picture: kid(blip, 'blip')?.attrs.embed, ...readRecolor(kid(blip, 'blip'), theme), crop: ['l', 't', 'r', 'b'].map(k => clamp(number(crop[k], 0) / 100000, 0, 1)),
    radius: clamp(number(/^val (\d+)$/.exec(kid(kid(geometry, 'avLst'), 'gd')?.attrs.fmla)?.[1], 16667) / 100000, 0, 0.5),
    fill: readPaint(props, theme, readStyleFill(kid(style, 'fillRef'), theme), groupFill), ...readLine(ln, theme, styled('lnRef'), theme.lines[number(kid(style, 'lnRef')?.attrs.idx, 0) - 1]),
    head: readEnd(kid(ln, 'headEnd')), tail: readEnd(kid(ln, 'tailEnd')),
    text: readText(body, theme, baseFont(theme, fontRef?.attrs.idx === 'major' ? 'mj' : 'mn', 18, shapeColor(fontRef, theme.colors) ?? '#000000')),
    valign: { ctr: 'center', b: 'bottom' }[box.anchor] ?? 'top', wrap: box.wrap !== 'none', clip: box.vertOverflow === 'clip', turn: readTurn(box),
    inset: [emu(box.lIns, 91440), emu(box.tIns, 45720), emu(box.rIns, 91440), emu(box.bIns, 45720)]
  }
}

/** Gives the members of a group their box as fractions of the group's. A flipped group moves and flips them. */
function placeKids(members, { xfrm, flipH, flipV }) {
  const pair = (node, name, a, b) => { const p = kid(node, name)?.attrs; return [number(p?.[a], 0), number(p?.[b], 0)] }
  const [ox, oy] = pair(xfrm, 'chOff', 'x', 'y'), [ow, oh] = pair(xfrm, 'chExt', 'cx', 'cy')
  const flip = (s, h, v) => {
    if (h) s.flipH = !s.flipH
    if (v) s.flipV = !s.flipV
    if (h !== v) s.rotation = -s.rotation
    for (const k of s.kids ?? []) { mirror(k, h, v); flip(k, h, v) }
  }
  const mirror = (s, h, v) => { const [x, y, w, t] = s.box; s.box = [h ? 1 - x - w : x, v ? 1 - y - t : y, w, t] }
  for (const s of members) {
    const [x, y] = pair(s.xfrm, 'off', 'x', 'y'), [w, h] = pair(s.xfrm, 'ext', 'cx', 'cy')
    s.box = [(x - ox) / (ow || 1), (y - oy) / (oh || 1), w / (ow || 1), h / (oh || 1)]
    mirror(s, flipH, flipV)
    if (flipH || flipV) flip(s, flipH, flipV)
  }
  return members
}

/** Everything in a drawing part, back to front, each with its cell anchor (from, and to or size). */
export function readDrawing(root, theme) {
  const corner = node => {
    const get = (name, max) => clamp(Math.trunc(number(kid(node, name)?.text, 0)), 0, max)
    return { c: get('col', 16383), dx: emu(get('colOff', 1e9)), r: get('row', 1048575), dy: emu(get('rowOff', 1e9)) }
  }
  return unwrap(root).flatMap(anchor => {
    if (!anchor.name.endsWith('Anchor')) return []
    const node = unwrap(anchor).find(k => OBJECTS.includes(k.name)), shape = node && readShape(node, theme, null)
    if (!shape) return []
    const from = kid(anchor, 'from'), to = kid(anchor, 'to'), pos = kid(anchor, 'pos')?.attrs, ext = kid(anchor, 'ext')?.attrs
    if (from && to) return [{ ...shape, from: corner(from), to: corner(to) }]
    if (!ext || !(from || pos)) return []
    const size = [clamp(emu(ext.cx), 0, 1e5), clamp(emu(ext.cy), 0, 1e5)]
    return [{ ...shape, from: from ? corner(from) : { c: 0, dx: 0, r: 0, dy: 0 }, shift: pos ? [clamp(emu(pos.x), 0, 1e5), clamp(emu(pos.y), 0, 1e5)] : [0, 0], size }]
  })
}

/** [width, height] of a PNG, JPEG or GIF, or null for anything else. */
export function imageSize(b) {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength), n = b.length
  if (n > 24 && v.getUint32(0) === 0x89504e47) return [v.getUint32(16), v.getUint32(20)]
  if (n > 10 && v.getUint32(0) === 0x47494638) return [v.getUint16(6, true), v.getUint16(8, true)]
  if (n > 4 && v.getUint16(0) === 0xffd8) {
    for (let p = 2; p + 9 < n && b[p] === 0xff; p += b[p + 1] === 0xff ? 1 : 2 + v.getUint16(p + 2)) {
      if (b[p + 1] >= 0xc0 && b[p + 1] <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(b[p + 1])) return [v.getUint16(p + 7), v.getUint16(p + 5)]
    }
  }
  return null
}

/** The shapes and all members of their groups. */
export const allShapes = shapes => shapes.flatMap(s => [s, ...allShapes(s.kids ?? [])])

// ---- Drawing ----

// Dash lengths of DrawingML presets, in line widths.
const DASH = { sysDot: [1, 1], sysDash: [3, 1], dot: [1, 3], dash: [4, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3], sysDashDot: [3, 1, 1, 1], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDotDot: [3, 1, 1, 1, 1, 1] }

// Parts of a shape in a darker or lighter colour. ECMA-376 does not say by how much.
const SHADE = { darken: '#00000066', darkenLess: '#00000033', lighten: '#ffffff66', lightenLess: '#ffffff33' }

/** Strokes the current path; nothing without a colour or width. */
export function stroke(ctx, { line, lineWidth, dash }) {
  if (!line || !lineWidth) return
  ctx.strokeStyle = line
  ctx.lineWidth = lineWidth
  ctx.setLineDash((DASH[dash] ?? []).map(n => n * lineWidth))
  ctx.stroke()
  ctx.setLineDash([])
}

/** `group`: the group around the shape whose fill it can have, with the transform of that group. */
export function drawShape(ctx, s, x, y, w, h, group) {
  if (s.kind === 'slicer') [x, y, w, h] = [Math.round(x), Math.round(y), Math.round(x + w) - Math.round(x), Math.round(y + h) - Math.round(y)]
  // The cell anchor of a shape turned by about 90 degrees holds the turned box; inside a group it is the unturned one.
  if (!s.box && Math.abs(Math.sin(s.rotation * Math.PI / 180)) > Math.SQRT1_2) [x, y, w, h] = [x + (w - h) / 2, y + (h - w) / 2, h, w]
  ctx.save()
  ctx.translate(x + w / 2, y + h / 2)
  ctx.rotate(s.rotation * Math.PI / 180)
  ctx.translate(-w / 2, -h / 2)
  drawShadows(ctx, s, w, h, false)
  if (s.kind === 'group') {
    if (s.fill?.kind && s.fill !== group?.fill) group = { ...s, w, h, at: ctx.getTransform(), paths: [{ trace: ctx => ctx.roundRect(0, 0, w, h, 0) }] }
    for (const k of s.kids) drawShape(ctx, k, k.box[0] * w, k.box[1] * h, k.box[2] * w, k.box[3] * h, group)
    drawShadows(ctx, s, w, h, true)
  }
  else if (s.kind === 'chart') {
    if (s.model) (s.model.draw ?? drawChart)(ctx, s.model, w, h)
    if (s.model && s.kids) drawChartShapes(ctx, s.kids, w, h)
  }
  else if (s.kind === 'slicer') { if (s.model) drawSlicer(ctx, s.model, w, h) }
  else if (s.kind === 'control') drawControl(ctx, s, w, h)
  else if (s.kind === 'line') drawConnector(ctx, s, w, h)
  else if (s.kind === 'diagram') drawDiagram(ctx, s, w, h)
  else {
    const radius = s.kind === 'roundRect' ? Math.min(w, h) * s.radius : 0
    const { box, paths } = (s.freeform ? calculate(s.freeform, w, h, 9525) : outline(s.kind, s.adjust, w, h)) ?? {
      paths: [{ stroke: true, trace: ctx => s.kind === 'ellipse' ? ctx.ellipse(w / 2, h / 2, w / 2, h / 2, 0, 0, 2 * Math.PI) : ctx.roundRect(0, 0, w, h, radius) }]
    }
    const rule = s.freeform ? 'evenodd' : 'nonzero' // parts of a freeform path that overlap are holes, whichever way they turn
    const flip = () => { ctx.translate(s.flipH ? w : 0, s.flipV ? h : 0); ctx.scale(s.flipH ? -1 : 1, s.flipV ? -1 : 1) }
    const trace = paths => {
      if (box) { ctx.save(); flip() }
      ctx.beginPath()
      for (const p of paths) p.trace(ctx)
      if (box) ctx.restore()
    }
    const filled = paths.filter(p => p.fill !== 'none')
    for (const p of s.fill ? filled : []) {
      trace([p])
      if (s.fill === group?.fill) { ctx.save(); ctx.setTransform(group.at); fillShape(ctx, s.fill, group, rule); ctx.restore() }
      else fillShape(ctx, s.fill, { ...s, paths: filled, w, h }, rule)
      if (SHADE[p.fill]) { ctx.fillStyle = SHADE[p.fill]; ctx.fill(rule) }
    }
    if (s.image) {
      const [l, t, r, b] = s.crop, { width, height } = s.image
      ctx.save()
      if (s.image.play && s.kind === 'rect' && !s.crop.some(Boolean)) { ctx.beginPath(); ctx.rect(-1, -1, w + 2, h + 2) } // their lines may reach one pixel out
      else trace(filled)
      ctx.clip(rule)
      flip()
      ctx.globalAlpha = s.alpha ?? 1
      if (s.image.play && l + r < 1 && t + b < 1) {
        const fullW = w / (1 - l - r), fullH = h / (1 - t - b)
        ctx.translate(-l * fullW, -t * fullH)
        s.image.play(ctx, fullW, fullH)
      } else if (l + r < 1 && t + b < 1) ctx.drawImage(s.image, l * width, t * height, (1 - l - r) * width, (1 - t - b) * height, 0, 0, w, h)
      ctx.restore()
    }
    drawShadows(ctx, s, w, h, true)
    for (const p of paths) {
      if (!p.stroke || !s.line) continue
      const lines = s.freeform && (s.head || s.tail) ? flatten(p.trace) : []
      if (lines.every(l => l.closed)) { trace([p]); stroke(ctx, s); continue }
      ctx.save()
      flip()
      for (const points of lines) drawLine(ctx, points.closed ? { ...s, head: false, tail: false } : s, points)
      ctx.restore()
    }
    if (s.text.length) {
      const [l, t, r, b] = box ?? [0, 0, w, h]
      ctx.translate(s.flipH ? w - r : l, s.flipV ? h - b : t)
      // Excel turns the text of a vertically flipped shape upside down, and leaves it alone in a horizontally flipped one.
      if (s.flipV && !s.turn?.level) { ctx.translate(r - l, b - t); ctx.scale(-1, -1) }
      // Text in a rectangle without a width, which some freeform shapes have, runs out of it.
      drawTextBox(ctx, box && r <= l ? { ...s, wrap: false, inset: [0, 0, 0, 0] } : s, r - l, b - t, box ? [0, 0] : s.kind === 'ellipse' ? [w * 0.1464, h * 0.1464] : s.note ? [0, 0] : [radius * 0.2929, radius * 0.2929])
    }
  }
  ctx.restore()
}

/** The points of a line from its head to its tail. Straight but for bent and curved connectors; curves become short pieces. */
function course({ preset, adjust, flipH, flipV }, w, h) {
  const points = []
  const lineTo = (x, y) => {
    const p = [flipH ? w - x : x, flipV ? h - y : y], last = points.at(-1) ?? [Infinity, 0]
    if (Math.hypot(p[0] - last[0], p[1] - last[1]) > 0.001) points.push(p) // a piece without a length has no direction for an arrowhead
  }
  let from
  const trace = {
    moveTo: (...p) => { lineTo(...p); from = p }, lineTo,
    bezierCurveTo(...n) {
      const at = (t, i) => (1 - t) ** 3 * from[i] + 3 * (1 - t) ** 2 * t * n[i] + 3 * (1 - t) * t * t * n[i + 2] + t ** 3 * n[i + 4]
      for (let i = 1; i <= 64; i++) lineTo(at(i / 64, 0), at(i / 64, 1))
      from = n.slice(4)
    }
  }
  const bent = /^(bent|curved)Connector\d$/.test(preset) && outline(preset, adjust, w, h)
  if (bent) bent.paths[0].trace(trace)
  else { lineTo(0, 0); lineTo(w, h) }
  return points
}

const drawConnector = (ctx, s, w, h) => drawLine(ctx, s, course(s, w, h))

/** Draws a line through points, with its arrowheads. */
function drawLine(ctx, s, points) {
  const { line, lineWidth, head, tail } = s
  if (!line || !lineWidth || points.length < 2) return
  const apart = ([x, y], [x2, y2]) => Math.hypot(x2 - x, y2 - y)
  /** An end at the first point of `path`: its angle, where the line stops, and how many points that leaves out. */
  const finish = (end, path) => {
    const [tip] = path, { length, stop } = endSize(end, lineWidth), i = path.findIndex(p => apart(tip, p) >= length)
    let from = path.at(i)
    if (i > 0) {
      // As in Excel, it points here from where the path is its length away, also around a corner.
      const [x, y] = path[i - 1], a = [x - tip[0], y - tip[1]], d = [from[0] - x, from[1] - y]
      const ad = a[0] * d[0] + a[1] * d[1], dd = d[0] ** 2 + d[1] ** 2, t = (Math.sqrt(Math.max(0, ad ** 2 + dd * (length ** 2 - a[0] ** 2 - a[1] ** 2))) - ad) / dd
      from = [x + d[0] * t, y + d[1] * t]
    }
    const angle = Math.atan2(tip[1] - from[1], tip[0] - from[0]), left = path.findIndex(p => apart(tip, p) > stop)
    return { tip, angle, stop, start: [tip[0] - Math.cos(angle) * stop, tip[1] - Math.sin(angle) * stop], cut: left < 0 ? path.length : left }
  }
  const a = finish(head, points), b = finish(tail, points.toReversed())
  if (points.slice(1).reduce((sum, p, i) => sum + apart(points[i], p), 0) > a.stop + b.stop) {
    ctx.save()
    ctx.beginPath()
    ctx.moveTo(...a.start) // stop inside the arrowhead, so that its tip stays sharp
    for (const p of points.slice(a.cut, points.length - b.cut)) ctx.lineTo(...p)
    ctx.lineTo(...b.start)
    ctx.lineJoin = 'round'
    stroke(ctx, s)
    ctx.restore()
  }
  drawEnd(ctx, head, ...a.tip, a.angle, s)
  drawEnd(ctx, tail, ...b.tip, b.angle, s)
}

/** Does something with the space that a font has between its letters. */
function spaced(ctx, { spacing }, scale, use) {
  if (!spacing) return use()
  ctx.letterSpacing = `${spacing * scale}px`
  try { return use() } finally { ctx.letterSpacing = '0px' }
}

/** Width at a large size, scaled down: at small ones a canvas may round every letter to whole pixels, unlike Excel. */
function levelWidth(ctx, font, text) {
  return spaced(ctx, font, 64, () => { ctx.font = cssFont({ ...font, size: font.size * 64 }); return ctx.measureText(text).width / 64 })
}

/**
 * Breaks paragraphs into lines: [{ align, width, height, font, parts: [{ font, text }], left, room, bullet, space, gap }]; width is without
 * spaces at the end. `left` and `room` are where the line can be, `gap` the space above it, `bullet` its [{ font, text }] at `hang` px from `left`.
 */
export function layoutText(ctx, text, inner, wrap = true, textWidth = levelWidth) {
  const lines = []
  let after = null // the space below the last paragraph
  const whole = inner
  for (const { align, runs, look, first, last } of text) {
    let line, end, begun = false
    const start = () => {
      lines.push(line = { align, width: 0, parts: [], fonts: [], left: look?.left ?? 0, space: look?.space })
      end = 0
      if (look && first && !begun) {
        line.before = [after, look.before]
        if (look.bullet) {
          line.bullet = look.bullet
          // The text stands at its margin, or right after a bullet that reaches further.
          const hang = look.indent + look.bullet.reduce((sum, b) => sum + textWidth(ctx, b.font, b.text), 0)
          line.hang = look.indent - Math.max(0, hang)
          line.left += Math.max(0, hang)
        } else line.left += look.indent
      }
      begun = true
      inner = line.room = Math.max(1, whole - line.left - (look?.right ?? 0))
    }
    const add = (font, piece) => {
      const last = line.parts.at(-1), width = textWidth(ctx, font, piece)
      if (last?.font === font) last.text += piece
      else line.parts.push({ font, text: piece })
      line.fonts.push(font)
      end += width
      if (piece.trim()) line.width = end - (/\s$/.test(piece) ? textWidth(ctx, font, /\s+$/.exec(piece)[0]) : 0)
    }
    start()
    // Runs are only a change of font: a word or its punctuation can go on in the next one.
    let run = 0, used = 0
    for (const [unit] of runs.map(r => r.text).join('').matchAll(UNITS)) {
      const pieces = []
      for (let rest = unit; rest;) {
        const { font, text } = runs[run], piece = text.slice(used, used + rest.length)
        if (piece) pieces.push([font, piece])
        rest = rest.slice(piece.length)
        used += piece.length
        if (used >= text.length && run < runs.length - 1) { run++; used = 0 }
      }
      const width = drop => pieces.reduce((sum, [font, piece], i) => sum + textWidth(ctx, font, i === pieces.length - 1 ? piece.slice(0, piece.length - drop) : piece), 0)
      // A comma or full stop may stand outside the box.
      const need = wrap && unit.trim() ? width(/[、。，．,.]$/.test(unit) ? 1 : 0) : 0
      if (need && end && end + need > inner) start()
      for (const [font, piece] of pieces) {
        if (need <= inner) add(font, piece)
        else for (const ch of piece) { if (end && end + textWidth(ctx, font, ch) > inner) start(); add(font, ch) }
      }
    }
    if (!line.fonts.length) line.fonts.push(runs[0].font)
    if (last) after = look.after
  }
  for (const line of lines) {
    line.font = line.fonts.reduce((a, b) => shapeLineHeight(b) > shapeLineHeight(a) ? b : a)
    line.natural = line.height = line.font.height ?? shapeLineHeight(line.font)
    if (line.space) line.height = line.space.px ?? line.natural * line.space.times
  }
  const size = (space, line) => space ? space.px ?? space.times * line.natural : 0
  for (const [i, line] of lines.entries()) line.gap = i && line.before ? size(line.before[0], lines[i - 1]) + size(line.before[1], line) : 0
  return lines
}

/** Px from the top of a line to its base line. As measured in Excel, that is at three quarters of a line with a height of its own. */
const baseOf = (line, ascent, descent) => line.space && line.space.times !== 1 ? line.height * 0.75 : (line.height - ascent - descent) / 2 + ascent

export function drawTextBox(ctx, box, w, h, pad = [0, 0]) {
  if (box.turn) { [box, w, h] = turnBox(ctx, box, w, h, pad); pad = [0, 0] }
  const { text, inset, wrap, valign, clip, turn } = box, [padX, padY] = pad, upright = turn?.upright
  const left = inset[0] + padX, top = inset[1] + padY, inner = Math.max(1, w - left - inset[2] - padX)
  const lines = layoutText(ctx, text, inner, wrap, upright && ((ctx, font, text) => verticalLength(ctx, font, text, upright, levelWidth)))
  const extent = line => { ctx.font = cssFont(line.font); const { fontBoundingBoxAscent: a, fontBoundingBoxDescent: d } = ctx.measureText('0'); return [a, d] }
  // Below its base line, the last line takes no more than it would without a height of its own.
  const end = lines.at(-1), [up, down] = end ? extent(end) : [0, 0], spare = end?.space ? Math.max(0, end.height - baseOf(end, up, down) - (end.natural + down - up) / 2) : 0
  const total = lines.reduce((sum, l) => sum + l.height + l.gap, -spare), room = h - top - inset[3] - padY
  let y = top + (valign === 'center' ? (room - total) / 2 : valign === 'bottom' ? room - total : 0)
  if (clip) {
    ctx.beginPath()
    ctx.rect(0, 0, w, h)
    ctx.clip()
  }
  ctx.textAlign = 'left'
  for (const line of lines) {
    const { align, parts, height } = line, [ascent, descent] = extent(line)
    y += line.gap
    const lineTop = turn?.ltr ? h - y - height : y, base = lineTop + baseOf(line, ascent, descent), middle = base + (descent - ascent) / 2
    // Aligned by the width it is drawn with, which can differ a little from the one lines are broken by.
    const level = (ctx, font, text) => spaced(ctx, font, 1, () => { ctx.font = cssFont(font); return ctx.measureText(text).width })
    const drawn = (part, text = part.text) => upright ? verticalLength(ctx, part.font, text, upright, level) : level(ctx, part.font, text)
    const width = parts.reduce((sum, p, i) => sum + drawn(p, i === parts.length - 1 ? p.text.trimEnd() : p.text), 0)
    const start = left + line.left + (align === 'center' ? (line.room - width) / 2 : align === 'right' ? line.room - width : 0)
    let x = start + (line.hang ?? 0)
    for (const part of [...line.bullet ?? [], ...parts]) {
      if (part === parts[0]) x = start
      const w = drawn(part)
      ctx.font = cssFont(part.font)
      ctx.fillStyle = part.font.color
      if (upright) drawVertical(ctx, part.font, part.text, x, middle, base, upright, level)
      else spaced(ctx, part.font, 1, () => ctx.fillText(part.text, x, base))
      drawLines(ctx, part.font, x, base, w)
      x += w
    }
    y += height
  }
}
