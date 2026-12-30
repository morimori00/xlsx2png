import { drawTextBox, layoutText } from './drawing.js'
import { cssFont } from './text.js'
import { kid, kids, number } from './xml.js'

const FACE = '#f0f0f0', SHADOW = '#a0a0a0', DARK = '#696969', GLYPH = '#606060', THUMB = '#cdcdcd', SELECTED = '#0078d7'
const KINDS = ['button', 'checkbox', 'radio', 'label', 'gbox', 'drop', 'list', 'scroll', 'spin']
const SYSTEM = { window: '#ffffff', windowtext: '#000000', buttonface: FACE, auto: '#000000' }
/** Lists and drop-downs do not store a font: Excel uses the one of Windows dialogs. */
const LIST_FONT = { name: 'Tahoma', size: 8, color: '#000000' }, ROW = 13
const MARK = 13 // px: side of a check box or option button
const clamp = (n, low, high) => Math.min(high, Math.max(low, n))
const on = v => /^(1|t|true)$/i.test(v ?? '')

// ---- Reading ----

/** VML colour such as "#ffc [26]" or "window [65]" as a CSS one. */
const cssColor = (value, fallback) => {
  const name = (value ?? '').trim().split(/\s/)[0]
  return SYSTEM[name.toLowerCase()] ?? (/^(#[\da-f]{3}|#[\da-f]{6}|[a-z]+)$/i.test(name) ? name : fallback)
}

/** Paragraphs for drawTextBox from the HTML in a VML text box: a <div> for each, with runs in <font>. */
function readHtml(box, theme) {
  const runs = (node, font, depth = 0) => {
    if (depth > 50) return []
    const { face, size, color } = node.attrs, own = { ...font }
    if (face) theme.fonts.add(own.name = face)
    if (size !== undefined) own.size = clamp(number(size, 160) / 20, 1, 409)
    if (color) own.color = cssColor(color, font.color)
    const key = { b: 'bold', i: 'italic', u: 'underline', s: 'strike' }[node.name]
    if (key) own[key] = true
    return [{ text: node.text.replace(/[ \t\r\n]+/g, ' '), font: own }, ...node.kids.flatMap(k => runs(k, own, depth + 1))]
  }
  return kids(box, 'div').flatMap(div => {
    const align = /text-align:\s*(center|right)/.exec(div.attrs.style)?.[1] ?? 'left', lines = [[]]
    // Spaces between the runs are only there to format the file.
    for (const { text, font } of runs({ ...div, text: '' }, { name: 'Tahoma', size: 8, color: '#000000' })) {
      for (const [i, piece] of text.split(/ ?\v ?/).entries()) {
        if (i) lines.push([])
        if (piece) lines.at(-1).push({ text: piece, font })
      }
    }
    return lines.map(line => ({ align, runs: line.length ? line : [{ text: '', font: LIST_FONT }] }))
  })
}

/** The settings of a control: { attrs, items, selected }, from <formControlPr> or, in older files, the ClientData in the VML. */
export function readState(node, attrs = node.attrs, items = kids(kid(node, 'itemLst'), 'item').map(k => k.attrs.val ?? '')) {
  const own = Object.fromEntries(Object.entries(attrs).map(([k, v]) => [k.toLowerCase(), v]))
  return { attrs: own, items, selected: /^(multi|extend)/i.test(own.seltype) ? new Set((own.multisel ?? '').split(',').map(Number)) : null }
}

/**
 * Form controls, and the preview pictures of ActiveX controls and embedded objects, by shape number. `xml` is the VML
 * part, `states` the results of readState by shape number, which files since Excel 2010 have and which then count.
 */
export function readControls(root, states, theme) {
  const found = new Map()
  const visit = (node, depth = 0) => {
    for (const shape of node.kids) {
      const { attrs } = shape, data = kid(shape, 'ClientData')
      if (shape.name === 'group' && depth < 50) visit(shape, depth + 1)
      if (!data || /visibility:\s*hidden/.test(attrs.style)) continue
      const id = /_s(\d+)$/.exec(attrs.spid ?? attrs.id)?.[1] ?? `?${found.size}`
      const own = Object.fromEntries(data.kids.map(k => [k.name.toLowerCase(), k.text.trim() || '1']))
      const { attrs: state, items, selected } = states.get(id) ?? readState(data, own, kids(data, 'ListItem').map(k => k.text))
      const control = (state.objecttype ?? data.attrs.ObjectType ?? '').toLowerCase(), preview = kid(shape, 'imagedata')?.attrs.relid
      const [c, dx, r, dy, c2, dx2, r2, dy2] = (own.anchor ?? '').split(',').map(v => clamp(Math.trunc(number(v, 0)), 0, 1048575))
      const place = dy2 === undefined ? {} : { from: { c: Math.min(c, 16383), dx, r, dy }, to: { c: Math.min(c2, 16383), dx: dx2, r: r2, dy: dy2 } }
      if (on(own.uiobj)) continue
      if (control === 'pict' && preview) found.set(id, { ...place, kind: 'rect', rotation: 0, preview, crop: [0, 0, 0, 0], text: [] })
      if (!KINDS.includes(control)) continue
      if (control === 'drop' || control === 'list') theme.fonts.add(LIST_FONT.name)
      const colored = ['checkbox', 'radio', 'label'].includes(control), shown = v => colored && !/^f/i.test(v ?? 't')
      found.set(id, {
        ...place, kind: 'control', rotation: 0, control, flat: on(state.nothreed) || on(state.nothreed2),
        checked: { checked: 1, mixed: 2 }[state.checked?.toLowerCase()] ?? number(state.checked, 0),
        sel: number(state.sel, 0), val: number(state.val, 0), min: number(state.min, 0), max: number(state.max, 100),
        dx: clamp(number(state.dx, 16), 0, 100), horizontal: on(state.horiz), bare: /^simple$/i.test(state.dropstyle), range: state.fmlarange?.slice(0, 1000), items, selected,
        fill: shown(attrs.filled) ? cssColor(attrs.fillcolor, '#ffffff') : null, line: shown(attrs.stroked) ? cssColor(attrs.strokecolor, '#000000') : null,
        text: readHtml(kid(shape, 'textbox'), theme), valign: { center: 'center', bottom: 'bottom' }[own.textvalign?.toLowerCase()] ?? 'top'
      })
    }
  }
  visit(root)
  return found
}

// ---- Drawing: as Excel for Windows does ----

const rect = (ctx, color, x, y, w, h) => { ctx.fillStyle = color; ctx.fillRect(x, y, w, h) }

/** A line of 1 px around a box: one colour on the left and top, one on the right and bottom. */
function frame(ctx, first, last, x, y, w, h) {
  rect(ctx, first, x, y, w, 1)
  rect(ctx, first, x, y, 1, h)
  rect(ctx, last, x, y + h - 1, w, 1)
  rect(ctx, last, x + w - 1, y, 1, h)
}

function raised(ctx, x, y, w, h) {
  rect(ctx, FACE, x, y, w, h)
  frame(ctx, FACE, '#000000', x, y, w, h)
  frame(ctx, '#ffffff', SHADOW, x + 1, y + 1, w - 2, h - 2)
}

function sunken(ctx, x, y, w, h) {
  frame(ctx, SHADOW, '#ffffff', x, y, w, h)
  frame(ctx, DARK, '#e3e3e3', x + 1, y + 1, w - 2, h - 2)
}

function polygon(ctx, color, points) {
  ctx.beginPath()
  for (const [x, y] of points) ctx.lineTo(x, y)
  ctx.fillStyle = color
  ctx.fill()
}

/** A raised button with a triangle half as wide as its shorter side; `up` is 1 or -1. */
function arrowButton(ctx, x, y, w, h, up) {
  raised(ctx, x, y, w, h)
  const half = Math.min(w, h) / 4, cx = x + w / 2, cy = y + h / 2
  polygon(ctx, '#000000', [[cx - half, cy + up * half / 2], [cx, cy - up * half / 2], [cx + half, cy + up * half / 2]])
}

/** `at` is the position of the thumb from 0 to 1, null for no thumb; `size` its share of the track. */
function scrollBar(ctx, x, y, w, h, horizontal, at, size = 0) {
  const thick = horizontal ? h : w, length = horizontal ? w : h, end = Math.min(thick, length / 2), track = length - 2 * end
  rect(ctx, FACE, x, y, w, h)
  const thumb = Math.round(Math.max(track * size, thick * 3 / 8)), start = Math.round(end + (track - thumb) * at)
  if (at !== null && thumb <= track) rect(ctx, THUMB, ...(horizontal ? [x + start, y, thumb, h] : [x, y + start, w, thumb]))
  ctx.strokeStyle = GLYPH
  ctx.lineWidth = thick * 0.1
  ctx.setLineDash([])
  const s = thick * 0.17
  for (const [along, d] of [[end / 2, 1], [length - end / 2, -1]]) {
    const point = (a, b) => horizontal ? [x + along + a, y + thick / 2 + b] : [x + thick / 2 + b, y + along + a]
    ctx.beginPath()
    ctx.moveTo(...point(d * s / 2, -s))
    ctx.lineTo(...point(-d * s / 2, 0))
    ctx.lineTo(...point(d * s / 2, s))
    ctx.stroke()
  }
}

const MAX_ROWS = 20000
const rows = new WeakMap() // canvas: rows of lists drawn on it
/** One line of a list in a box of the given height. False if there are too many of them. */
function listText(ctx, text, color, x, y, h, w) {
  const n = (rows.get(ctx.canvas) ?? 0) + 1
  rows.set(ctx.canvas, n)
  if (n > MAX_ROWS) return false
  ctx.font = cssFont(LIST_FONT)
  ctx.textAlign = 'left'
  ctx.fillStyle = color
  const { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText('0')
  ctx.fillText(text.slice(0, clamp(Math.ceil(w), 100, 2000)).replace(/\s/g, ' '), x, y + (h - ascent - descent) / 2 + ascent)
}

const DRAW = {
  button(ctx, s, w, h) {
    raised(ctx, 0, 0, w, h)
    drawText(ctx, s, w, h)
  },
  label: drawText,
  checkbox(ctx, s, w, h) {
    const x = 6, y = markTop(s, h)
    rect(ctx, s.checked === 2 ? '#c0c0c0' : '#ffffff', x, y, MARK, MARK)
    if (s.flat) frame(ctx, '#000000', '#000000', x, y, MARK, MARK)
    else sunken(ctx, x, y, MARK, MARK)
    if (s.checked === 1) polygon(ctx, '#000000', [[3, 5], [5.5, 7.4], [10, 3], [10, 5.8], [5.5, 10.2], [3, 7.8]].map(([a, b]) => [x + a, y + b]))
    drawText(ctx, s, w, h, x + MARK)
  },
  radio(ctx, s, w, h) {
    const x = 6 + MARK / 2, y = markTop(s, h) + MARK / 2
    const circle = (r, from = 0, turn = 2) => { ctx.beginPath(); ctx.arc(x, y, r, from * Math.PI, (from + turn) * Math.PI) }
    ctx.setLineDash([])
    ctx.lineWidth = 1
    circle(6)
    ctx.fillStyle = '#ffffff'
    ctx.fill()
    for (const [color, r, from] of s.flat ? [['#000000', 6, 0], ['#000000', 6, 1]] : [[SHADOW, 6, 0.75], ['#ffffff', 6, 1.75], [DARK, 5, 0.75], ['#e3e3e3', 5, 1.75]]) {
      circle(r, from, 1)
      ctx.strokeStyle = color
      ctx.stroke()
    }
    if (s.checked) {
      circle(3.4)
      ctx.fillStyle = '#000000'
      ctx.fill()
    }
    drawText(ctx, s, w, h, 6 + MARK)
  },
  gbox(ctx, s, w, h) {
    const [line] = s.text.length ? layoutText(ctx, s.text, w, false) : [], end = line?.width ? Math.min(w, 23 + line.width) : 8
    ctx.save()
    ctx.beginPath() // everything but the gap for the title
    ctx.rect(0, 0, 8, h)
    ctx.rect(8, 2, Math.max(0, end - 8), h)
    ctx.rect(end, 0, w, h)
    ctx.clip()
    if (s.flat) frame(ctx, '#000000', '#000000', 0, 0, w, h)
    else {
      frame(ctx, '#ffffff', '#ffffff', 1, 1, w - 1, h - 1)
      frame(ctx, SHADOW, SHADOW, 0, 0, w - 1, h - 1)
    }
    ctx.restore()
    let x = 13
    ctx.textAlign = 'left'
    for (const { font, text } of line?.parts ?? []) {
      ctx.font = cssFont(font)
      ctx.fillStyle = font.color
      ctx.fillText(text, x, font.size) // its capitals start at the line
      x += ctx.measureText(text).width
    }
  },
  drop(ctx, s, w, h) {
    const side = Math.max(0, Math.min(h - 2, w - 2)), edge = s.flat ? 1 : 2
    if (!s.bare) {
      rect(ctx, '#ffffff', 0, 0, w, h)
      listText(ctx, s.items[s.sel - 1] ?? '', '#000000', edge + 3, 0, h, w)
      if (s.flat) frame(ctx, '#828790', '#828790', 0, 0, w, h)
      else sunken(ctx, 0, 0, w, h)
    }
    arrowButton(ctx, w - edge - side, edge, side, Math.max(0, h - 2 * edge), -1)
  },
  list(ctx, s, w, h) {
    const edge = s.flat ? 1 : 2, bar = Math.min(s.dx, w / 2), shown = Math.max(1, Math.floor((h - 2 * edge) / ROW)), hidden = s.items.length - shown
    const top = clamp(Math.trunc(s.val), 0, Math.max(0, hidden)), right = w - edge - bar
    rect(ctx, '#ffffff', 0, 0, w, h)
    ctx.save()
    ctx.beginPath()
    ctx.rect(edge, edge, Math.max(0, right - 1 - edge), h)
    ctx.clip()
    for (const [i, item] of s.items.slice(top, top + shown).entries()) {
      const y = edge + 1 + i * ROW, chosen = s.selected ? s.selected.has(top + i + 1) : s.sel === top + i + 1
      if (chosen) rect(ctx, SELECTED, edge, y, w, ROW)
      if (listText(ctx, item, chosen ? '#ffffff' : '#000000', edge + 3, y, ROW, w) === false) break
    }
    ctx.restore()
    scrollBar(ctx, right, edge, bar, h - 2 * edge, false, hidden > 0 ? top / hidden : null, shown / s.items.length)
    if (s.flat) frame(ctx, '#000000', '#000000', 0, 0, w, h)
    else sunken(ctx, 0, 0, w, h)
  },
  scroll: (ctx, s, w, h) => scrollBar(ctx, 0, 0, w, h, s.horizontal, s.max > s.min ? clamp((s.val - s.min) / (s.max - s.min), 0, 1) : 0),
  spin(ctx, s, w, h) {
    const half = Math.round(h / 2)
    arrowButton(ctx, 0, 0, w, half, 1)
    arrowButton(ctx, 0, half, w, h - half, -1)
  }
}

const markTop = ({ valign }, h) => valign === 'top' ? 2 : Math.round(valign === 'bottom' ? h - MARK - 2 : (h - MARK) / 2)

function drawText(ctx, s, w, h, left = 0) {
  // The margins that Excel gives these texts in the drawing part.
  if (s.text.length) drawTextBox(ctx, { ...s, wrap: true, clip: true, inset: [left + 3, 2, left ? 0 : 3, 2] }, w, h)
}

export function drawControl(ctx, s, w, h) {
  if (!(w > 0 && h > 0)) return
  ctx.save()
  ctx.beginPath()
  ctx.rect(0, 0, w, h)
  ctx.clip()
  if (s.fill) rect(ctx, s.fill, 0, 0, w, h)
  if (s.line) frame(ctx, s.line, s.line, 0, 0, w, h)
  DRAW[s.control](ctx, s, w, h)
  ctx.restore()
}
