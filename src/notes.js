import { drawShape, stroke } from './drawing.js'
import { shapeLineHeight } from './fonts.js'
import { px } from './text.js'
import { flag, isOn, kid, kids, number, parseXml } from './xml.js'

// As measured in Excel for Mac 16.94.
const NOTE = '#ff0000', THREAD = '#6b67da', RESOLVED = '#797472'

// ---- Reading ----

const UNITS = { pt: 96 / 72, px: 1, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 }
/** Px of a VML length such as "0.75pt". */
const length = (text, fallback) => {
  const [, n, unit] = /^\s*([\d.]{1,20})(pt|px|in|cm|mm)\s*$/.exec(text ?? '') ?? []
  return unit && n >= 0 ? Math.min(1000, n * UNITS[unit]) : fallback
}
const isOff = value => /^\s*(f|false|0)\s*$/i.test(value ?? '')

// The colour names of HTML, which VML shares.
const NAMES = {
  black: '#000000', silver: '#c0c0c0', gray: '#808080', white: '#ffffff', maroon: '#800000', red: '#ff0000', purple: '#800080', fuchsia: '#ff00ff',
  green: '#008000', lime: '#00ff00', olive: '#808000', yellow: '#ffff00', navy: '#000080', blue: '#0000ff', teal: '#008080', aqua: '#00ffff'
}
/** A VML colour: "#ffffe1", "#ff9", "yellow" or, with an index into the palette, "infoBackground [80]". */
function vmlColor(text, color, fallback) {
  const hex = /^\s*#([\da-f]{6}|[\da-f]{3})(?![\da-f])/i.exec(text)?.[1], indexed = /\[(\d+)\]/.exec(text)?.[1]
  if (hex) return '#' + (hex.length === 3 ? hex.replace(/./g, '$&$&') : hex).toLowerCase()
  return (indexed && color({ attrs: { indexed } })) || NAMES[text.trim().toLowerCase()] || fallback
}

/** Height of a line in a note. Tahoma 9 gives 15 px. */
const lineHeight = font => Math.ceil(/^tahoma$/i.test(font.name) ? px(font) * 1.207 : shapeLineHeight(font))

/** Paragraphs of the text of a note, in the form that shapes use. */
function readText(node, align, { color, unescape, plain }) {
  const lines = [[]]
  for (const k of node?.kids ?? []) {
    if (k.name !== 't' && k.name !== 'r') continue
    const p = kid(k, 'rPr'), font = !p ? { ...plain } : {
      name: kid(p, 'rFont')?.attrs.val ?? plain.name, size: Math.min(409, number(kid(p, 'sz')?.attrs.val, plain.size)) || plain.size,
      bold: flag(p, 'b'), italic: flag(p, 'i'), strike: flag(p, 'strike'),
      underline: !!kid(p, 'u') && kid(p, 'u').attrs.val !== 'none', color: color(kid(p, 'color')) ?? '#000000'
    }
    font.height = lineHeight(font)
    const text = unescape(k.name === 't' ? k.text : kids(k, 't').map(t => t.text).join(''))
    for (const [i, part] of text.split('\n').entries()) {
      if (i) lines.push([])
      if (part || !lines.at(-1).length) lines.at(-1).push({ text: part, font })
    }
  }
  return lines.some(runs => runs.some(r => r.text)) ? lines.map(runs => ({ align, runs })) : []
}

/** The box of a note that is always visible, as a shape for drawNote; null for the others. */
function readBox(shape, notes, tools) {
  const data = shape.kids.find(k => k.name === 'ClientData' && k.attrs.ObjectType === 'Note'), text = name => kid(data, name)?.text.trim()
  if (text('Visible') === undefined || isOff(text('Visible'))) return null
  const cell = { r: number(text('Row'), -1), c: number(text('Column'), -1) }, note = notes.get(cell.r * 16384 + cell.c)
  const anchor = (text('Anchor') ?? '').split(',').map(n => Math.trunc(+n))
  if (!note || anchor.length !== 8 || !anchor.every(n => n >= 0)) return null
  const corner = ([c, dx, r, dy]) => ({ c: Math.min(c, 16383), dx, r: Math.min(r, 1048575), dy })
  const { fillcolor = 'white', filled, strokecolor = 'black', stroked, strokeweight, type, insetmode } = shape.attrs
  const shadow = kid(shape, 'shadow')?.attrs, box = kid(shape, 'textbox')?.attrs, inset = box?.inset?.split(',') ?? []
  const auto = (insetmode ?? box?.insetmode) === 'auto', align = text('TextHAlign')?.toLowerCase()
  return {
    note: cell, from: corner(anchor), to: corner(anchor.slice(4)), rotation: 0, kind: { 2: 'roundRect', 3: 'ellipse' }[/_t(\d+)$/.exec(type)?.[1]] ?? 'rect', radius: 1 / 6,
    fill: isOff(filled) ? null : vmlColor(fillcolor, tools.color, '#ffffe1'),
    line: isOff(stroked) ? null : vmlColor(strokecolor, tools.color, '#000000'), lineWidth: length(strokeweight, 1),
    // Excel leaves out `on` where there is no shadow, although true is its default.
    shadow: shadow?.on && !isOff(shadow.on) ? vmlColor(shadow.color ?? 'gray', tools.color, '#000000') : null,
    shift: [0, 1].map(i => length(shadow?.offset?.split(',')[i], 8 / 3)),
    text: readText(note, ['center', 'right'].includes(align) ? align : 'left', tools), wrap: true, clip: true,
    valign: { center: 'center', bottom: 'bottom' }[text('TextVAlign')?.toLowerCase()] ?? 'top',
    inset: [9.6, 4.8, 9.6, 4.8].map((standard, i) => auto ? [2, 1, 2, 1][i] : length(inset[i], standard))
  }
}

/**
 * Notes and threaded comments of a sheet, from the XML of those parts and of the legacy drawings:
 * { marks: [{ r, c, thread, done }], boxes: shapes }. `tools`: { color, unescape, parseRef, plain (font), warn }
 */
export function readNotes({ comments, threads, drawings }, tools) {
  const notes = new Map(), marks = new Map(), boxes = [], refs = new Map() // refs: id of a thread -> its cell
  const parse = (xml, use) => { try { use(parseXml(xml)) } catch { tools.warn('a part with comments cannot be read') } }
  const mark = (ref, thread, done = false) => {
    const cell = tools.parseRef(ref)
    if (cell) marks.set(cell.r * 16384 + cell.c, { ...cell, thread, done })
    return cell
  }
  for (const xml of threads) {
    parse(xml, root => { for (const { attrs } of kids(root, 'threadedComment')) if (!attrs.parentId) refs.set(attrs.id?.toLowerCase(), [attrs.ref, isOn(attrs.done)]) })
  }
  for (const xml of comments) {
    parse(xml, root => {
      const authors = kids(kid(root, 'authors'), 'author').map(a => /^\s*tc=(\S+)/i.exec(a.text)?.[1].toLowerCase())
      for (const node of kids(kid(root, 'commentList'), 'comment')) {
        // A thread also has a note with a hint for older versions of Excel. Its text is not shown, but its cell counts.
        const id = authors[node.attrs.authorId], thread = refs.has(id), cell = mark(node.attrs.ref, thread, refs.get(id)?.[1])
        if (thread) refs.delete(id)
        else if (cell) notes.set(cell.r * 16384 + cell.c, kid(node, 'text'))
      }
    })
  }
  for (const [ref, done] of refs.values()) mark(ref, true, done)
  for (const xml of notes.size ? drawings : []) {
    // <br> is often not closed in these parts.
    parse(xml.replace(/<br\s*>/gi, '<br/>'), root => { for (const shape of root.kids) { const box = readBox(shape, notes, tools); if (box) { boxes.push(box); notes.delete(box.note.r * 16384 + box.note.c) } } })
  }
  return { marks: [...marks.values()], boxes }
}

// ---- Drawing ----

/** The mark in the upper right corner of a cell: a red triangle for a note, a flag for a thread, which is grey when it is resolved. */
export function drawMark(ctx, { thread, done }, [x, y, w, h], rtl) {
  const side = rtl ? x + 1 : x + w, inward = rtl ? 1 : -1, top = y + 1
  ctx.save()
  ctx.beginPath()
  ctx.rect(x + 1, top, w - 1, h - 1)
  ctx.clip()
  ctx.beginPath()
  for (const [dx, dy] of thread ? [[8, 0], [0, 0], [0, 8], [4, 4], [8, 4]] : [[6, 0], [0, 0], [0, 6]]) ctx.lineTo(side + inward * dx, top + dy)
  ctx.fillStyle = done ? RESOLVED : thread ? THREAD : NOTE
  ctx.fill()
  ctx.restore()
}

/** The box of a note, and the arrow from its nearest corner to `cell`; none if that is hidden. */
export function drawNote(ctx, s, x, y, w, h, cell, rtl) {
  if (!w || !h) return
  if (s.shadow) drawShape(ctx, { ...s, fill: s.shadow, line: null, text: [] }, x + s.shift[0], y + s.shift[1], w, h)
  if (cell) drawArrow(ctx, s, x, y, w, h, cell, rtl)
  drawShape(ctx, s, x, y, w, h)
}

function drawArrow(ctx, s, x, y, w, h, [cellX, cellY, cellW], rtl) {
  const tip = [cellX + (rtl ? 0 : cellW) + 0.5, cellY + 1.5], end = [tip[0] < x + w / 2 ? x : x + w, tip[1] < y + h / 2 ? y : y + h]
  const size = Math.hypot(end[0] - tip[0], end[1] - tip[1]), inside = tip[0] > x && tip[0] < x + w && tip[1] > y && tip[1] < y + h
  if (s.line && size && !inside) {
    const ux = (end[0] - tip[0]) / size, uy = (end[1] - tip[1]) / size, d = Math.min(5, size), base = [tip[0] + ux * d, tip[1] + uy * d]
    ctx.beginPath()
    ctx.moveTo(...base)
    ctx.lineTo(...end)
    stroke(ctx, { line: s.line, lineWidth: 1 })
    ctx.beginPath()
    ctx.moveTo(...tip)
    ctx.lineTo(base[0] - uy * 3, base[1] + ux * 3)
    ctx.lineTo(base[0] + uy * 3, base[1] - ux * 3)
    ctx.fillStyle = s.line
    ctx.fill()
  }
}
