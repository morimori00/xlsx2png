import { wraps } from './align.js'
import { lineHeight, SCRIPTS } from './fonts.js'
import { visualOrder } from './rtl.js'
import { cssFont, drawLines, px, readUnderline, UNITS } from './text.js'
import { flag, kid, kids, number } from './xml.js'

const PAD = 3 // px between the cell edge and its text, as in render.js

/**
 * Runs of an <si> or <is> whose joined text is `text`: [{ text, font }], or undefined if all of it looks like its cell.
 * font is null for a run in the font of the cell. Name and size that another run leaves out are those of the standard font of the
 * workbook, as in Excel for Mac; whatever else is missing is off.
 */
export function readRuns(node, text, { color, font: standard }, unescape) {
  const runs = (node?.kids ?? []).filter(k => k.name === 't' || k.name === 'r').map(k => {
    const props = kid(k, 'rPr'), size = number(kid(props, 'sz')?.attrs.val, 0), script = kid(props, 'vertAlign')?.attrs.val
    return {
      text: unescape(k.name === 't' ? k.text : kids(k, 't').map(t => t.text).join('')),
      font: props ? {
        name: kid(props, 'rFont')?.attrs.val || standard.name, size: size > 0 ? Math.min(409, size) : standard.size,
        bold: flag(props, 'b'), italic: flag(props, 'i'), strike: flag(props, 'strike'),
        underline: readUnderline(kid(props, 'u')), color: color(kid(props, 'color')) ?? '#000000', script: SCRIPTS[script] ? script : undefined
      } : null
    }
  }).filter(run => run.text)
  return runs.some(run => run.font) && runs.map(run => run.text).join('') === text ? runs : undefined
}

/** Names of all fonts in the runs of the cells. */
export const runFonts = cells => [...new Set(cells.map(cell => cell.runs))].flatMap(runs => runs?.flatMap(run => run.font?.name ?? []) ?? [])

/**
 * The runs of a cell with complete fonts. They are worked out when needed: many cells can share one long string.
 * As in Excel for Mac, tables and conditional formats only change those in the font of the cell.
 * `ratio` shrinks the runs to fit; the font of the cell itself is then already smaller.
 */
const cellRuns = ({ runs, style }, ratio) => runs.map(run => {
  const own = run.font, font = own ? { ...own, size: Math.max(1, own.size * ratio) } : style.font
  return { text: run.text, font, css: cssFont(font) }
})

/**
 * Lines of a cell with runs: [{ parts: [{ text, font, css, width }], width, font (the highest one), height }]. Without `width` all
 * is one line; Infinity breaks at line feeds only. Lines far below `room` px are left out. `letters`: that many letters, one per line.
 */
export function richLines(ctx, cell, { width, letters, ratio = 1, room = Infinity } = {}) {
  const runs = cellRuns(cell, ratio), starts = [], before = [0]
  const measure = (run, text) => { ctx.font = run.css; return ctx.measureText(text).width }
  let text = ''
  for (const run of runs) {
    if (width === undefined) run.text = run.text.replaceAll('\n', '')
    starts.push(text.length)
    text += run.text
    before.push(before.at(-1) + measure(run, run.text))
  }
  /** Index of the run with character i. */
  const runAt = i => {
    let low = 0, high = runs.length - 1
    while (low < high) { const mid = (low + high + 1) >> 1; if (starts[mid] <= i) low = mid; else high = mid - 1 }
    return low
  }
  const trimmed = (from, to) => { while (to > from && /\s/.test(text[to - 1])) to--; return to }
  const widthOf = (from, to) => {
    if (to <= from) return 0
    const a = runAt(from), b = runAt(to - 1), part = (i, s, e) => measure(runs[i], runs[i].text.slice(s - starts[i], e - starts[i]))
    return a === b ? part(a, from, to) : part(a, from, starts[a + 1]) + before[b] - before[a + 1] + part(b, starts[b], to)
  }

  const ranges = []
  if (letters !== undefined) for (const { 0: letter, index } of text.slice(0, letters).matchAll(/.\p{M}*/gsu)) ranges.push([index, index + letter.length])
  else if (width === undefined) ranges.push([0, text.length])
  else {
    // The rules of wrap() in text.js. A run is only a change of font: a word can go on in the next one.
    const max = room / 4 + 2
    let at = 0
    for (const paragraph of text.split('\n')) {
      if (ranges.length > max) break
      let start = at, end = at, last = 0
      for (const { 0: unit, index } of paragraph.matchAll(UNITS)) {
        if (ranges.length > max) break
        const from = at + index, to = from + unit.length
        if (start < end && width < Infinity && widthOf(start, trimmed(start, to)) > width) {
          ranges.push([start, trimmed(start, end)])
          start = to - unit.trimStart().length
        }
        end = to
        // Far more than the last line held is too much, without measuring it.
        while (end - start > 1 && ranges.length <= max && width < Infinity && (last && end - start > 2 * last + 16 || widthOf(start, trimmed(start, end)) > width)) {
          const next = i => i + (text.codePointAt(i) > 0xffff ? 2 : 1)
          let cut = next(start)
          while (cut < end && widthOf(start, next(cut)) <= width) cut = next(cut)
          if (cut >= end) break
          ranges.push([start, cut])
          last = cut - start
          start = cut
        }
      }
      ranges.push([start, trimmed(start, end)])
      at += paragraph.length + 1
    }
  }

  return ranges.map(([from, to]) => {
    const parts = []
    for (let i = runAt(from); i < runs.length && (starts[i] < to || !parts.length); i++) {
      const piece = runs[i].text.slice(Math.max(0, from - starts[i]), Math.max(0, to - starts[i]))
      parts.push({ ...runs[i], text: piece, width: measure(runs[i], piece) })
    }
    const { font, height } = parts.map(({ font }) => ({ font, height: lineHeight(font) })).reduce((a, b) => b.height > a.height ? b : a)
    return { parts, font, height, width: parts.reduce((sum, part) => sum + part.width, 0) }
  })
}

/** Width in px of the text of a cell on one line, with or without runs. */
export function lineWidth(ctx, cell) {
  if (cell.runs) return richLines(ctx, cell)[0].width
  ctx.font = cssFont(cell.style.font)
  return ctx.measureText(cell.text.replaceAll('\n', '')).width
}

/** Height in px a row needs for a cell with runs, `width` px wide. */
export function richHeight(ctx, cell, width, turned) {
  const { align, font } = cell.style, sum = lines => lines.reduce((total, line) => total + line.height, 0)
  if (turned === 'stacked') return sum(richLines(ctx, cell, { letters: 546, width: Infinity }))
  if (turned) return Math.ceil(richLines(ctx, cell, { width: wraps(align) ? Infinity : undefined }).reduce((max, line) => Math.max(max, line.width), 0)) + 2 * PAD
  return Math.max(lineHeight(font), sum(richLines(ctx, cell, { width: wraps(align) ? width - 2 * PAD - align.indent * (align.h === 'distributed' ? 18 : 9) : undefined, room: 546 })))
}

/** Draws a cell with runs that layoutText of render.js has placed. */
export function drawRich(ctx, box) {
  const { x, y, w, boxH, h, indent, left, right, turn, ratio, rtl, style: { align } } = box
  // ponytail: justified and distributed lines with several fonts are not spread
  const lines = richLines(ctx, box, align.rotation === 255 ? { letters: Math.ceil(boxH), width: Infinity } : { ratio, room: boxH, width: wraps(align) ? box.inner ?? Math.max(1, w - 2 * PAD - indent) : undefined })
  const total = lines.reduce((sum, line) => sum + line.height, 0)
  ctx.save()
  if (turn) { ctx.translate(turn[0], turn[1]); ctx.rotate(turn[2]) }
  ctx.beginPath()
  ctx.rect(left, y, right - left, boxH)
  ctx.clip()
  ctx.textAlign = 'left'
  if (rtl) ctx.direction = 'rtl'
  let ty = align.v === 'top' || align.v === 'justify' ? y + 1 : align.v === 'bottom' ? y + boxH - total : y + (boxH - total) / 2
  if (total > boxH && lines.length > 1) ty = y + 1 // keep the first line readable when the row is too low
  for (const { parts, width, font, height } of lines) {
    if (ty > y + boxH) break
    const full = { ...font, script: undefined }, room = font.script === 'subscript' ? 0 : height - lineHeight(full) // superscript needs more above
    ctx.font = cssFont(full)
    const { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText('0')
    const base = ty + room + (height - room - ascent - descent) / 2 + ascent // one baseline for all runs, placed for the highest font
    let tx = h === 'left' ? x + PAD + indent : h === 'right' ? x + w - PAD - indent - width : x + w / 2 + 0.5 - width / 2
    for (const part of visualOrder(parts, !!rtl)) {
      ctx.font = part.css
      ctx.fillStyle = part.font.color
      const { script } = part.font, at = script ? base - SCRIPTS[script].rise * px({ ...part.font, script: undefined }) : base
      ctx.fillText(part.text, tx, at)
      drawLines(ctx, part.font, tx, at, part.width)
      tx += part.width
    }
    ty += height
  }
  ctx.restore()
}
