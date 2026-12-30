import { lineHeight } from './fonts.js'
import { cssFont, drawLines, UNITS } from './text.js'
import { flag, kid, kids, number } from './xml.js'

const PAD = 3 // px between the cell edge and its text, as in render.js

/**
 * Runs of an <si> or <is> whose joined text is `text`: [{ text, font }], or undefined if all of it looks like its cell.
 * font is null for a run in the font of the cell. Name and size may be missing in it; whatever else a run leaves out is off.
 */
export function readRuns(node, text, color, unescape) {
  const runs = (node?.kids ?? []).filter(k => k.name === 't' || k.name === 'r').map(k => {
    const props = kid(k, 'rPr'), size = number(kid(props, 'sz')?.attrs.val, 0), u = kid(props, 'u')
    return {
      text: unescape(k.name === 't' ? k.text : kids(k, 't').map(t => t.text).join('')),
      font: props ? {
        name: kid(props, 'rFont')?.attrs.val || undefined, size: size > 0 ? Math.min(409, size) : undefined,
        bold: flag(props, 'b'), italic: flag(props, 'i'), strike: flag(props, 'strike'),
        underline: !!u && u.attrs.val !== 'none', color: color(kid(props, 'color')) ?? '#000000'
      } : null
    }
  }).filter(run => run.text)
  return runs.some(run => run.font) && runs.map(run => run.text).join('') === text ? runs : undefined
}

/** Names of all fonts in the runs of the cells. */
export const runFonts = cells => [...new Set(cells.map(cell => cell.runs))].flatMap(runs => runs?.flatMap(run => run.font?.name ?? []) ?? [])

/**
 * The runs of a cell with complete fonts. They are worked out when needed: many cells can share one long string.
 * `over` are fonts of a table style, which change what is as in the `plain` font, and of conditional formats, which change all.
 * `ratio` shrinks the runs to fit; the font of the cell itself is then already smaller.
 */
const cellRuns = ({ runs, over = [], style }, ratio) => runs.map(run => {
  const own = run.font, font = { ...style.font, ...own, name: own?.name ?? style.font.name, size: own?.size ? Math.max(1, own.size * ratio) : style.font.size }
  if (own) for (const o of over) for (const key in o.font) if (!o.plain || font[key] === o.plain[key]) font[key] = o.font[key]
  return { text: run.text, font, css: cssFont(font) }
})

/**
 * Lines of a cell with runs: [{ parts: [{ text, font, css, width }], width, font (the highest one), height }]. Without `width` all
 * is one line; Infinity breaks at line feeds only. `letters`: that many letters, one per line.
 */
export function richLines(ctx, cell, { width, letters, ratio = 1 } = {}) {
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
  if (letters !== undefined) for (const { 0: letter, index } of text.slice(0, letters).matchAll(/[^\n]\p{M}*/gu)) ranges.push([index, index + letter.length])
  else if (width === undefined) ranges.push([0, text.length])
  else {
    // The rules of wrap() in text.js. A run is only a change of font: a word can go on in the next one.
    let at = 0
    for (const paragraph of text.split('\n')) {
      let start = at, end = at
      for (const { 0: unit, index } of paragraph.matchAll(UNITS)) {
        const from = at + index, to = from + unit.length
        if (start < end && widthOf(start, trimmed(start, to)) > width) {
          ranges.push([start, trimmed(start, end)])
          start = to - unit.trimStart().length
        }
        end = to
        while (end - start > 1 && widthOf(start, trimmed(start, end)) > width) {
          const next = i => i + (text.codePointAt(i) > 0xffff ? 2 : 1)
          let cut = next(start)
          while (cut < end && widthOf(start, next(cut)) <= width) cut = next(cut)
          if (cut >= end) break
          ranges.push([start, cut])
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
  if (turned) return Math.ceil(richLines(ctx, cell, { width: align.wrap ? Infinity : undefined }).reduce((max, line) => Math.max(max, line.width), 0)) + 2 * PAD
  return Math.max(lineHeight(font), sum(richLines(ctx, cell, { width: align.wrap ? width - 2 * PAD - align.indent * 9 : undefined })))
}

/** Draws a cell with runs that layoutText of render.js has placed. */
export function drawRich(ctx, box) {
  const { x, y, w, boxH, h, indent, left, right, turn, ratio, style: { align } } = box
  const wraps = align.wrap || (!turn && (align.h === 'justify' || align.h === 'distributed'))
  const lines = richLines(ctx, box, align.rotation === 255 ? { letters: Math.ceil(boxH), width: Infinity } : { ratio, width: wraps ? Math.max(1, w - 2 * PAD - indent) : undefined })
  const total = lines.reduce((sum, line) => sum + line.height, 0)
  ctx.save()
  if (turn) { ctx.translate(turn[0], turn[1]); ctx.rotate(turn[2]) }
  ctx.beginPath()
  ctx.rect(left, y, right - left, boxH)
  ctx.clip()
  ctx.textAlign = 'left'
  let ty = align.v === 'top' ? y + 1 : align.v === 'bottom' ? y + boxH - total : y + (boxH - total) / 2
  if (total > boxH && lines.length > 1) ty = y + 1 // keep the first line readable when the row is too low
  for (const { parts, width, font, height } of lines) {
    if (ty > y + boxH) break
    ctx.font = cssFont(font)
    const { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText('0')
    const base = ty + (height - ascent - descent) / 2 + ascent // one baseline for all runs, placed for the highest font
    let tx = h === 'left' ? x + PAD + indent : h === 'right' ? x + w - PAD - indent - width : x + w / 2 + 0.5 - width / 2
    for (const part of parts) {
      ctx.font = part.css
      ctx.fillStyle = part.font.color
      ctx.fillText(part.text, tx, base)
      drawLines(ctx, part.font, tx, base, part.width)
      tx += part.width
    }
    ty += height
  }
  ctx.restore()
}
