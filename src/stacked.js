import { lineHeight } from './fonts.js'
import { cssFont, drawLines, px, wrap } from './text.js'

const PAD = 3 // px between the cell edge and its text, as in render.js
// Characters that fonts replace in vertical text, as seen in Excel for Mac. The hyphens, the em dash and the colon stay as they are.
const TURNED = /[ー‐―…‥〜～゠＝｜＿￣〈-】〔-〟（）［］｛｝｟｠()[\]{}←-↓]/
const MAX_WORK = 5e5 // letters in all stacked texts of a sheet; long columns count more
const left = new WeakMap() // canvas: what is left of it
const CORNER = /[、。，．]/, SMALL = /[ぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶㇰ-ㇿ]/
const MIDDLE = 0.38 // height of the middle of a full-width character above the base line, in em

/** The letters of a text, with their combining marks. A line break that does not break leaves a gap. */
const letters = text => text.replaceAll('\n', ' ').match(/.\p{M}*/gsu) ?? []

/** Px between the top or bottom of a cell, or both, and its vertical text: there the indent follows the vertical alignment. */
export const verticalIndent = align => ['top', 'bottom', 'distributed'].includes(align.v) ? align.indent * 9 : 0

/** Height in px that a row needs for stacked text; more than `limit` px are not counted. */
export function stackedHeight(cell, limit) {
  const { text, style: { font, align } } = cell
  const longest = (align.wrap ? text.split('\n') : [text]).reduce((max, s) => Math.max(max, letters(s.slice(0, limit)).length), 1)
  return longest * lineHeight(font) + verticalIndent(align) * (align.v === 'distributed' ? 2 : 1)
}

/** Stacked text: upright letters below each other, wrapped into columns that follow each other from right to left. */
export function layoutStacked(ctx, box, side) {
  const { text, w, h, style: { font, align } } = box, line = lineHeight(font), indent = verticalIndent(align)
  const budget = left.get(ctx.canvas) ?? MAX_WORK, spend = n => { left.set(ctx.canvas, budget - n); return budget > 0 }
  if (!align.wrap) {
    const seen = text.slice(0, Math.ceil(h))
    return { ...box, side, indent, columns: spend(seen.length) ? [letters(seen)] : [] }
  }
  // A row that was made for the text may be a little lower than our lines.
  const fit = Math.max(1, Math.floor((h - indent) / line + 0.1))
  const seen = text.slice(0, 2 * (fit + 1) * (Math.ceil(w / line) + 2)) // no more columns than can show
  if (!spend(seen.length * (1 + Math.min(fit, seen.length) / 200))) return { ...box, side, indent, columns: [] }
  const columns = wrap({ measureText: s => ({ width: letters(s).length }) }, seen, fit).map(letters)
  return { ...box, side, indent, columns }
}

export function drawStacked(ctx, { x, y, w, h, side, indent, columns, style: { font, align } }) {
  const line = lineHeight(font), size = px(font), more = (columns.length - 1) * line
  ctx.save()
  ctx.beginPath()
  ctx.rect(x, y, w, h)
  ctx.clip()
  ctx.font = cssFont(font)
  ctx.fillStyle = font.color
  const { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText('0')
  let tx = side === 'left' ? x + PAD + more : side === 'right' ? x + w - PAD : x + (w + more) / 2 + 0.5
  // Keep the first column readable when the cell is too narrow.
  if (more) tx = Math.min(tx, x + w - PAD - size * (side === 'left' ? 1 : side === 'right' ? 0 : 0.5))
  for (const column of columns) {
    if (tx < x - size) break
    const total = column.length * line, top = y + 1 + (align.v === 'bottom' ? 0 : indent), even = align.v === 'distributed' && align.lastLine
    // Distributed letters fill the height, or "justify distributed" leaves the same space at both ends.
    const gap = align.v === 'distributed' && (even || column.length > 1) ? Math.max(0, (h - 1 - 2 * indent - total) / (column.length + (even ? 1 : -1))) : 0
    let ty = gap ? top + (even ? gap : 0) : align.v === 'top' || align.v === 'justify' ? top : align.v === 'bottom' ? y + h - total - indent : y + (h - total) / 2
    if (total + indent > h && column.length > 1) ty = top // the first letter, too
    for (const letter of column) {
      if (ty > y + h) break
      const base = ty + (line - ascent - descent) / 2 + ascent, width = ctx.measureText(letter).width
      const left = side === 'left' ? tx : side === 'right' ? tx - width : tx - width / 2
      drawLetter(ctx, letter, side, tx, left + width / 2, base, size)
      drawLines(ctx, font, left, base, width)
      ty += line + gap
    }
    tx -= line
  }
  ctx.restore()
}

/** Turns or moves a character as the vertical glyphs of East Asian fonts do. */
function drawLetter(ctx, letter, side, x, middle, base, size) {
  ctx.textAlign = side
  if (!TURNED.test(letter)) {
    const shift = size * (CORNER.test(letter) ? 0.65 : SMALL.test(letter) ? 0.1 : 0)
    ctx.fillText(letter, x + shift, base - shift)
    return
  }
  ctx.save()
  ctx.translate(middle, base - MIDDLE * size)
  ctx.rotate(Math.PI / 2)
  ctx.textAlign = 'center'
  ctx.fillText(letter, 0, MIDDLE * size)
  ctx.restore()
}
