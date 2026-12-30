import { resolveFont, SCRIPT_SIZE, weightName } from './fonts.js'

const FALLBACK = 'Arial, "Yu Gothic", YuGothic, Meiryo, "Hiragino Sans", "Noto Sans CJK JP", "Noto Sans JP", sans-serif'
export const px = font => font.size * 96 / 72 * (font.script ? SCRIPT_SIZE : 1)
const quote = name => `"${name.replace(/["\\]/g, '\\$&').replace(/[\n\r\f]/g, ' ')}"`
export const cssFont = f => {
  const { family, weight } = resolveFont(f.name)
  const w = f.bold ? 700 : weight, names = [weightName(family, w), weightName(family, 400), f.name, family]
  if (family === 'Calibri') names.push('Carlito') // same widths, common on Linux
  return `${f.italic ? 'italic ' : ''}${w} ${px(f)}px ${names.map(quote).join(', ')}, ${FALLBACK}`
}

export const CJK = '\\p{Script=Han}\\p{Script=Hiragana}\\p{Script=Katakana}\\p{Script=Hangul}\\u3000-\\u303f\\uff00-\\uffef'
// Characters that may not end a line, and those that may not start one, as measured in Excel.
const OPEN = '（「『【〈《［｛〔￥(\\[{$', STICK = '、。，．・：；？！）」』】〉》］｝〕％℃ー々ゝゞヽヾぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ,.:;?!)\\]}%'
const CHAR = `[${OPEN}]*[${CJK}][${STICK}]*`, WORD = `[^\\s${CJK}-]+(?:-+|[${STICK}]*)`
/**
 * Smallest pieces that may not be broken: a CJK character with its punctuation, a word up to its hyphen, or a run of
 * spaces. Letters stay with a bracket next to them, on either side.
 */
export const UNITS = new RegExp(`(?:${CHAR}|-*${WORD})(?:(?<=[${OPEN}])${CHAR}|(?<=[)\\]}])${WORD})*|-+|\\s+`, 'gu')

/**
 * Tells whether a piece still fits on the line. Measuring the whole line for every piece would take quadratic time, so this
 * adds up the pieces, and measures the line only near its end, because kerning and joined letters make the sum inexact.
 */
function filler(ctx, width) {
  let known = 0, since = 0
  return (line, piece) => {
    const w = ctx.measureText(piece).width
    if (!line) [known, since] = [w, 0]
    else if (known + (since + w) * 1.5 <= width) since += w
    else {
      const exact = ctx.measureText((line + piece).trimEnd()).width
      if (exact > width) return false
      ;[known, since] = [exact, piece.trim() ? 0 : w]
    }
    return known <= width
  }
}

/** The lines of a text that is `width` wide, but no more than about `max` of them. */
export function wrap(ctx, text, width, max = Infinity) {
  if (width === Infinity) return text.split('\n').slice(0, max).map(line => line.trimEnd())
  const lines = [], fits = filler(ctx, width)
  for (const paragraph of text.split('\n')) {
    if (lines.length >= max) break
    let line = ''
    for (let [unit] of paragraph.matchAll(UNITS)) {
      if (lines.length >= max) break
      if (line && fits(line, unit)) { line += unit; continue }
      if (line) { lines.push(line.trimEnd()); unit = unit.trimStart() }
      line = ''
      if (fits('', unit) || !unit.trim()) { line = unit; continue }
      // A single unit wider than the cell is broken by character. The end may fit although a part of it does not: joined
      // emoji and Arabic letters get narrower.
      const chars = [...unit]
      for (let i = 0, start = 0; i < chars.length && lines.length < max; i++) {
        if (!fits(line, chars[i]) && line) {
          lines.push(line)
          const rest = chars.length - i <= 2 * (i - start) + 16 ? chars.slice(i).join('') : ''
          if (rest && fits('', rest)) { line = rest; break }
          line = ''
          start = i
          fits('', chars[i])
        }
        line += chars[i]
      }
    }
    lines.push(line.trimEnd())
  }
  return lines
}

/** The value of a <u>: true for a single line, the name of the other kinds, false for none. */
export const readUnderline = u => !!u && (/^(double|singleAccounting|doubleAccounting)$/.exec(u.attrs.val)?.[0] ?? u.attrs.val !== 'none')
/** Whether the underline of a font is one of the two for accounting: below the descenders, and across the cell for text. */
export const isAccounting = font => /Accounting$/.test(font.underline)
/** Extra height of a line of text, which makes room for an accounting underline. */
export const underlineRoom = font => isAccounting(font) ? Math.round(px(font) * 0.2) : 0

/** Underline and strikethrough; `span`: x and width of the underline where it is not as wide as the text. */
export function drawLines(ctx, font, x, base, width, span = [x, width]) {
  const size = px(font), thick = Math.max(1, size / 15)
  if (font.underline === true) ctx.fillRect(x, base + size * 0.1, width, thick)
  else if (font.underline) {
    // On whole pixels, so that the gap of a double line stays visible.
    const line = Math.round(thick), y = Math.round(base + size * (isAccounting(font) ? 0.28 : 0.1))
    ctx.fillRect(span[0], y, span[1], line)
    if (font.underline.startsWith('double')) ctx.fillRect(span[0], y + 2 * line, span[1], line)
  }
  if (font.strike) ctx.fillRect(x, base - size * 0.32, width, thick)
}
