import { resolveFont, weightName } from './fonts.js'

const FALLBACK = 'Arial, "Yu Gothic", YuGothic, Meiryo, "Hiragino Sans", "Noto Sans CJK JP", "Noto Sans JP", sans-serif'
export const px = font => font.size * 96 / 72
const quote = name => `"${name.replace(/["\\]/g, '\\$&').replace(/[\n\r\f]/g, ' ')}"`
export const cssFont = f => {
  const { family, weight } = resolveFont(f.name)
  const w = f.bold ? 700 : weight, names = [weightName(family, w), weightName(family, 400), f.name, family]
  if (family === 'Calibri') names.push('Carlito') // same widths, common on Linux
  return `${f.italic ? 'italic ' : ''}${w} ${px(f)}px ${names.map(quote).join(', ')}, ${FALLBACK}`
}

const CJK = '\\p{Script=Han}\\p{Script=Hiragana}\\p{Script=Katakana}\\p{Script=Hangul}\\u3000-\\u303f\\uff00-\\uffef'
const OPEN = '（「『【〈《［｛', STICK = '、。，．・：；？！）」』】〉》］｝ー々ぁぃぅぇぉっゃゅょァィゥェォッャュョ'
/** Smallest pieces that may not be broken: a CJK character with its punctuation, a word, or a run of spaces. */
export const UNITS = new RegExp(`[${OPEN}]*[${CJK}][${STICK}]*|[^\\s${CJK}]+|\\s+`, 'gu')

export function wrap(ctx, text, width) {
  const lines = []
  for (const paragraph of text.split('\n')) {
    let line = ''
    for (const [unit] of paragraph.matchAll(UNITS)) {
      if (!line || ctx.measureText((line + unit).trimEnd()).width <= width) line += unit
      else { lines.push(line.trimEnd()); line = unit.trimStart() }
      // A single unit wider than the cell is broken by character.
      while (line.length > 1 && ctx.measureText(line.trimEnd()).width > width) {
        const chars = [...line]
        let n = 1
        while (n < chars.length && ctx.measureText(chars.slice(0, n + 1).join('')).width <= width) n++
        if (n >= chars.length) break
        lines.push(chars.slice(0, n).join(''))
        line = chars.slice(n).join('')
      }
    }
    lines.push(line.trimEnd())
  }
  return lines
}

/** Underline and strikethrough. */
export function drawLines(ctx, font, x, base, width) {
  const size = px(font), thick = Math.max(1, size / 15)
  if (font.underline) ctx.fillRect(x, base + size * 0.1, width, thick)
  if (font.strike) ctx.fillRect(x, base - size * 0.32, width, thick)
}
