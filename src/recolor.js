// Recoloured pictures: the effects in an <a:blip>, ECMA-376 Part 1, 20.1.8. How they reckon was measured in Excel for Mac 16.94.
import { shapeColor } from './color.js'
import { kid, number } from './xml.js'

const clamp = (n, low, high) => Math.min(high, Math.max(low, n))
const share = (value, rest) => value === undefined ? rest : /%$/.test(value) ? number(value.slice(0, -1), 0) / 100 : number(value, 0) / 100000
const rgba = (node, theme) => { const hex = node && shapeColor({ kids: [node] }, theme.colors); return hex && [1, 3, 5, 7].map(i => parseInt(hex.slice(i, i + 2) || 'ff', 16)) }

/** { alpha, effects } of an <a:blip>; `effects` are in the order in which they apply. */
export function readRecolor(blip, theme) {
  const effects = (blip?.kids ?? []).flatMap(k => {
    if (k.name === 'grayscl') return { kind: 'gray' }
    if (k.name === 'biLevel') return { kind: 'levels', limit: share(k.attrs.thresh, 0.5) * 255 }
    if (k.name === 'lum') {
      const bright = clamp(share(k.attrs.bright, 0), -1, 1), contrast = clamp(share(k.attrs.contrast, 0), -1, 1)
      return bright || contrast ? { kind: 'light', bright, contrast } : []
    }
    if (k.name === 'duotone') {
      const [from, to] = k.kids.map(c => rgba(c, theme))
      return from && to ? { kind: 'duotone', from, to } : []
    }
    if (k.name === 'clrChange') {
      const from = rgba(kid(k, 'clrFrom')?.kids[0], theme), to = rgba(kid(k, 'clrTo')?.kids[0], theme)
      return from && to ? { kind: 'change', from, to } : []
    }
    return []
  }).slice(0, 8)
  return { alpha: clamp(share(kid(blip, 'alphaModFix')?.attrs.amt, 1), 0, 1), effects }
}

const luminance = (d, i) => 0.2126 * d[i] + 0.7152 * d[i + 1] + 0.0722 * d[i + 2]
const each = (d, use) => { for (let i = 0; i < d.length; i += 4) use(i) }
const APPLY = {
  gray: d => each(d, i => { d[i] = d[i + 1] = d[i + 2] = luminance(d, i) }),
  levels: (d, { limit }) => each(d, i => { d[i] = d[i + 1] = d[i + 2] = luminance(d, i) >= limit ? 255 : 0 }),
  light(d, { bright, contrast }) {
    // Half of the brightness is added before the contrast, and half after it.
    const times = contrast < 0 ? 1 + contrast : 1 / Math.max(1e-6, 1 - contrast), half = bright * 127.5
    const table = Uint8ClampedArray.from({ length: 256 }, (_, v) => (v + half - 127.5) * times + 127.5 + half)
    each(d, i => { d[i] = table[d[i]]; d[i + 1] = table[d[i + 1]]; d[i + 2] = table[d[i + 2]] })
  },
  duotone: (d, { from, to }) => each(d, i => { const at = luminance(d, i) / 255; for (let k = 0; k < 3; k++) d[i + k] = from[k] + (to[k] - from[k]) * at }),
  change: (d, { from, to }) => each(d, i => { if (d[i] === from[0] && d[i + 1] === from[1] && d[i + 2] === from[2] && d[i + 3] === from[3]) for (let k = 0; k < 4; k++) d[i + k] = to[k] })
}

const STRIP = 1e6 // pixels at a time

/** A copy of a picture with the effects applied. */
export function recolor(image, effects, createCanvas) {
  const { width, height } = image, canvas = createCanvas(width, height), ctx = canvas.getContext('2d', { willReadFrequently: true })
  ctx.drawImage(image, 0, 0)
  const rows = Math.max(1, Math.floor(STRIP / width))
  for (let y = 0; y < height; y += rows) {
    const part = ctx.getImageData(0, y, width, Math.min(rows, height - y))
    for (const e of effects) APPLY[e.kind](part.data, e)
    ctx.putImageData(part, 0, y)
  }
  return canvas
}
