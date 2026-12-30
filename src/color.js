import { kid, number } from './xml.js'


const OFFICE_THEME = 'FFFFFF 000000 E7E6E6 44546A 4472C4 ED7D31 A5A5A5 FFC000 5B9BD5 70AD47 0563C1 954F72'.split(' ')
const THEME_ORDER = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']

const channels = hex => [0, 2, 4].map(i => parseInt(hex.slice(i, i + 2), 16) / 255)
const toHex = rgb => rgb.map(c => Math.min(255, Math.max(0, Math.round(c * 255))).toString(16).padStart(2, '0')).join('')

/** Changes the lightness in HSL and keeps hue and saturation. */
function relight(hex, change) {
  const rgb = channels(hex)
  const max = Math.max(...rgb), min = Math.min(...rgb), l = (max + min) / 2
  const l2 = Math.min(1, Math.max(0, change(l)))
  // With hue and saturation fixed, every channel's distance from L scales with the chroma available at L.
  const room = x => 1 - Math.abs(2 * x - 1), k = room(l) ? room(l2) / room(l) : 0
  return toHex(rgb.map(c => l2 + (c - l) * k))
}
/**
 * Changes the hue (0..6, all round) and the saturation in HSL. As measured in Excel, channels are cut off at 0 and 255, the saturation
 * may fall below 0, and a grey, which has no hue, gets less blue than the hue 0 would give it.
 */
function recolor(hex, hue, saturation) {
  const [r, g, b] = channels(hex), max = Math.max(r, g, b), min = Math.min(r, g, b), l = (max + min) / 2, d = max - min, room = 1 - Math.abs(2 * l - 1)
  const chroma = saturation(d && d / room) * room
  if (!d) return toHex([l + chroma / 2, l - chroma / 2, l - chroma * 2.5])
  const h = (hue(max === r ? ((g - b) / d + 6) % 6 : max === g ? 2 + (b - r) / d : 4 + (r - g) / d) % 6 + 6) % 6
  return toHex([0, 4, 2].map(n => l + chroma * (Math.min(1, Math.max(0, Math.abs((h + n) % 6 - 3) - 1)) - 0.5)))
}
export const applyTint = (hex, tint) => relight(hex, l => tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint)

export function themeColors(themeRoot) {
  const scheme = kid(kid(themeRoot, 'themeElements'), 'clrScheme')
  return THEME_ORDER.map((name, i) => {
    const c = kid(scheme, name)?.kids[0]?.attrs
    return c?.lastClr ?? c?.val ?? OFFICE_THEME[i]
  })
}


const ALIAS = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }
const PRESET = { black: '000000', white: 'FFFFFF', red: 'FF0000' }

/**
 * '#rrggbb' or '#rrggbbaa' of the DrawingML colour element inside `node`, or null. Fills of a theme pass `style`, the colour that
 * phClr stands for.
 */
export function shapeColor(node, colors, style) {
  const c = node?.kids.find(k => k.name.endsWith('Clr')), v = c?.attrs.val, own = v === 'phClr' && style
  let hex = { srgbClr: v, sysClr: c?.attrs.lastClr, prstClr: PRESET[v], schemeClr: own ? own.slice(1, 7) : colors[THEME_ORDER.indexOf(ALIAS[v] ?? v)] }[c?.name], alpha = own ? own.slice(7) : ''
  if (!/^[\da-f]{6}$/i.test(hex ?? '')) return null
  // Shade and tint mix with black and white in linear light.
  const mix = f => toHex(channels(hex).map(x => {
    const y = f(x <= 0.04045 ? x / 12.92 : ((x + 0.055) / 1.055) ** 2.4)
    return y <= 0.0031308 ? y * 12.92 : 1.055 * y ** (1 / 2.4) - 0.055
  }))
  for (const { name, attrs } of c.kids) {
    const n = Math.min(10, Math.max(-1, number(attrs.val, 100000) / 100000))
    if (name === 'shade') hex = mix(x => x * Math.abs(n))
    else if (name === 'tint') hex = mix(x => 1 - (1 - x) * Math.min(1, Math.abs(n)))
    else if (name === 'lumMod') hex = relight(hex, l => l * n)
    else if (name === 'lumOff') hex = relight(hex, l => l + n)
    else if (name === 'hueMod') hex = recolor(hex, h => h * n, s => s)
    else if (name === 'satMod') hex = recolor(hex, h => h, s => s * n)
    else if (name === 'hueOff') hex = recolor(hex, h => h + number(attrs.val, 0) / 36e5, s => s)
    else if (name === 'satOff') hex = recolor(hex, h => h, s => s + n)
    else if (name === 'alpha') alpha = toHex([n])
  }
  return `#${hex}${alpha}`.toLowerCase()
}

/** Colour of a chart series, point or band without one of its own: the six accents, in rounds from dark to light when there are six or more. */
export function seriesColor(i, colors, count) {
  const change = (Math.floor(i / 6) + 1) / (Math.floor(Math.max(count, i - i % 6 + 1) / 6) + 2) * 1.4 - 0.7, mix = Math.abs(change) < 1e-9 ? [] : [{ name: change < 0 ? 'shade' : 'tint', attrs: { val: (1 - Math.abs(change)) * 100000 } }]
  return shapeColor({ kids: [{ name: 'schemeClr', attrs: { val: `accent${i % 6 + 1}` }, kids: mix }] }, colors) ?? '#808080'
}
