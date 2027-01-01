import { kid, kids, number } from './xml.js'

// One tile per pattern, a row per word, # is the pattern colour: read off the pictures of Excel in ECMA-376 Part 1, 18.18.55,
// where they start at the top left corner of the cell. lightVertical has none there; it is from BrtFill in [MS-XLSB].
const TILES = {
  gray0625: '........ .......# ........ ...#....', gray125: '.... ...# .... .#..', lightGray: '.#.. ...#', mediumGray: '#. .#', darkGray: '.### ##.#',
  lightHorizontal: '. # . .', lightVertical: '#...', lightDown: '..#. ...# #... .#..', lightUp: '...# ..#. .#.. #...', lightGrid: '...# #### ...# ...#', lightTrellis: '#.#. ...# #.#. .#..',
  darkHorizontal: '. # # .', darkVertical: '#..#', darkDown: '..## #..# ##.. .##.', darkUp: '..## .##. ##.. #..#', darkGrid: '..## ..## ##.. ##..', darkTrellis: '..## #### ##.. ####'
}
const MAX_STOPS = 32 // Excel stores up to 256 and offers 3; many of them in many cells take minutes to draw
const MAX_PATTERNS = 4096 // of different colours, far more than real sheets have; others are drawn as their background, as each takes memory
const clamp = n => Math.min(1, Math.max(0, n))

/**
 * A <fill>: '#rrggbb', { pattern, fg, bg? }, { stops, angle }, { stops, inner } or null. `dxf`: solid ones have their colour in bgColor
 * there, and one that names no pattern, { back }, keeps that of the cell.
 */
export function readCellFill(node, color, dxf = false) {
  const pattern = kid(node, 'patternFill'), gradient = kid(node, 'gradientFill')
  if (pattern) {
    const type = pattern.attrs.patternType ?? (dxf ? 'solid' : 'none')
    if (type === 'none') return null
    const back = kid(pattern, 'bgColor'), fg = color(kid(pattern, 'fgColor')), bg = color(back)
    if (Object.hasOwn(TILES, type)) return { pattern: type, fg: fg ?? '#000000', bg: bg ?? (back ? '#ffffff' : undefined) }
    if (dxf && !pattern.attrs.patternType && bg) return { back: bg }
    return type === 'solid' && !dxf ? fg : bg ?? fg
  }
  const stops = kids(gradient, 'stop').slice(0, MAX_STOPS).map(s => ({ at: clamp(number(s.attrs.position, 0)), color: color(kid(s, 'color')) }))
    .filter(s => s.color).sort((a, b) => a.at - b.at)
  if (stops.length < 2) return stops[0]?.color ?? null
  if (gradient.attrs.type !== 'path') return { stops, angle: number(gradient.attrs.degree, 0) % 360 * Math.PI / 180 }
  const [left, top, right, bottom] = ['left', 'top', 'right', 'bottom'].map(side => clamp(number(gradient.attrs[side], 0)))
  return { stops, inner: [left, top, Math.max(left, right), Math.max(top, bottom)] }
}

/** The fill of a conditional format or table element over another one, which shows through where a pattern names no background. */
export function layerFill(fill, under) {
  if (fill?.back) return under?.pattern ? { ...under, bg: fill.back } : fill.back
  if (!fill?.pattern || fill.bg) return fill ?? under
  return { ...fill, bg: typeof under === 'string' ? under : under?.bg }
}

/** Returns paint(fill, x, y, w, h) for the patterns and gradients of cells. `origin`: where A1 starts, before scaling. */
export function fillPainter(ctx, createCanvas, scale, origin) {
  const patterns = new Map(), canvas = createCanvas(8, 8), to = canvas.getContext('2d'), dot = Math.max(1, Math.round(scale)) // canvas pixels per dot, a whole number to keep them sharp
  const patternOf = ({ pattern, fg, bg = '#ffffff' }) => {
    const key = pattern + fg + bg
    if (!patterns.has(key)) {
      if (patterns.size >= MAX_PATTERNS) return bg
      const tile = TILES[pattern].split(' ')
      to.fillStyle = bg
      to.fillRect(0, 0, 8, 8)
      to.fillStyle = fg
      for (let y = 0; y < 8; y++) for (let x = 0; x < 8; x++) { const row = tile[y % tile.length]; if (row[x % row.length] === '#') to.fillRect(x, y, 1, 1) }
      patterns.set(key, ctx.createPattern(canvas, 'repeat'))
    }
    return patterns.get(key)
  }
  return (fill, x, y, w, h) => {
    if (fill.pattern) {
      const k = scale / dot
      ctx.save()
      ctx.setTransform(dot, 0, 0, dot, origin[0] * scale, origin[1] * scale) // tiles start at the corner of A1, so that they continue from cell to cell
      ctx.imageSmoothingEnabled = false
      ctx.fillStyle = patternOf(fill)
      ctx.fillRect(x * k, y * k, w * k, h * k)
      ctx.restore()
      return
    }
    const { stops, angle, inner } = fill
    if (!inner) {
      // As measured in Excel for Mac 16.94: the angle is that in a square, which is then stretched to the cell.
      const dx = Math.cos(angle), dy = Math.sin(angle), half = (Math.abs(dx) + Math.abs(dy)) / 2
      ctx.save()
      ctx.translate(x, y)
      ctx.scale(w, h)
      ctx.fillStyle = ctx.createLinearGradient(0.5 - dx * half, 0.5 - dy * half, 0.5 + dx * half, 0.5 + dy * half)
      for (const { at, color } of stops) ctx.fillStyle.addColorStop(at, color)
      ctx.fillRect(0, 0, 1, 1)
      ctx.restore()
      return
    }
    // From the inner rectangle outwards: the left and right side across the whole cell, then the upper and lower side over them.
    const outwards = (gradient, from, to) => {
      for (const { at, color } of stops.toReversed()) gradient.addColorStop(from * (1 - at), color)
      for (const { at, color } of stops) gradient.addColorStop(clamp(to + (1 - to) * at), color)
      return gradient
    }
    const [left, top, right, bottom] = inner, x1 = x + w * left, x2 = x + w * right
    ctx.fillStyle = outwards(ctx.createLinearGradient(x, 0, x + w, 0), left, right)
    ctx.fillRect(x, y, w, h)
    ctx.fillStyle = outwards(ctx.createLinearGradient(0, y, 0, y + h), top, bottom)
    for (const [edge, side] of [[y, y + h * top], [y + h, y + h * bottom]]) {
      ctx.beginPath()
      ctx.moveTo(x, edge)
      ctx.lineTo(x + w, edge)
      ctx.lineTo(x2, side)
      ctx.lineTo(x1, side)
      ctx.fill()
    }
  }
}
