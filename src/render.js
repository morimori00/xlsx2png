import { drawCellPicture } from './cellpictures.js'
import { repeat, stretches, stretchLines, wraps } from './align.js'
import { angledHeight, angleOf, drawAngled, fillLeaning, layoutAngled, leaningBoxes, leanOf } from './angle.js'
import { fillPainter } from './cellfill.js'
import { drawBar, drawIcon } from './conditional.js'
import { drawShape } from './drawing.js'
import { drawButton } from './filter.js'
import { lineHeight, SCRIPTS } from './fonts.js'
import { drawHeadingEdges, drawHeadings, headingSize } from './headings.js'
import { drawMark, drawNote } from './notes.js'
import { drawRich, lineWidth, richHeight } from './rich.js'
import { isRtl, mirror, startsRtl } from './rtl.js'
import { drawSparkline } from './sparkline.js'
import { drawStacked, layoutStacked, stackedHeight } from './stacked.js'
import { cssFont, drawLines, isAccounting, px, underlineRoom, wrap } from './text.js'

const MAX_SIDE = 16384, MAX_AREA = 268435456
// ponytail: text running past the last column gets at most this many extra columns; raise it if long titles are cut
const MAX_EXTRA_COLS = 20
const MAX_RUNS = 5e4 // changes of font within the cells of a sheet; the cells beyond that have one font each
const PAD = 3 // px between the cell edge and its text
const WEIGHT = { hair: 1, dotted: 2, dashDotDot: 3, dashDot: 4, dashed: 5, thin: 6, slantDashDot: 8, mediumDashDotDot: 7, mediumDashDot: 8, mediumDashed: 9, medium: 10, thick: 11, double: 12 }
const DASH = { hair: [1, 1], dotted: [2, 2], dashDotDot: [6, 2, 2, 2, 2, 2], dashDot: [6, 2, 2, 2], dashed: [4, 2] }
const thickness = s => s === 'double' || s === 'thick' ? 3 : /^(medium|slant)/.test(s) ? 2 : 1
const dashes = s => DASH[s] ?? DASH[s.replace(/^(medium|slant)D/, 'd')]

/** 'up' or 'down' for text turned by 90 degrees, 'stacked' for upright letters below each other; not for the other angles, see angle.js. */
const direction = align => ({ 90: 'up', 180: 'down', 255: 'stacked' })[align.rotation]

/** Text for a number in `width` px: as is, General rounded to fit, or "###". */
function fitNumber(ctx, { text, value }, width) {
  // Substitute fonts are often a little wider than the original, so allow squeezing before giving up.
  const fits = (s, slack = 1) => ctx.measureText(s).width <= width * slack
  if (fits(text)) return text
  if (value !== undefined) {
    if (Math.abs(value) >= 1e-4 && Math.abs(value) < 1e11) {
      for (let d = 9; d >= 0; d--) { const s = String(+value.toFixed(d)); if (fits(s, d ? 1 : 1.2)) return s }
    }
    for (let d = 5; d >= 0; d--) {
      const s = value.toExponential(d).replace(/e([+-])(\d)$/, 'e$10$2').replace('e', 'E')
      if (fits(s)) return s
    }
  }
  if (fits(text, 1.2)) return text
  return '#'.repeat(Math.max(1, Math.floor(width / ctx.measureText('#').width)))
}

export function renderSheet(sheet, createCanvas, scale, headings = false) {
  let runs = MAX_RUNS
  sheet = { ...sheet, cells: sheet.cells.map(cell => cell.runs && (runs -= cell.runs.length + cell.text.length / 50) < 0 ? { ...cell, runs: undefined } : cell) }
  const cols = [...sheet.cols], rows = [...sheet.rows]
  const measure = createCanvas(1, 1).getContext('2d')
  const headingFont = sheet.plain?.font ?? { name: 'Calibri', size: 11 }
  const [headWidth, headHeight] = headings ? headingSize(headingFont, rows.length) : [0, 0] // room for the headings
  const limit = MAX_SIDE / scale - 3 - headWidth

  const X = [0]
  for (const w of cols) X.push(X.at(-1) + w)
  extendColumns(measure, sheet, cols, X, limit)
  if (sheet.rtl) {
    sheet = mirror(sheet, cols, X)
    cols.reverse().forEach((w, c) => { X[c + 1] = X[c] + w })
  }
  const { cells, merges, showGrid } = sheet
  const byPosition = new Map(cells.map(cell => [cell.r * 16384 + cell.c, cell]))
  const cellAt = (r, c) => byPosition.get(r * 16384 + c)
  const blocked = new Set(sheet.blockers?.map(b => b.r * 16384 + b.c))

  const checkSize = () => {
    const width = Math.ceil((X.at(-1) + 3 + headWidth) * scale), height = Math.ceil((rows.reduce((a, b) => a + b, 0) + 3 + headHeight) * scale)
    if (width > MAX_SIDE || height > MAX_SIDE || width * height > MAX_AREA) {
      throw new Error(`The image would be ${width}x${height}px, over the ${MAX_SIDE}px / ${MAX_AREA}px² canvas limit. Use a smaller scale.`)
    }
    return [width, height]
  }
  checkSize()

  // Cells covered by a merge -> that merge. Hidden rows and columns are skipped: nothing is drawn there.
  const merged = new Map()
  for (const m of merges) {
    for (let r = m.r; r <= m.r2; r++) {
      if (rows[r]) for (let c = m.c; c <= m.c2; c++) if (cols[c]) merged.set(r * 16384 + c, m)
    }
  }
  const mergeAt = (r, c) => merged.get(r * 16384 + c)
  const topLeft = new Map(merges.map(m => [m.r * 16384 + (m.first ?? m.c), m]))

  /** First and last column of the box of a text: more than its own only where the alignment goes on into empty cells. */
  const reach = ({ r, c, across = c, style: { align } }) => {
    let a = c, b = c
    if (!direction(align) && !mergeAt(r, c)) {
      while (b < across && !mergeAt(r, b + 1)) b++
      while (a > across && !mergeAt(r, a - 1)) a--
    }
    return [a, b]
  }

  // Rows without a stored height grow to fit their text; as in Excel, merged cells do not count.
  for (const cell of cells) {
    const { r, c, type, text, style: { font, align } } = cell
    if (!sheet.autoRows[r] || !text || !cols[c] || mergeAt(r, c)) continue
    const turned = direction(align), angle = angleOf(align)
    if (angle) {
      rows[r] = Math.min(546, Math.max(rows[r], angledHeight(measure, cell, angle)))
      continue
    }
    if (cell.runs) { rows[r] = Math.min(546, Math.max(rows[r], richHeight(measure, cell, cols[c], turned))); continue }
    let lines = 1
    if (turned === 'stacked') {
      rows[r] = Math.min(546, Math.max(rows[r], stackedHeight(cell, 546)))
      continue
    } else if (turned) {
      measure.font = cssFont(font)
      // The start of a long line is enough to fill the highest row.
      const longest = turnedLines(measure, type, text, align, Infinity).reduce((max, line) => Math.max(max, measure.measureText(line.slice(0, 4000)).width), 0)
      rows[r] = Math.min(546, Math.max(rows[r], Math.ceil(longest) + 2 * PAD + (align.v === 'distributed' ? align.indent * 18 : 0)))
      continue
    } else if (wraps(align) && (align.wrap || type !== 'n')) {
      measure.font = cssFont(font)
      const [a, b] = reach(cell)
      lines = wrap(measure, text, X[b + 1] - X[a] - 2 * PAD - align.indent * (align.h === 'distributed' ? 18 : 9), shown(546, font)).length
    }
    rows[r] = Math.min(546, Math.max(rows[r], lines * (lineHeight(font) + underlineRoom(font))))
  }
  const Y = [0]
  for (const h of rows) Y.push(Y.at(-1) + h)

  // Boxes to draw: every visible cell, with merges folded into their top-left cell.
  const boxes = []
  for (const cell of cells) {
    const m = topLeft.get(cell.r * 16384 + cell.c), { r } = cell, c = m?.c ?? cell.c
    if (!m && mergeAt(r, c)) continue
    const r2 = m?.r2 ?? r, c2 = m?.c2 ?? c
    const box = { ...cell, m, c2, rtl: isRtl(cell), mirrored: sheet.rtl, x: X[c], y: Y[r], w: X[c2 + 1] - X[c], h: Y[r2 + 1] - Y[r] }
    if (box.w > 0 && box.h > 0) boxes.push(box)
  }

  let end = 0 // right end of the text at an angle and of the cells that lean with it
  for (const box of boxes) {
    const angle = angleOf(box.style.align)
    if (!angle) continue
    if (box.text && !box.hidden) {
      const [a, b] = box.m ? [box.c, box.c2] : reach(box), { r, c, c2, style: { border } } = box, beside = (r, c, side) => cellAt(r, c)?.style.border[side]
      const bordered = !box.m && !!(border.left || border.right || border.top || border.bottom || beside(r, c - 1, 'right') || beside(r, c2 + 1, 'left') || beside(r - 1, c, 'bottom') || beside(r + 1, c, 'top'))
      box.angled = layoutAngled(measure, { ...box, bordered, x: X[a], w: X[b + 1] - X[a] }, angle)
    }
    end = Math.max(end, box.x + box.w + leanOf(box), box.angled?.right ?? 0)
  }
  // ponytail: the columns of a right-to-left sheet are already in their places, so there is no more room at its right
  if (!sheet.rtl) addColumns(sheet, cols, X, limit, sheet.cols.length + MAX_EXTRA_COLS, end)
  const [width, height] = checkSize()

  const canvas = createCanvas(width, height), ctx = canvas.getContext('2d')
  ctx.fillStyle = '#ffffff'
  ctx.fillRect(0, 0, width, height)
  ctx.scale(scale, scale)
  const origin = [1 + (sheet.rtl ? 0 : headWidth), 1 + headHeight] // room for borders on the outer edge
  ctx.translate(...origin)
  const heads = headings && { X, Y, cols, rows, font: headingFont, size: [headWidth, headHeight], rtl: sheet.rtl }
  if (heads) {
    drawHeadings(ctx, heads)
    ctx.beginPath()
    ctx.rect(-1, -1, X.at(-1) + 3, Y.at(-1) + 3) // nothing of the sheet may cover them
    ctx.clip()
  }

  if (sheet.background?.image) {
    // The tiles start at A1, one pixel of the picture to one of the sheet; the resolution stored in the file is ignored.
    ctx.fillStyle = ctx.createPattern(sheet.background.image, 'repeat')
    ctx.fillRect(0, 0, X.at(-1) + 1, Y.at(-1) + 1)
  }

  // Between the ends of a leaning cell there are no vertical lines but its own: r * 16384 + column right of the line.
  const leaning = leaningBoxes(boxes), slanted = new Set()
  for (const { r, c, x, w, lean: { own, left, right } } of leaning) {
    if (!own) continue
    const from = Math.min(x, x + left), to = Math.max(x + w, x + w + right)
    for (let i = c; i >= 0 && X[i] >= from - 0.5; i--) slanted.add(r * 16384 + i)
    for (let i = c + 1; i < X.length && X[i] <= to + 0.5; i++) slanted.add(r * 16384 + i)
  }

  const paintFill = fillPainter(ctx, createCanvas, scale, origin)
  for (const { x, y, w, h, style, lean } of boxes) {
    if (!style.fill || lean) continue
    if (typeof style.fill !== 'string') { paintFill(style.fill, x, y, w + 1, h + 1); continue }
    ctx.fillStyle = style.fill
    ctx.fillRect(x, y, w + 1, h + 1)
  }

  const covered = new Set(slanted) // vertical gridlines hidden behind overflowing text: r * 16384 + column right of the line
  const texts = boxes.filter(b => b.text && !b.hidden).map(b => {
    if (b.m || b.angled) return b
    const [c, c2] = reach(b)
    for (let i = c; i < c2;) covered.add(b.r * 16384 + ++i)
    return { ...b, c, c2, x: X[c], w: X[c2 + 1] - X[c] }
  }).map(b => b.angled ?? layoutText(measure, b, { X, cols, cellAt, mergeAt, blocked, covered }))

  if (showGrid) {
    const inclined = new Set(leaning.map(b => b.r * 16384 + b.c)) // their fill is drawn over the gridlines
    ctx.fillStyle = '#d4d4d4'
    const filled = (r, c) => { const m = mergeAt(r, c), cell = cellAt(m?.r ?? r, m?.first ?? m?.c ?? c); return !!cell?.style.fill && !inclined.has(cell.r * 16384 + cell.c) }
    for (let r = 0; r < rows.length; r++) {
      if (!rows[r]) continue
      for (let c = 0; c < cols.length; c++) {
        if (!cols[c] || filled(r, c)) continue
        const m = mergeAt(r, c), right = c + 1, below = r + 1
        if (!(m && c < m.c2) && !covered.has(r * 16384 + right) && !(right < cols.length && filled(r, right))) ctx.fillRect(X[right], Y[r], 1, rows[r] + 1)
        if (!(m && r < m.r2) && !(below < rows.length && filled(below, c))) ctx.fillRect(X[c], Y[below], cols[c] + 1, 1)
        if (!c) ctx.fillRect(0, Y[r], 1, rows[r] + 1)
        if (!r) ctx.fillRect(X[c], 0, cols[c] + 1, 1)
      }
    }
  }

  if (heads) drawHeadingEdges(ctx, heads)

  // The cells next to a leaning one lie below it, whatever their order.
  for (const own of [false, true]) for (const box of leaning) if (box.lean.own === own) fillLeaning(ctx, box, paintFill)
  for (const box of boxes) if (box.picture) drawCellPicture(ctx, box.picture, box)
  for (const { bar, x, y, w, h } of boxes) if (bar) drawBar(ctx, bar, x, y, w, h)
  for (const { icon, x, y, w, h, style: { font, align } } of boxes) {
    if (!icon) continue
    const size = Math.min(h - 2, w - 2, px(font) * 1.1)
    drawIcon(ctx, icon, x + 2, align.v === 'top' ? y + 2 : align.v === 'bottom' ? y + h - size - 2 : y + (h - size) / 2, size)
  }
  for (const s of sheet.sparklines ?? []) {
    const { c, r } = s, m = mergeAt(r, c)
    if (!m || (m.r === r && m.c === c)) drawSparkline(ctx, s, X[c], Y[r], X[(m?.c2 ?? c) + 1] - X[c], Y[(m?.r2 ?? r) + 1] - Y[r], scale)
  }
  for (const t of texts) (t.angle ? drawAngled : t.runs ? drawRich : t.columns ? drawStacked : drawText)(ctx, t)
  for (const box of boxes) drawDiagonals(ctx, box)
  drawBorders(ctx, cells, { X, Y, rows, cols, mergeAt, slanted, leans: new Set(leaning.map(b => b.r * 16384 + b.c)) })
  for (const box of leaning) drawSlanted(ctx, box)
  for (const button of sheet.filters ?? []) {
    const { r, c } = button, m = mergeAt(r, c), top = Y[m?.r ?? r]
    if (rows[r] && cols[c]) drawButton(ctx, button, X[c], top, sheet.rtl ? Math.min(cols[c], 18) : cols[c], Y[(m?.r2 ?? r) + 1] - top)
  }
  /** [x, y, w, h] of a cell or its merge; null where nothing is drawn. */
  const areaOf = ({ r, c }) => {
    const m = topLeft.get(r * 16384 + c), w = X[(m?.c2 ?? c) + 1] - X[c], h = Y[(m?.r2 ?? r) + 1] - Y[r]
    return w > 0 && h > 0 && (m || !mergeAt(r, c)) ? [X[c], Y[r], w, h] : null
  }
  for (const mark of sheet.marks ?? []) { const area = areaOf(mark); if (area) drawMark(ctx, mark, area, sheet.rtl) }
  for (const s of sheet.shapes ?? []) {
    const at = ({ c, dx, r, dy }) => [X[c] + Math.min(dx, cols[c] ?? 0), Y[r] + Math.min(dy, rows[r] ?? 0)]
    const [x, y] = at(s.from)
    if (s.size) { drawShape(ctx, s, x + s.shift[0], y + s.shift[1], ...s.size); continue }
    const [x2, y2] = at(s.to)
    if (s.note) {
      const { r, c } = s.note, m = mergeAt(r, c), tip = [X[sheet.rtl ? m?.c ?? c : (m?.c2 ?? c) + 1] + 0.5, Y[m?.r ?? r] + 0.5]
      drawNote(ctx, s, x + 0.5, y + 0.5, Math.max(0, x2 - x), Math.max(0, y2 - y), tip)
      continue
    }
    drawShape(ctx, s, x, y, Math.max(0, x2 - x), Math.max(0, y2 - y))
  }
  return canvas
}

/** 'left', 'center' or 'right': where the text of a cell is aligned. As in Excel, its first letter counts, not the reading order. */
function sideOf(type, { h }, startsRtl) {
  const start = startsRtl ? 'right' : 'left'
  return h === 'general' ? { n: 'right', b: 'center', e: 'center', s: start }[type]
    : { left: 'left', center: 'center', centerContinuous: 'center', distributed: 'center', right: 'right' }[h] ?? start
}

/** Adds empty columns until `need` px are there, up to `limit` px and `end` columns in total. */
function addColumns({ defaultCol }, cols, X, limit, end, need) {
  while (defaultCol && X.at(-1) < need && cols.length < end && X.at(-1) + defaultCol <= limit) {
    cols.push(defaultCol)
    X.push(X.at(-1) + defaultCol)
  }
}

/** Adds empty columns for text that runs past the used range, up to `limit` px in total. */
function extendColumns(ctx, { cells, merges, rows, defaultCol, rtl }, cols, X, limit) {
  const last = new Map() // row -> its rightmost text cell
  for (const cell of cells) if (cell.text && !(last.get(cell.r)?.c > cell.c)) last.set(cell.r, cell)
  const end = cols.length + MAX_EXTRA_COLS
  for (const cell of last.values()) {
    const { r, c, across = c, type, text, style: { align } } = cell, side = sideOf(type, align, startsRtl(text))
    if (type !== 's' || wraps(align) || align.shrink || direction(align) || angleOf(align) || !rows[r] || !cols[c] || !['general', 'left', 'center', 'centerContinuous', 'right'].includes(align.h) || side === (rtl ? 'left' : 'right')) continue
    if (merges.some(m => r >= m.r && r <= m.r2 && m.c2 >= c)) continue
    const over = lineWidth(ctx, cell) + 2 * PAD + align.indent * 9 - (X[across + 1] - X[c])
    const need = X[across + 1] + (side === 'center' ? over / 2 : over)
    addColumns({ defaultCol }, cols, X, limit, end, need)
  }
}

/** How many lines of a font are enough to fill `height` px. */
const shown = (height, font) => Math.ceil(height / lineHeight(font)) + 1
const turnedLines = (ctx, type, text, align, width, max) => wraps(align) && type === 's' ? wrap(ctx, text, width, max) : [text.replaceAll('\n', '')]

/** Lays out turned text as level text in a box on its side, which drawText turns; stacked text as columns of letters. */
function layoutTurned(ctx, box, turned) {
  const { type, text, w, h: height, style: { font, align } } = box, stacked = turned === 'stacked', up = turned === 'up'
  const side = { left: 'left', right: 'right', general: stacked ? 'center' : up !== !!box.mirrored ? 'right' : 'left' }[align.h] ?? 'center'
  // ponytail: stacked text with several fonts stays in one column, and its signs are not turned
  if (stacked) return box.runs ? { ...box, h: side, boxH: height, indent: 0, left: box.x, right: box.x + w } : layoutStacked(ctx, box, side)
  ctx.font = cssFont(font)
  const h = { top: up ? 'right' : 'left', bottom: up ? 'left' : 'right', justify: 'left' }[align.v] ?? 'center'
  const v = stretches(align.h) ? align.h : { left: up ? 'top' : 'bottom', right: up ? 'bottom' : 'top' }[side] ?? 'center'
  const indent = align.v === 'distributed' ? align.indent * 9 : 0, length = Math.max(1, height - 2 * PAD - 2 * indent)
  const paragraphs = (wraps(align) && type === 's' ? text.split('\n') : [text]).map(p => turnedLines(ctx, type, p, align, length, shown(w, font))), lines = paragraphs.flat()
  const parts = stretches(align.v) ? stretchLines(ctx, paragraphs, length, align.v, align.lastLine) : undefined
  // Otherwise the indent moves it away from the left or right side of the cell.
  const away = v === 'top' || v === 'bottom' ? Math.max(0, Math.min(align.indent * 9 - indent, w - 1)) : 0
  return { ...box, turn: up ? [box.x, box.y + height, -Math.PI / 2] : [box.x + w, box.y, Math.PI / 2],
    type: 's', lines, parts, h, style: { font, align: { ...align, v } }, x: 0, y: v === 'top' ? away : 0, w: height, boxH: w - away, indent, left: 0, right: height }
}

function layoutText(ctx, box, { X, cols, cellAt, mergeAt, blocked, covered }) {
  const { r, c, c2, m, type, text, style: { font, align } } = box, turned = direction(align)
  if (turned) return layoutTurned(ctx, box, turned)
  ctx.font = cssFont(font)
  const h = sideOf(type, align, startsRtl(text))
  const both = align.h === 'distributed' // its indent counts on both sides
  const indent = align.indent * 9 * (h === 'center' && !both ? 0 : 1)
  const inner = Math.max(1, box.w - 2 * PAD - indent * (both ? 2 : 1))
  // An accounting underline is as wide as the cell, whatever the indent and the length of the text, but under a number only as wide
  // as that, unless its format fills the cell.
  if (isAccounting(font) && (type !== 'n' || box.filled)) box = { ...box, span: [box.x + PAD, Math.max(1, box.w - 2 * PAD)] }
  let lines, parts, left = box.x, right = box.x + box.w
  // General numbers are rounded to the column instead, as without shrinking.
  if (align.shrink && box.value === undefined) {
    const line = text.replaceAll('\n', ''), size = Math.max(1, font.size * Math.min(1, inner / lineWidth(ctx, box)))
    return { ...box, ratio: size / font.size, type: 's', lines: [line], h, boxH: box.h, indent, left, right, style: { ...box.style, font: { ...font, size } } }
  }
  if (stretches(align.h)) {
    const paragraphs = type === 'n' ? [[fitNumber(ctx, box, inner)]] : text.split('\n').map(p => wrap(ctx, p, inner, shown(box.h, font)))
    lines = paragraphs.flat()
    parts = stretchLines(ctx, paragraphs, inner, align.h, align.lastLine)
  } else if (type === 'n') lines = [fitNumber(ctx, box, inner)]
  else if (wraps(align)) lines = box.runs ? [''] : wrap(ctx, text, inner, shown(box.h, font))
  else {
    lines = [text.replaceAll('\n', '')]
    const over = lineWidth(ctx, box) - inner
    if (over > 0 && !m && type === 's' && align.h !== 'fill') {
      const free = i => i >= 0 && i < cols.length && !cellAt(r, i)?.text && !blocked.has(r * 16384 + i) && !mergeAt(r, i)
      let toRight = h === 'left' ? over : h === 'center' ? over / 2 : 0, toLeft = h === 'right' ? over : h === 'center' ? over / 2 : 0
      for (let i = c2 + 1; toRight > 0 && free(i); i++) { covered.add(r * 16384 + i); right = X[i + 1]; toRight -= cols[i] }
      for (let i = c - 1; toLeft > 0 && free(i); i--) { covered.add(r * 16384 + i + 1); left = X[i]; toLeft -= cols[i] }
    }
  }
  // Copies may use the space on the right that other text leaves free.
  const filled = align.h === 'fill' && lines.length === 1 ? repeat(ctx, lines[0], box.w - PAD - indent) : lines[0]
  if (filled !== lines[0]) return { ...box, type: 's', lines: [filled], h, boxH: box.h, indent, left, right }
  return { ...box, lines, parts, h, boxH: box.h, indent, inner, left, right }
}

function drawText(ctx, { x, y, w, boxH, h, lines, parts, indent, inner, left, right, type, turn, span, rtl, style: { font, align } }) {
  const room = underlineRoom(font), line = lineHeight(font) + room, total = lines.length * line
  ctx.save()
  if (turn) { ctx.translate(turn[0], turn[1]); ctx.rotate(turn[2]) }
  ctx.beginPath()
  ctx.rect(left, y, right - left, boxH)
  ctx.clip()
  const plain = { ...font, script: undefined }, height = lineHeight(plain)
  ctx.font = cssFont(plain)
  ctx.fillStyle = font.color
  ctx.textAlign = h
  if (rtl) ctx.direction = 'rtl'
  const { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText('0')
  // Superscript and subscript leave the baseline of the full size; the extra room for superscript is above it.
  const shift = font.script ? (font.script === 'superscript' ? line - room - height : 0) - SCRIPTS[font.script].rise * px(plain) : 0
  ctx.font = cssFont(font)
  const tx = h === 'left' ? x + PAD + indent : h === 'right' ? x + w - PAD - indent : x + w / 2 + 0.5
  let ty = align.v === 'top' ? y + 1 : align.v === 'bottom' ? y + boxH - total : y + (boxH - total) / 2
  let gap = 0
  if (align.v === 'justify' || align.v === 'distributed' && lines.length > 1) { gap = Math.max(0, (boxH - 1 - total) / (lines.length - 1 || 1)); ty = y + 1 }
  if (total > boxH && lines.length > 1) ty = y + 1 // keep the first line readable when the row is too low
  for (const [i, text] of lines.entries()) {
    const base = ty + (height - ascent - descent) / 2 + ascent + shift
    ty += line + gap
    // Only the last line has an accounting underline, and a number that does not fit has none.
    const bare = isAccounting(font) && (i < lines.length - 1 || type === 'n' && /^#+$/.test(text)), look = bare ? { ...font, underline: false } : font
    if (parts?.[i]) {
      const start = x + PAD + indent, all = w - 2 * (PAD + indent), [last, end] = parts[i].at(-1), used = end + ctx.measureText(last).width
      ctx.textAlign = 'left'
      for (const [piece, at] of parts[i]) ctx.fillText(piece, start + (rtl ? all - at - ctx.measureText(piece).width : at), base)
      drawLines(ctx, look, rtl ? start + all - used : start, base, used, span)
      ctx.textAlign = h
      continue
    }
    if (type === 'n') ctx.fillText(text, tx, base, inner)
    else ctx.fillText(text, tx, base)
    const full = ctx.measureText(text).width, tw = type === 'n' ? Math.min(inner, full) : full
    drawLines(ctx, look, h === 'left' ? tx : h === 'right' ? tx - tw : tx - tw / 2, base, tw, span)
  }
  ctx.restore()
}

/** Lines from corner to corner of a cell or merge; both have the same style. */
function drawDiagonals(ctx, { x, y, w, h, style: { border: { up, down } } }) {
  if (!up && !down) return
  const { style, color } = up ?? down, double = style === 'double', length = Math.hypot(w, h)
  ctx.save()
  ctx.beginPath()
  ctx.rect(x, y, w + 1, h + 1)
  ctx.clip()
  ctx.strokeStyle = color
  ctx.lineWidth = double ? 1 : thickness(style)
  ctx.setLineDash(dashes(style) ?? [])
  ctx.beginPath()
  for (const [line, from, to] of [[down, y, y + h], [up, y + h, y]]) {
    if (!line) continue
    for (const side of double ? [-1, 1] : [0]) {
      const dx = side * (from - to) / length + 0.5, dy = side * w / length + 0.5
      ctx.moveTo(x + dx, from + dy)
      ctx.lineTo(x + w + dx, to + dy)
    }
  }
  ctx.stroke()
  ctx.restore()
}

/** The leaning borders of a box, and the upper one between them. */
function drawSlanted(ctx, { x, y, w, h, lean: { left, right, before, after }, style: { border } }) {
  const heavier = (a, b) => (WEIGHT[a?.style] ?? 0) >= (WEIGHT[b?.style] ?? 0) ? a : b
  ctx.save()
  ctx.beginPath()
  ctx.rect(-1, y, 1e6, h + 1)
  ctx.clip()
  const sides = [[heavier(border.left, before?.style.border.right), x, left], [!after && border.right, x + w, right]]
  for (const [side, from, lean] of sides) {
    if (!side || !lean) continue
    const double = side.style === 'double', t = double ? 1 : thickness(side.style), at = from + (t === 2 ? 0 : 0.5), apart = double ? Math.hypot(lean, h) / h : 0
    ctx.strokeStyle = side.color
    ctx.lineWidth = t
    ctx.setLineDash(dashes(side.style) ?? [])
    ctx.beginPath()
    for (const d of double ? [-apart, apart] : [0]) { ctx.moveTo(at + d, y + h); ctx.lineTo(at + d + lean, y) }
    ctx.stroke()
  }
  ctx.restore()
  if (border.top && w + right > left) drawBorders(ctx, [{ r: 0, c: 0, style: { border: { top: border.top } } }], { X: [x + left], Y: [y], rows: [h], cols: [w + right - left], mergeAt: () => null })
}

function drawBorders(ctx, cells, { X, Y, rows, cols, mergeAt, slanted, leans }) {
  // Neighbours share an edge: the heavier style wins, as in Excel.
  const edges = new Map()
  const add = (vertical, r, c, side) => {
    if (!side || vertical && slanted?.has(r * 16384 + c)) return
    const key = `${vertical ? 'v' : 'h'}${r},${c}`, old = edges.get(key)
    if (!old || (WEIGHT[side.style] ?? 0) > (WEIGHT[old.style] ?? 0)) edges.set(key, { ...side, vertical, r, c })
  }
  for (const { r, c, style: { border } } of cells) {
    if (!rows[r] || !cols[c]) continue
    const m = mergeAt(r, c)
    if (!m || c === m.c) add(true, r, c, border.left)
    if (!m || c === m.c2) add(true, r, c + 1, border.right)
    if ((!m || r === m.r) && !leans?.has((m?.r ?? r) * 16384 + (m?.c ?? c))) add(false, r, c, border.top)
    if (!m || r === m.r2) add(false, r + 1, c, border.bottom)
  }
  const sorted = [...edges.values()].sort((a, b) => (WEIGHT[a.style] ?? 0) - (WEIGHT[b.style] ?? 0))
  for (const { vertical, r, c, style, color } of sorted) {
    const t = thickness(style), before = t > 1 ? 1 : 0
    const x = X[c] - (vertical ? before : 0), y = Y[r] - (vertical ? 0 : before), length = (vertical ? rows[r] : cols[c]) + 1
    const bar = (offset, thick) => vertical ? ctx.fillRect(x + offset, y, thick, length) : ctx.fillRect(x, y + offset, length, thick)
    ctx.fillStyle = ctx.strokeStyle = color
    if (style === 'double') { bar(0, 1); bar(2, 1); continue }
    if (!dashes(style)) { bar(0, t); continue }
    ctx.setLineDash(dashes(style))
    ctx.lineWidth = t
    ctx.beginPath()
    ctx.moveTo(vertical ? x + t / 2 : x, vertical ? y : y + t / 2)
    ctx.lineTo(vertical ? x + t / 2 : x + length, vertical ? y + length : y + t / 2)
    ctx.stroke()
    ctx.setLineDash([])
  }
}
