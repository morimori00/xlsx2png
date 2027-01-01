// The headings of Excel's window: the letters of the columns above the cells and the numbers of the rows beside them.
import { digitWidth, lineHeight } from './fonts.js'
import { cssFont } from './text.js'

const BACK = '#e6e6e6', LINE = '#b4b4b4', TEXT = '#444444'

/** 0 -> A, 25 -> Z, 26 -> AA */
export const columnName = c => (c >= 26 ? columnName(Math.floor(c / 26) - 1) : '') + String.fromCharCode(65 + c % 26)

/** Room for the headings: [width of the row numbers, height of the column letters]. As in Excel, three digits always fit. */
export const headingSize = (font, rowCount) => [Math.max(3, String(rowCount).length) * digitWidth(font) + 5, lineHeight(font)]

/** Draws the headings outside of the cells, whose corner is at 0, 0: the numbers at the left, or at the right of a right-to-left sheet. */
export function drawHeadings(ctx, { X, Y, cols, rows, font, size: [width, height], rtl }) {
  const right = X.at(-1), bottom = Y.at(-1), side = rtl ? right + 1 : -1 - width, top = -1 - height
  ctx.save()
  ctx.fillStyle = BACK
  ctx.fillRect(rtl ? 0 : side, top, right + width + 2, height + 1)
  ctx.fillRect(side, top, width + 1, bottom + height + 2)

  // The button that selects all cells
  const tip = rtl ? side + 4 : -4, arm = Math.min(width, height) - 7
  ctx.fillStyle = LINE
  ctx.beginPath()
  ctx.moveTo(tip, -4)
  ctx.lineTo(tip + (rtl ? arm : -arm), -4)
  ctx.lineTo(tip, -4 - arm)
  ctx.fill()

  ctx.font = cssFont({ name: font.name, size: font.size })
  ctx.textAlign = 'center'
  const { fontBoundingBoxAscent: ascent, fontBoundingBoxDescent: descent } = ctx.measureText('0')
  const label = (text, x, y, w, h) => {
    ctx.save()
    if (h < ascent + descent || ctx.measureText(text).width > w) { ctx.beginPath(); ctx.rect(x, y, w, h); ctx.clip() }
    ctx.fillStyle = TEXT
    ctx.fillText(text, x + w / 2, y + (h - ascent - descent) / 2 + ascent)
    ctx.restore()
  }
  for (const [c, w] of cols.entries()) {
    if (!w) continue
    label(columnName(rtl ? cols.length - 1 - c : c), X[c] + 1, top, w - 1, height + 1)
    ctx.fillRect(X[c + 1], top, 1, height + 1)
  }
  for (const [r, h] of rows.entries()) {
    if (!h) continue
    label(String(r + 1), side, Y[r] + 1, width + 1, h - 1)
    ctx.fillRect(side, Y[r + 1], width + 1, 1)
  }
  ctx.fillRect(0, top, 1, height + 1)
  ctx.fillRect(side, 0, width + 1, 1)
  ctx.restore()
}

/** The lines between the headings and the cells. They take the place of the first gridlines, so borders are drawn over them. */
export function drawHeadingEdges(ctx, { X, Y, rtl }) {
  ctx.fillStyle = LINE
  ctx.fillRect(0, 0, X.at(-1) + 1, 1)
  ctx.fillRect(rtl ? X.at(-1) : 0, 0, 1, Y.at(-1) + 1)
}
