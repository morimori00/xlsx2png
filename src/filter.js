import { parseRange } from './formula.js'
import { isOn, kid, kids } from './xml.js'

const SIZE = 17 // px of a button, which leaves 1px of the cell free below it
const area = ref => ref ? parseRange(ref) : null

/** The filter buttons of a <worksheet> or <table> inside `rows` x `cols`: [{ r, c, filtered, sorted: 'up' | 'down' | undefined }]. */
export function readFilter(root, rows, cols) {
  const filter = kid(root, 'autoFilter'), range = area(filter?.attrs.ref)
  if (!range || root.attrs.headerRowCount === '0' || !(range.r in rows)) return []
  const settings = new Map(kids(filter, 'filterColumn').map(f => [+f.attrs.colId, f])), sorts = new Map()
  // Tables keep the sort state beside the filter. Beside the filter of a sheet it belongs to another range.
  const sort = kid(filter, 'sortState') ?? (root.name === 'table' ? kid(root, 'sortState') : undefined)
  if (!isOn(sort?.attrs.columnSort)) {
    for (const { attrs } of kids(sort, 'sortCondition')) sorts.set(area(attrs.ref)?.c, isOn(attrs.descending) ? 'down' : 'up')
  }
  const buttons = []
  let moved // the button of the column before, which takes the place of the one here
  for (let c = range.c; c <= Math.min(range.c2, cols.length - 1); c++) {
    const setting = settings.get(c - range.c)
    const button = moved ?? { hidden: isOn(setting?.attrs.hiddenButton), filtered: !!setting?.kids.length, sorted: sorts.get(c) }
    moved = undefined
    // showButton="0" is how Excel puts the button of a merged header at its right end.
    if (!isOn(setting?.attrs.showButton ?? '1')) moved = { ...button, hidden: false }
    else if (!button.hidden) buttons.push({ r: range.r, c, filtered: button.filtered, sorted: button.sorted })
  }
  return buttons
}

/** Draws a button at the bottom right of a cell of w x h px, over its text. A cell too small for it cuts its edges off. */
export function drawButton(ctx, { filtered, sorted }, x, y, w, h) {
  const width = Math.min(SIZE, w - 1), height = Math.min(SIZE, h - 2)
  if (width < 3 || height < 3) return
  const shade = (from, to, top, bottom) => { const g = ctx.createLinearGradient(0, top, 0, bottom); g.addColorStop(0, from); g.addColorStop(1, to); return g }
  const shape = (...points) => { ctx.beginPath(); for (const [px, py] of points) ctx.lineTo(px, py); ctx.fill() }
  ctx.save()
  ctx.translate(x + w - width, y + h - 1 - height)
  ctx.fillStyle = '#ababab'
  ctx.fillRect(0, 0, width, height)
  ctx.fillStyle = shade('#ffffff', '#f1f1f1', 1, height - 1)
  ctx.fillRect(1, 1, width - 2, height - 2)
  ctx.beginPath()
  ctx.rect(1, 1, width - 2, height - 2)
  ctx.clip()
  ctx.translate((width - SIZE) / 2, (height - SIZE) / 2)
  ctx.fillStyle = shade('#8a8a8a', '#555555', 4, 12)
  if (filtered) shape([5.5, 4], [15.5, 4], [12, 7.5], [12, 12], [9, 12], [9, 7.5])
  if (sorted) {
    const left = filtered ? 4 : 11, [tip, wide] = sorted === 'up' ? [4, 6] : [12, 10]
    ctx.fillRect(left, 4, 1, 8)
    shape([left - 1.5, wide], [left + 2.5, wide], [left + 0.5, tip])
  }
  if (!filtered && !sorted) shape([4.5, 7], [12.5, 7], [8.5, 11])
  else if (!filtered || !sorted) shape([2.5, 10], [8.5, 10], [5.5, 13])
  ctx.restore()
}
