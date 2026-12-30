import { drawShape, emu, readShape, unwrap } from './drawing.js'
import { kid, number, parseXml } from './xml.js'

const point = node => ['x', 'y'].map(k => Math.min(1, Math.max(0, number(kid(node, k)?.text, 0))))

/** The shapes, text boxes and pictures inside a chart, back to front, each with its `place`: from, and to (fractions of the chart) or size (px). */
function readChartShapes(root, theme) {
  return unwrap(root).flatMap(anchor => {
    const from = kid(anchor, 'from'), to = kid(anchor, 'to'), ext = kid(anchor, 'ext')?.attrs
    if (!/^(rel|abs)SizeAnchor$/.test(anchor.name) || !from || !(to || ext)) return []
    const place = { from: point(from), ...to ? { to: point(to) } : { size: [ext.cx, ext.cy].map(n => Math.min(1e5, Math.max(0, emu(n)))) } }
    return unwrap(anchor).filter(k => /^(sp|cxnSp|pic|grpSp)$/.test(k.name)).slice(0, 1).flatMap(k => readShape(k, theme, null) ?? []).map(s => ({ ...s, place }))
  })
}

/**
 * Reads what was inserted into a chart, from the drawing part that the chart names. Such a part belongs to one chart: `seen` holds the
 * paths of those already read, so that many charts that name the same large one do not draw it again and again.
 */
export async function loadChartShapes(root, targets, seen, { read, theme }) {
  const id = kid(root, 'userShapes')?.attrs.id, path = id && targets.find(r => r.id === id)?.path
  if (!path || seen.has(path)) return null
  seen.add(path)
  const xml = await read(path)
  // The numbers of its shapes are its own, and have nothing to do with the form controls of the sheet.
  return xml ? { path, shapes: readChartShapes(parseXml(xml), { ...theme, controls: null }) } : null
}

export function drawChartShapes(ctx, shapes, w, h) {
  for (const s of shapes) {
    const { from: [x, y], to, size } = s.place, [sw, sh] = size ?? [(to[0] - x) * w, (to[1] - y) * h]
    drawShape(ctx, s, x * w + Math.min(0, sw), y * h + Math.min(0, sh), Math.abs(sw), Math.abs(sh))
  }
}
