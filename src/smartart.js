import { allShapes, drawShape, readFill, readLine, readShape, stroke } from './drawing.js'
import { isOn, kid, kids, number, parseXml } from './xml.js'

const MAX_SHAPES = 20000 // drawn in all diagrams of a sheet: many frames can show the same large one
const node = (name, attrs, ...kids) => ({ name, attrs, kids, text: '' })
const without = (parent, name) => ({ ...parent, kids: parent.kids.filter(k => k.name !== name) })

/** The part of a picture that fills the shape: <a:fillRect> with negative sides makes the picture larger than it. */
function visible(blipFill) {
  const crop = kid(blipFill, 'srcRect')?.attrs, fill = kid(kid(blipFill, 'stretch'), 'fillRect')?.attrs
  const [l, t, r, b] = ['l', 't', 'r', 'b'].map(k => number(crop?.[k], 0)), [fl, ft, fr, fb] = ['l', 't', 'r', 'b'].map(k => Math.max(0, -number(fill?.[k], 0)))
  const across = (1e5 - l - r) / (1e5 + fl + fr), down = (1e5 - t - b) / (1e5 + ft + fb)
  return node('srcRect', { l: l + fl * across, t: t + ft * down, r: r + fr * across, b: b + fb * down })
}

/** Rewrites what only the shapes of a diagram have, so that readShape can read them. */
function plainShapes(shape) {
  if (shape.name === 'grpSp') return [{ ...shape, kids: shape.kids.flatMap(plainShapes) }]
  const props = kid(shape, 'spPr'), blipFill = kid(props, 'blipFill'), place = kid(shape, 'txXfrm'), body = kid(shape, 'txBody')
  if (shape.name !== 'sp' || !props) return [shape]
  // A picture as the fill becomes the picture of the shape.
  if (blipFill) shape = { ...shape, kids: [...without(shape, 'spPr').kids, { ...props, kids: [node('noFill', {}), ...props.kids] }, { ...blipFill, kids: [visible(blipFill), ...blipFill.kids] }] }
  if (!place || !body) return [shape]
  // The text has a box of its own. It lies where the text ends up, but its angle is added to that of the shape.
  const xfrm = kid(props, 'xfrm')?.attrs, rot = number(xfrm?.rot, 0) + number(place.attrs.rot, 0) + (isOn(xfrm?.flipV) ? 108e5 : 0)
  const box = node('spPr', {}, { ...place, name: 'xfrm', attrs: { rot } }, node('noFill', {}), node('ln', {}, node('noFill', {})))
  const style = node('style', {}, ...kids(kid(shape, 'style'), 'fontRef'))
  return [without(shape, 'txBody'), node('sp', {}, ...kids(shape, 'nvSpPr'), box, style, body)]
}

/**
 * Reads the drawings of SmartArt diagrams that Office stores beside their data, into `diagrams`: members with boxes in px, and the
 * background. The layout is not calculated, so that a diagram without this drawing is left out.
 */
export async function loadDiagrams(diagrams, drawing, { read, relations, theme, warn }) {
  if (!diagrams.length) return
  const targets = await relations(read, drawing), partOf = id => targets.find(r => r.id === id)?.path, loaded = new Map(), images = new Map()
  let left = MAX_SHAPES
  for (const s of diagrams) {
    if (!loaded.has(s.diagram)) {
      const parts = await readParts(partOf(s.diagram)).catch(() => { warn('a damaged SmartArt diagram is not drawn'); return {} })
      loaded.set(s.diagram, [parts, allShapes(parts.kids ?? []).length])
    }
    const [parts, count] = loaded.get(s.diagram)
    if ((left -= count) < 0) { warn('SmartArt diagrams with too many shapes are not drawn'); return }
    Object.assign(s, parts)
  }

  async function readParts(dataPath) {
    const dataXml = dataPath && await read(dataPath), data = dataXml ? parseXml(dataXml) : null
    const path = partOf(kids(kid(data, 'extLst'), 'ext').map(e => kid(e, 'dataModelExt')?.attrs.relId).find(Boolean)), xml = path && await read(path)
    const tree = xml && kid(parseXml(xml), 'spTree')
    if (!tree) { warn('a SmartArt diagram without a stored drawing is not drawn'); return {} }
    // A group in which one px is the unit, so that the boxes of its members come out in px. The frame may have another size.
    const px = { cx: 9525, cy: 9525 }, unit = node('grpSpPr', {}, node('xfrm', {}, node('ext', px), node('chExt', px)))
    const group = readShape(node('grpSp', {}, unit, ...tree.kids.filter(k => !/rpSpPr$/.test(k.name)).flatMap(plainShapes)), theme, null), pictures = await relations(read, path)
    await embed(group.kids, pictures)
    return { kids: group.kids, fill: readFill(kid(data, 'bg'), theme), ...readLine(kid(kid(data, 'whole'), 'ln'), theme) }
  }

  async function embed(shapes, pictures) {
    for (const s of shapes) {
      if (s.kids) await embed(s.kids, pictures)
      const path = s.picture && pictures.find(r => r.id === s.picture)?.path
      if (path && !images.has(path)) images.set(path, await read(path, true))
      s.picture = images.get(path)
    }
  }
}

export function drawDiagram(ctx, s, w, h) {
  if (!s.kids || !w || !h) return
  ctx.beginPath()
  ctx.rect(0, 0, w, h)
  if (s.fill) { ctx.fillStyle = s.fill; ctx.fill() }
  stroke(ctx, s)
  for (const k of s.kids) drawShape(ctx, k, ...k.box)
}
