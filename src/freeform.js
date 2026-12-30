// Freeform shapes (custGeom, ECMA-376 Part 1, 20.1.9.8): reads what outline.js calculates, and finds the ends of open paths.
import { isOn, kid, kids, number } from './xml.js'

const COMMANDS = { __proto__: null, moveTo: ['M', 1], lnTo: ['L', 1], quadBezTo: ['Q', 2], cubicBezTo: ['C', 3] }
const FILLS = ['none', 'darken', 'darkenLess', 'lighten', 'lightenLess']

function readCommand(node) {
  const a = node.attrs, [letter, count] = COMMANDS[node.name] ?? [], points = kids(node, 'pt').slice(0, count)
  if (node.name === 'close') return [['Z']]
  if (node.name === 'arcTo') return [['A', a.wR, a.hR, a.stAng, a.swAng]]
  return letter && points.length === count ? [[letter, ...points.flatMap(p => [p.attrs.x, p.attrs.y])]] : []
}

/** The definition of an <a:custGeom> for calculate(), or null without one. Office leaves out a path that does not start, or go on after a close, with a move. */
export function readFreeform(node) {
  if (!node) return null
  const guides = ['avLst', 'gdLst'].flatMap(list => kids(kid(node, list), 'gd')).map(({ attrs }) => [attrs.name, ...(attrs.fmla ?? '').trim().split(/\s+/)])
  const rect = kid(node, 'rect')?.attrs ?? {}, sides = [rect.l, rect.t, rect.r, rect.b], box = sides.every(v => !v) ? null : sides.map(v => v ?? '0')
  const paths = kids(kid(node, 'pathLst'), 'path').map(({ attrs, kids }) => ({
    w: number(attrs.w), h: number(attrs.h), fill: FILLS.find(f => f === attrs.fill), stroke: isOn(attrs.stroke ?? '1'), commands: kids.flatMap(readCommand)
  }))
  return { guides, box, paths: paths.filter(({ commands }) => commands.length && commands.every(([letter], i) => letter === 'M' || i && commands[i - 1][0] !== 'Z')) }
}

/** Polylines along a traced path: [[x, y], ...], with `closed` where it is, or where its ends meet: Excel draws no arrowheads there. */
export function flatten(trace) {
  const lines = []
  let line, count = 0
  const start = point => lines.push(line = [point])
  const curve = at => {
    const steps = (count += 32) < 1e5 ? 32 : 1 // enough for the eye, and no end of points for a huge path
    for (let i = 1; i <= steps; i++) line.push(at(i / steps))
  }
  const bezier = (...n) => {
    const from = line.at(-1)
    curve(t => [0, 1].map(axis => {
      let p = [from[axis], ...n.filter((_, i) => i % 2 === axis)]
      while (p.length > 1) p = p.slice(1).map((b, i) => p[i] + (b - p[i]) * t)
      return p[0]
    }))
  }
  trace({
    moveTo: (...p) => start(p), lineTo: (...p) => line.push(p), quadraticCurveTo: bezier, bezierCurveTo: bezier,
    closePath() { line.push(line[0]); start(line[0]) },
    ellipse(x, y, rx, ry, _, from, to) {
      const sweep = Math.min(2 * Math.PI, Math.max(-2 * Math.PI, to - from))
      curve(t => [x + rx * Math.cos(from + sweep * t), y + ry * Math.sin(from + sweep * t)])
    }
  })
  for (const l of lines) l.closed = Math.hypot(l[0][0] - l.at(-1)[0], l[0][1] - l.at(-1)[1]) < 0.01
  return lines.filter(l => l.length > 1)
}
