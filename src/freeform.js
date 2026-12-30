// Freeform shapes (custGeom, ECMA-376 Part 1, 20.1.9.8): reads what outline.js calculates, and finds the ends of open paths.
import { isOn, kid, kids, number } from './xml.js'

const COMMANDS = { moveTo: ['M', 1], lnTo: ['L', 1], quadBezTo: ['Q', 2], cubicBezTo: ['C', 3] }
const FILLS = ['none', 'darken', 'darkenLess', 'lighten', 'lightenLess']

function readCommand(node) {
  const a = node.attrs, [letter, count] = COMMANDS[node.name] ?? [], points = kids(node, 'pt').slice(0, count)
  if (node.name === 'close') return [['Z']]
  if (node.name === 'arcTo') return [['A', a.wR, a.hR, a.stAng, a.swAng]]
  return letter && points.length === count ? [[letter, ...points.flatMap(p => [p.attrs.x, p.attrs.y])]] : []
}

/** The definition of an <a:custGeom> for calculate(), or null without one. Office leaves out a path that does not start with a move. */
export function readFreeform(node) {
  if (!node) return null
  const guides = ['avLst', 'gdLst'].flatMap(list => kids(kid(node, list), 'gd')).map(({ attrs }) => [attrs.name, ...(attrs.fmla ?? '').trim().split(/\s+/)])
  // The examples of the standard have a text box of 0 0 0 0; that is taken as none, which means the box of the shape.
  const rect = kid(node, 'rect')?.attrs ?? {}, sides = [rect.l, rect.t, rect.r, rect.b], box = sides.every(v => !v || v === '0') ? null : sides
  const paths = kids(kid(node, 'pathLst'), 'path').map(({ attrs, kids }) => ({
    w: number(attrs.w), h: number(attrs.h), fill: FILLS.find(f => f === attrs.fill), stroke: isOn(attrs.stroke ?? '1'), commands: kids.flatMap(readCommand)
  }))
  return { guides, box, paths: paths.filter(p => p.commands[0]?.[0] === 'M') }
}

/** Polylines along a traced path: [[x, y], ...], with `closed` where it is. */
function flatten(trace) {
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
    closePath() { line.closed = true; start(line[0]) },
    ellipse(x, y, rx, ry, _, from, to) {
      const sweep = Math.min(2 * Math.PI, Math.max(-2 * Math.PI, to - from))
      curve(t => [x + rx * Math.cos(from + sweep * t), y + ry * Math.sin(from + sweep * t)])
    }
  })
  return lines.filter(l => l.length > 1)
}

/** A polyline without its first d px. */
function cut(points, d) {
  for (let i = 1; i < points.length; i++) {
    const [ax, ay] = points[i - 1], [bx, by] = points[i], length = Math.hypot(bx - ax, by - ay)
    if (length > d) return [[ax + (bx - ax) * d / length, ay + (by - ay) * d / length], ...points.slice(i)]
    d -= length
  }
  return points.slice(-1)
}

/**
 * Makes room for the arrowheads of a path: { trace(ctx) without the ends of its open parts, ends: [{ head, tip, base }] }.
 * An arrowhead is `size` px long, and points from its base on the path to its tip.
 */
export function cutEnds(trace, head, tail, size) {
  const ends = [], lines = flatten(trace).map(points => {
    if (points.closed) return points
    const length = points.reduce((sum, p, i) => sum + (i && Math.hypot(p[0] - points[i - 1][0], p[1] - points[i - 1][1])), 0), d = Math.min(size, length)
    const without = (line, end, all) => {
      if (!end || !length) return line
      ends.push({ head: end, tip: all[0], base: cut(all, d)[0] })
      return cut(line, d)
    }
    return without(without(points, head, points).toReversed(), tail, points.toReversed())
  })
  return {
    ends,
    trace: ctx => {
      for (const points of lines) {
        ctx.moveTo(...points[0])
        for (const p of points.slice(1)) ctx.lineTo(...p)
        if (points.closed) ctx.closePath()
      }
    }
  }
}
