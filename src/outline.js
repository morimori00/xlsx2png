// Calculates the preset shapes of src/presets.js (ECMA-376 Part 1, 20.1.9).
import presets from './presets.js'

const TURN = Math.PI / 10800000 // angles are in 1/60000 of a degree
const FORMULAS = {
  '*/': (x, y, z) => x * y / z, '+-': (x, y, z) => x + y - z, '+/': (x, y, z) => (x + y) / z, '?:': (x, y, z) => x > 0 ? y : z,
  abs: Math.abs, max: Math.max, min: Math.min, sqrt: Math.sqrt, val: x => x, mod: Math.hypot, pin: (x, y, z) => y < x ? x : y > z ? z : y,
  sin: (x, y) => x * Math.sin(y * TURN), cos: (x, y) => x * Math.cos(y * TURN), tan: (x, y) => x * Math.tan(y * TURN),
  at2: (x, y) => Math.atan2(y, x) / TURN, cat2: (x, y, z) => x * Math.cos(Math.atan2(z, y)), sat2: (x, y, z) => x * Math.sin(Math.atan2(z, y))
}
// Bad adjustments and shapes without a width or height must not reach the canvas.
const sane = n => Number.isFinite(n) ? Math.min(1e6, Math.max(-1e6, n)) : 0

/**
 * A preset shape in its size in px, without its flips, or null if it is unknown: { box: [left, top, right, bottom] of the text,
 * paths: [{ fill, stroke, trace(ctx) }] }. fill: undefined, or 'none', 'darken', 'darkenLess', 'lighten' or 'lightenLess'.
 */
export function outline(kind, adjust, w, h) {
  const start = /^\w+$/.test(kind) ? presets.indexOf(`\n${kind}|`) + 1 : 0
  if (!start) return null
  const [, defaults, guides, box, ...paths] = presets.slice(start, presets.indexOf('\n', start)).split('|')
  const values = new Map(Object.entries({ w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss: Math.min(w, h), ls: Math.max(w, h),
    cd2: 10800000, cd4: 5400000, cd8: 2700000, '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000 }))
  const value = token => {
    const [, side, part] = /^([wh]|ss)d(\d+)$/.exec(token) ?? []
    return values.get(token) ?? (side ? values.get(side) / part : +token)
  }
  for (const [name, standard] of defaults ? defaults.split(',').map(g => g.split(' ')) : []) values.set(name, adjust[name] ?? +standard)
  for (const [name, formula, ...args] of guides ? guides.split(',').map(g => g.split(' ')) : []) values.set(name, FORMULAS[formula](...args.map(value)))
  return { box: box ? box.split(' ').map(token => sane(value(token))) : [0, 0, w, h], paths: paths.map(path => readPath(path, value, w, h)) }
}

function readPath(path, value, w, h) {
  const [head, ...commands] = ` ${path}`.split(/ (?=[MLAQCZ]\b)/), own = Object.fromEntries(head ? head.trim().split(' ').map(a => a.split('=')) : [])
  const sx = own.w ? w / own.w : 1, sy = own.h ? h / own.h : 1
  const trace = ctx => {
    let x = 0, y = 0
    for (const command of commands) {
      const [letter, ...tokens] = command.split(' '), n = tokens.map(value)
      if (letter === 'Z') { ctx.closePath(); continue }
      if (letter === 'A') {
        // The angles are those seen from the centre; a canvas wants them as if the ellipse were a circle.
        const [rx, ry] = n, eccentric = a => { const e = Math.atan2(rx * Math.sin(a), ry * Math.cos(a)); return e + 2 * Math.PI * Math.round((a - e) / (2 * Math.PI)) }
        const from = sane(eccentric(n[2] * TURN)), to = sane(eccentric((n[2] + n[3]) * TURN)), cx = x - rx * Math.cos(from), cy = y - ry * Math.sin(from)
        ctx.ellipse(sane(cx * sx), sane(cy * sy), Math.abs(sane(rx * sx)), Math.abs(sane(ry * sy)), 0, from, to, to < from)
        x = cx + rx * Math.cos(to)
        y = cy + ry * Math.sin(to)
        continue
      }
      ;[x, y] = n.slice(-2)
      ctx[{ M: 'moveTo', L: 'lineTo', Q: 'quadraticCurveTo', C: 'bezierCurveTo' }[letter]](...n.map((v, i) => sane(v * (i % 2 ? sy : sx))))
    }
  }
  return { fill: own.fill, stroke: own.stroke !== 'false', trace }
}
