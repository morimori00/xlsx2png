// Calculates the preset shapes of src/presets.js and the freeform ones of src/freeform.js (ECMA-376 Part 1, 20.1.9).
import presets from './presets.js'

const TURN = Math.PI / 10800000 // angles are in 1/60000 of a degree
const FORMULAS = {
  __proto__: null,
  '*/': (x, y, z) => x * y / z, '+-': (x, y, z) => x + y - z, '+/': (x, y, z) => (x + y) / z, '?:': (x, y, z) => x > 0 ? y : z,
  abs: Math.abs, max: Math.max, min: Math.min, sqrt: x => Math.sqrt(Math.abs(x)), val: x => x, mod: Math.hypot, pin: (x, y, z) => y < x ? x : y > z ? z : y,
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
  const list = text => text ? text.split(',').map(g => g.split(' ')) : []
  return calculate({
    guides: [...list(defaults).map(([name, standard]) => [name, 'val', adjust[name] ?? standard]), ...list(guides)], box: box && box.split(' '),
    paths: paths.map(path => {
      const [head, ...commands] = ` ${path}`.split(/ (?=[MLAQCZ]\b)/), own = Object.fromEntries(head ? head.trim().split(' ').map(a => a.split('=')) : [])
      return { ...own, stroke: own.stroke !== 'false', commands: commands.map(command => command.split(' ')) }
    })
  }, w, h)
}

/**
 * Calculates { guides: [[name, formula, ...arguments]], box: [l, t, r, b], paths: [{ w, h, fill, stroke, commands: [[letter, ...arguments]] }] }
 * for a size in px. Arguments are numbers or names of guides; lengths are in 1/units px.
 */
export function calculate({ guides, box, paths }, width, height, units = 1) {
  const w = width * units, h = height * units
  const values = new Map(Object.entries({ w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss: Math.min(w, h), ls: Math.max(w, h),
    cd2: 10800000, cd4: 5400000, cd8: 2700000, '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000 }))
  const value = token => {
    const [, side, part] = /^([wh]|ss)d(\d+)$/.exec(token) ?? []
    return values.get(token) ?? (side ? values.get(side) / part : +token)
  }
  for (const [name, formula, ...args] of guides) values.set(name, FORMULAS[formula]?.(...args.map(value)) ?? 0)
  return { box: box ? box.map(token => sane(value(token) / units)) : [0, 0, width, height], paths: paths.map(path => readPath(path, value, width, height, units)) }
}

function readPath({ commands, fill, stroke, ...own }, value, w, h, units) {
  const sx = own.w > 0 ? w / own.w : 1 / units, sy = own.h > 0 ? h / own.h : 1 / units
  const trace = ctx => {
    let x = 0, y = 0, start = [0, 0]
    for (const [letter, ...tokens] of commands) {
      const n = tokens.map(value)
      if (letter === 'Z') { ctx.closePath(); [x, y] = start; continue }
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
      if (letter === 'M') start = [x, y]
      ctx[{ M: 'moveTo', L: 'lineTo', Q: 'quadraticCurveTo', C: 'bezierCurveTo' }[letter]](...n.map((v, i) => sane(v * (i % 2 ? sy : sx))))
    }
  }
  return { fill, stroke, trace }
}
