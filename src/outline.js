// Outlines of preset shapes, from presetShapeDefinitions.xml of ECMA-376 Part 1. Everything is a fraction of the width or height.
const clamp = (n, low, high) => Math.min(high, Math.max(low, n))
/** An adjustment, which is in 1/100000 of the shorter side, as a fraction of the width. */
const across = (w, h, value, max = 1) => w ? clamp(value / 100000 * Math.min(w, h) / w, 0, max) : 0

// Every shape: (w, h, adjustments) -> [corners, box of the text: left, top, right, bottom]
const fixed = (points, box) => () => [points, box]
const mirror = shape => (...args) => { const [points, [l, t, r, b]] = shape(...args); return [points.map(([x, y]) => [1 - x, y]), [1 - r, t, 1 - l, b]] }
const swap = shape => (w, h, adjust) => { const [points, [l, t, r, b]] = shape(h, w, adjust); return [points.map(([x, y]) => [y, x]), [t, l, b, r]] }

const triangle = (w, h, { adj = 50000 }) => { const x = clamp(adj / 100000, 0, 1); return [[[0, 1], [x, 0], [1, 1]], [x / 2, 0.5, (x + 1) / 2, 1]] }
const diamond = fixed([[0, 0.5], [0.5, 0], [1, 0.5], [0.5, 1]], [0.25, 0.25, 0.75, 0.75])
const arrow = (w, h, { adj1 = 50000, adj2 = 50000 }) => {
  const y = (1 - clamp(adj1 / 100000, 0, 1)) / 2, head = across(w, h, adj2), x = 1 - head
  return [[[0, y], [x, y], [x, 0], [1, 0.5], [x, 1], [x, 1 - y], [0, 1 - y]], [0, y, x + head * 2 * y, 1 - y]]
}
const doubleArrow = (w, h, { adj1 = 50000, adj2 = 50000 }) => {
  const y = (1 - clamp(adj1 / 100000, 0, 1)) / 2, x = across(w, h, adj2, 0.5), l = x - x * 2 * y
  return [[[0, 0.5], [x, 0], [x, y], [1 - x, y], [1 - x, 0], [1, 0.5], [1 - x, 1], [1 - x, 1 - y], [x, 1 - y], [x, 1]], [l, y, 1 - l, 1 - y]]
}

const SHAPES = {
  __proto__: null, triangle, diamond, flowChartDecision: diamond,
  rtTriangle: fixed([[0, 1], [0, 0], [1, 1]], [1 / 12, 7 / 12, 7 / 12, 11 / 12]),
  parallelogram(w, h, { adj = 25000 }) {
    const x = across(w, h, adj), pad = (1 + 5 * x) / 12
    return [[[0, 1], [x, 0], [1, 0], [1 - x, 1]], [pad, pad, 1 - pad, 1 - pad]]
  },
  trapezoid(w, h, { adj = 25000 }) {
    const x = across(w, h, adj, 0.5), pad = x * 2 / 3
    return [[[0, 1], [x, 0], [1 - x, 0], [1, 1]], [pad, pad, 1 - pad, 1]]
  },
  hexagon(w, h, { adj = 25000 }) {
    const x = across(w, h, adj, 0.5), pad = (x > 0.25 ? 1 + 12 * x : 2 + 8 * x) / 24
    return [[[0, 0.5], [x, 0], [1 - x, 0], [1, 0.5], [1 - x, 1], [x, 1]], [pad, pad, 1 - pad, 1 - pad]]
  },
  homePlate(w, h, { adj = 50000 }) {
    const x = 1 - across(w, h, adj)
    return [[[0, 0], [x, 0], [1, 0.5], [x, 1], [0, 1]], [0, 0, (x + 1) / 2, 1]]
  },
  chevron(w, h, { adj = 50000 }) {
    const x = across(w, h, adj)
    return [[[0, 0], [1 - x, 0], [1, 0.5], [1 - x, 1], [0, 1], [x, 0.5]], x < 0.5 ? [x, 0, 1 - x, 1] : [0, 0, 1, 1]]
  },
  rightArrow: arrow, leftArrow: mirror(arrow), downArrow: swap(arrow), upArrow: swap(mirror(arrow)),
  leftRightArrow: doubleArrow, upDownArrow: swap(doubleArrow),
  wedgeRectCallout(w, h, { adj1 = -20833, adj2 = 62500 }) {
    // The tip leaves from the side it is nearest to, right or left of the middle.
    const x = clamp(adj1 / 100000, -100, 100), y = clamp(adj2 / 100000, -100, 100), tip = [x + 0.5, y + 0.5], flat = Math.abs(y) > Math.abs(x)
    const [a, b] = (flat ? x : y) > 0 ? [7 / 12, 10 / 12] : [2 / 12, 5 / 12], on = (vertical, positive) => vertical === flat && positive === ((flat ? y : x) > 0)
    return [[[0, 0], ...on(true, false) ? [[a, 0], tip, [b, 0]] : [], [1, 0], ...on(false, true) ? [[1, a], tip, [1, b]] : [],
      [1, 1], ...on(true, true) ? [[b, 1], tip, [a, 1]] : [], [0, 1], ...on(false, false) ? [[0, b], tip, [0, a]] : []], [0, 0, 1, 1]]
  },
  flowChartInputOutput: fixed([[0, 1], [0.2, 0], [1, 0], [0.8, 1]], [0.2, 0, 0.8, 1]),
  flowChartPreparation: fixed([[0, 0.5], [0.2, 0], [0.8, 0], [1, 0.5], [0.8, 1], [0.2, 1]], [0.2, 0, 0.8, 1]),
  flowChartManualInput: fixed([[0, 0.2], [1, 0], [1, 1], [0, 1]], [0, 0.2, 1, 1]),
  flowChartManualOperation: fixed([[0, 0], [1, 0], [0.8, 1], [0.2, 1]], [0.2, 0, 0.8, 1]),
  // Half an ellipse at either end, in 32 steps each.
  flowChartTerminator: fixed(Array.from({ length: 66 }, (_, i) => {
    const angle = ((i - (i > 32)) / 32 - 0.5) * Math.PI, r = 3475 / 21600
    return [(i > 32 ? r : 1 - r) + Math.cos(angle) * r, 0.5 + Math.sin(angle) / 2]
  }), [1018 / 21600, 3163 / 21600, 20582 / 21600, 18437 / 21600]),
  flowChartOffpageConnector: fixed([[0, 0], [1, 0], [1, 0.8], [0.5, 1], [0, 0.8]], [0, 0, 1, 0.8])
}

/** [corners, text box] of a preset shape, or undefined for any other. */
export function outline({ kind, adjust, flipH, flipV }, w, h) {
  let shape = SHAPES[kind]
  if (shape && flipH) shape = mirror(shape)
  if (shape && flipV) shape = swap(mirror(swap(shape)))
  return shape?.(w, h, adjust)
}
