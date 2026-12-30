// Right-to-left sheets and text (ECMA-376 Part 1, 18.3.1.87, 18.8.1 and I.4).

const RTL = '\\u0590-\\u08ff\\u200f\\ufb1d-\\ufdff\\ufe70-\\ufeff\\u{10800}-\\u{10fff}\\u{1e800}-\\u{1efff}'
const FIRST = new RegExp(`^[${RTL}]`, 'u'), ANY = new RegExp(`[${RTL}]`, 'u'), STRONG = /[\p{L}\d]/u

/** Whether text runs from right to left in its context. In Excel its very first character decides, even if that is a bracket. */
export const startsRtl = text => FIRST.test(text)

/** Whether a cell is read from right to left: as its style says, else (0, context) by its first character. */
export const isRtl = ({ type, text, style: { align } }) => align.readingOrder ? align.readingOrder === 2 && type === 's' : startsRtl(text)

/**
 * Pieces of a line, which are drawn one after the other, in the order in which they are seen: those that run against the
 * direction of the line change places. ponytail: a piece with both kinds of letters counts as what its first one is
 */
export function visualOrder(pieces, rtl) {
  if (pieces.length < 2 || !rtl && !pieces.some(p => ANY.test(p.text))) return pieces
  const against = pieces.map(({ text }) => { const first = STRONG.exec(text)?.[0]; return first ? ANY.test(first) !== rtl : null })
  const out = []
  for (let i = 0; i < pieces.length;) {
    let end = i + 1
    if (against[i]) {
      for (let k = i + 1; k < pieces.length && against[k] !== false; k++) if (against[k]) end = k + 1 // pieces between two of them go along
    }
    out.push(...pieces.slice(i, end).reverse())
    i = end
  }
  return rtl ? out.reverse() : out
}

/**
 * The sheet with its columns the other way round, so that it can be drawn like any other. Borders are stored by their
 * logical side and change sides; alignments are not. `X` are the left edges of `cols`, both still in the stored order.
 */
export function mirror(sheet, cols, X) {
  const at = c => cols.length - 1 - c, inside = ({ c, dx }) => Math.min(dx, cols[c] ?? 0)
  const corner = p => ({ ...p, c: Math.max(0, at(p.c)), dx: (cols[p.c] ?? 0) - inside(p) })
  return {
    ...sheet,
    cells: sheet.cells.map(cell => {
      const { style } = cell, { left, right } = style.border
      return { ...cell, c: at(cell.c), ...(cell.across && { across: at(cell.across) }), style: left || right ? { ...style, border: { ...style.border, left: right, right: left } } : style }
    }),
    // `first` is the column of the cell that a merge shows, now at its right end.
    merges: sheet.merges.map(m => ({ ...m, c: at(m.c2), c2: at(m.c), first: at(m.c) })),
    ...Object.fromEntries(['blockers', 'sparklines', 'filters', 'marks'].map(name => [name, sheet[name]?.map(item => ({ ...item, c: at(item.c) }))])),
    shapes: sheet.shapes?.map(s => {
      if (s.note) s = { ...s, note: { ...s.note, c: at(s.note.c) } }
      if (!s.size) return { ...s, from: { ...corner(s.to), r: s.from.r, dy: s.from.dy }, to: { ...corner(s.from), r: s.to.r, dy: s.to.dy } }
      const x = X[s.from.c] + inside(s.from) + s.shift[0]
      return { ...s, from: { ...s.from, c: 0, dx: 0 }, shift: [X.at(-1) - x - s.size[0], s.shift[1]] }
    })
  }
}
