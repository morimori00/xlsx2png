// Right-to-left sheets and text (ECMA-376 Part 1, 18.3.1.87, 18.8.1 and I.4).

const RTL = '\\u0590-\\u08ff\\u200f\\ufb1d-\\ufdff\\ufe70-\\ufeff\\u{10800}-\\u{10fff}\\u{1e800}-\\u{1efff}'
const STARTS_RTL = new RegExp(`^[^\\p{L}\\u200e\\u200f]*(?=[\\p{L}\\u200f])[${RTL}]`, 'u')

/** Whether a cell is read from right to left: as its style says, else (0, context) by its first letter. */
export const isRtl = ({ type, text, style: { align } }) => align.readingOrder ? align.readingOrder === 2 && type === 's' : STARTS_RTL.test(text)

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
      return { ...cell, c: at(cell.c), style: left || right ? { ...style, border: { ...style.border, left: right, right: left } } : style }
    }),
    // `first` is the column of the cell that a merge shows, now at its right end.
    merges: sheet.merges.map(m => ({ ...m, c: at(m.c2), c2: at(m.c), first: at(m.c) })),
    blockers: sheet.blockers?.map(({ r, c }) => ({ r, c: at(c) })),
    shapes: sheet.shapes?.map(s => {
      if (!s.size) return { ...s, from: { ...corner(s.to), r: s.from.r, dy: s.from.dy }, to: { ...corner(s.from), r: s.to.r, dy: s.to.dy } }
      const x = X[s.from.c] + inside(s.from) + s.shift[0]
      return { ...s, from: { ...s.from, c: 0, dx: 0 }, shift: [X.at(-1) - x - s.size[0], s.shift[1]] }
    })
  }
}
