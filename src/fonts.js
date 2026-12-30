// Excel stores localized names; canvases often know only the English ones. Keys are NFKC-normalized.
const ENGLISH = {
  '游ゴシック': 'Yu Gothic', '游明朝': 'Yu Mincho', 'メイリオ': 'Meiryo',
  'MS ゴシック': 'MS Gothic', 'MS Pゴシック': 'MS PGothic', 'MS 明朝': 'MS Mincho', 'MS P明朝': 'MS PMincho',
  'HG丸ゴシックM-PRO': 'HGMaruGothicMPRO', 'BIZ UDゴシック': 'BIZ UDGothic', 'BIZ UDPゴシック': 'BIZ UDPGothic',
  'BIZ UD明朝': 'BIZ UDMincho', 'BIZ UDP明朝': 'BIZ UDPMincho'
}
for (const p of ['', 'P', 'S']) {
  Object.assign(ENGLISH, {
    [`HG${p}創英角ゴシックUB`]: `HG${p}SoeiKakugothicUB`, [`HG${p}ゴシックE`]: `HG${p}GothicE`, [`HG${p}明朝E`]: `HG${p}MinchoE`
  })
}
const WEIGHTS = { Light: 300, Semilight: 350, Medium: 500, Demibold: 600, Semibold: 600 }

/** { family: English family name, weight } for a font name as Excel stores it ("游ゴシック Light"). */
export function resolveFont(name) {
  const plain = name.normalize('NFKC').trim()
  const [, base, suffix] = /^(.+?) (Light|Semilight|Medium|Demibold|Semibold)$/i.exec(plain) ?? [, plain]
  const weight = suffix && WEIGHTS[suffix[0].toUpperCase() + suffix.slice(1).toLowerCase()]
  return { family: ENGLISH[base] ?? base, weight: weight ?? 400 }
}

// Windows metrics per em: digit advance (from the font files), and line height tuned to Excel's default row
// heights at 96 dpi (Calibri 11 -> 20px, Yu Gothic 11 and Meiryo 11 -> 25px, MS PGothic 11 -> 18px, Arial 10 -> 17px).
// The last number is the line height inside shapes and charts: that of the font, times 1.3 for East Asian ones.
const METRICS = [
  [/^(calibri|carlito|aptos narrow)$/i, 0.507, 1.221, 1.221], [/^aptos/i, 0.534, 1.221, 1.221], [/^times/i, 0.5, 1.16, 1.107],
  [/^yu gothic ui/i, 0.539, 1.33, 1.729], [/^yu mincho/i, 0.542, 1.54, 1.673], [/^yu/i, 0.556, 1.54, 1.673],
  [/^meiryo ui/i, 0.621, 1.27, 1.651], [/^meiryo/i, 0.621, 1.54, 1.95], [/^(ms|hg)/i, 0.5, 1.09, 1.3]
]
const metrics = name => {
  const { family } = resolveFont(name)
  return METRICS.find(([re]) => re.test(family)) ?? [null, 0.556, 1.16, 1.15]
}

/** Width in px of the widest digit: the unit of Excel's column widths. */
export function digitWidth({ name, size }) {
  const px = size * 96 / 72, [, digit] = metrics(name)
  // The MS and HG fonts have bitmaps or hints for whole pixel sizes: half the rounded size.
  return Math.max(1, Math.round(digit === 0.5 && !/^times/i.test(name) ? Math.round(px) / 2 : px * digit))
}

/**
 * Superscript and subscript, in em of the full size: letters are `SCRIPT_SIZE` high, `rise` above the baseline, and need
 * `extra` room in the line. Taken from the OS/2 table of Carlito, which has the metrics of Calibri.
 */
export const SCRIPT_SIZE = 0.65
export const SCRIPTS = { superscript: { rise: 0.477, extra: 0.14 }, subscript: { rise: -0.14, extra: 0.05 } }

/** Height in px of one line of text, which is also the automatic row height for it. */
export const lineHeight = ({ name, size, script }) =>
  Math.floor(Math.round(size * 96 / 72) * metrics(name)[2]) + 2 + (script ? Math.round(size * 96 / 72 * SCRIPTS[script].extra) : 0)

/** Height in px of one line of text in a shape or chart. */
export const shapeLineHeight = ({ name, size }) => size * 96 / 72 * metrics(name)[3]

/** Name for one weight of a family from a collection. The canvas cannot pick weights among faces loaded from memory. */
export const weightName = (family, weight) => `${family} ${weight}`

// Font loaders read only the first face of a .ttc. Families further in: [weight, file, face index].
const COLLECTIONS = {
  'MS PGothic': [[400, 'msgothic.ttc', 2]], 'MS UI Gothic': [[400, 'msgothic.ttc', 1]], 'MS PMincho': [[400, 'msmincho.ttc', 1]],
  'Meiryo UI': [[400, 'meiryo.ttc', 2], [700, 'meiryob.ttc', 2]], 'Yu Gothic UI': [[400, 'YuGothM.ttc', 1], [700, 'YuGothB.ttc', 1]]
}
for (const [name, file] of [['SoeiKakugothicUB', 'HGRSGU.ttc'], ['GothicE', 'HGRGE.ttc'], ['MinchoE', 'HGRME.ttc']]) {
  COLLECTIONS['HGP' + name] = [[400, file, 1]]
  COLLECTIONS['HGS' + name] = [[400, file, 2]]
}
let officeFonts // directory, '' when there is none
const loaded = new Set()

/**
 * Office for Mac ships the Windows fonts (Yu Gothic, Meiryo, MS PGothic, Calibri, Aptos, ...) inside its apps.
 * Makes them available to @napi-rs/canvas. Elsewhere the system fonts are used as they are.
 */
export async function loadOfficeFonts(GlobalFonts, names) {
  if (typeof process === 'undefined' || process.platform !== 'darwin') return
  const node = 'node:fs' // a variable, so that browser bundlers do not try to resolve it
  const { existsSync, readFileSync } = await import(/* webpackIgnore: true */ /* @vite-ignore */ node)
  if (officeFonts === undefined) {
    officeFonts = ['Excel', 'Word', 'PowerPoint'].map(app => `/Applications/Microsoft ${app}.app/Contents/Resources/DFonts`).find(existsSync) ?? ''
    if (officeFonts) GlobalFonts.loadFontsFromDir(officeFonts)
  }
  for (const family of new Set(names.map(n => resolveFont(n).family))) {
    if (!officeFonts || loaded.has(family)) continue
    loaded.add(family)
    for (const [weight, file, index] of COLLECTIONS[family] ?? []) {
      if (!existsSync(`${officeFonts}/${file}`)) continue
      const bytes = readFileSync(`${officeFonts}/${file}`)
      bytes.copyWithin(12, 12 + 4 * index, 16 + 4 * index) // the first entry now points at the wanted face
      GlobalFonts.register(bytes, weightName(family, weight))
    }
  }
}
