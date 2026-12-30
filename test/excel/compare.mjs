// Compares pull requests with real Excel, on a Mac that has it. Needs git, Node and `npm ci`; changes no branch and no file outside test/out/.
//   node test/excel/compare.mjs              every open pull request from a claude/limit-* branch
//   node test/excel/compare.mjs 12 sparklines  only these: numbers, or names of samples
//   --no-excel  only our own pictures        --keep  use the pictures of Excel of the last run again
// For every workbook that a pull request adds to test/samples/: our picture before and after the change, Excel's picture of the same cells, and a
// screenshot of its window. The report is test/out/excel/index.html; excel-result.zip holds Excel's pictures, to hand on.
import { execFileSync, spawnSync } from 'node:child_process'
import { copyFileSync, existsSync, mkdirSync, readFileSync, readSync, rmSync, writeFileSync } from 'node:fs'
import { basename, join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'

const REPO = 'morimori00/xlsx2png', root = resolve(import.meta.dirname, '../..'), out = join(root, 'test/out/excel')
const flags = process.argv.slice(2).filter(a => a.startsWith('--')), wanted = process.argv.slice(2).filter(a => !a.startsWith('--'))
const withExcel = !flags.includes('--no-excel'), keep = flags.includes('--keep')
if (withExcel && !keep && !existsSync('/Applications/Microsoft Excel.app')) throw new Error('Microsoft Excel is not in /Applications. Use --no-excel to draw only our pictures.')
const git = (...args) => execFileSync('git', args, { cwd: root, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }).trim()

const answer = await fetch(`https://api.github.com/repos/${REPO}/pulls?state=open&per_page=100`)
if (!answer.ok) throw new Error(`GitHub answered ${answer.status}`)
const pulls = (await answer.json()).filter(p => p.head.ref.startsWith('claude/limit-') && p.head.repo?.full_name === REPO)
  .map(p => ({ number: p.number, title: p.title, url: p.html_url, ref: p.head.ref, slug: p.head.ref.slice('claude/limit-'.length), body: p.body ?? '' }))
  .filter(p => !wanted.length || wanted.includes(String(p.number)) || wanted.includes(p.slug)).sort((a, b) => a.number - b.number)
if (!pulls.length) throw new Error('No such pull request is open')

mkdirSync(out, { recursive: true })
git('fetch', '--quiet', 'origin', 'main', ...pulls.map(p => `+refs/heads/${p.ref}:refs/remotes/origin/${p.ref}`))
const books = []
for (const p of pulls) {
  const dir = join(out, p.slug), head = `origin/${p.ref}`, base = git('merge-base', 'origin/main', head)
  const code = [['before', base], ['after', head]].map(([name, commit]) => {
    const to = join(dir, name)
    rmSync(to, { recursive: true, force: true })
    mkdirSync(to, { recursive: true })
    execFileSync('tar', ['x', '-C', to], { input: execFileSync('git', ['archive', commit, 'src', 'package.json'], { cwd: root, maxBuffer: 1 << 28 }) })
    return to
  })
  for (const path of git('diff', '--name-only', '--diff-filter=A', base, head, '--', 'test/samples').split('\n').filter(f => f.endsWith('.xlsx'))) {
    const name = basename(path, '.xlsx'), file = join(dir, `${name}.xlsx`), book = { ...p, name, file, dir, notes: [] }
    writeFileSync(file, execFileSync('git', ['show', `${head}:${path}`], { cwd: root, maxBuffer: 1 << 28 }))
    for (const [i, version] of ['before', 'after'].entries()) {
      const { sheetToPng } = await import(pathToFileURL(join(code[i], 'src/index.js')))
      await sheetToPng(readFileSync(file)).then(png => writeFileSync(join(dir, `${name}-${version}.png`), png), e => book.notes.push(`${version}: ${e.message}`))
    }
    const { readWorkbook } = await import(pathToFileURL(join(code[1], 'src/xlsx.js')))
    const { cols, rows } = await (await readWorkbook(readFileSync(file))).sheet(0)
    book.range = `A1:${letters(Math.min(cols.length, 60))}${Math.min(rows.length, 200)}`
    books.push(book)
    console.log(`#${p.number} ${name}: drawn`)
  }
}
if (withExcel && !keep) for (const book of books) await excel(book)
report()

function letters(n) { return n > 26 ? letters(Math.floor((n - 1) / 26)) + letters((n - 1) % 26 + 1) : String.fromCharCode(64 + n) }

/** Runs an AppleScript; gives its output, or null and a note in the report. Each step is a script of its own, as one unknown word stops a whole script. */
function script(book, what, lines, ...args) {
  const r = spawnSync('osascript', ['-', ...args], { input: lines, encoding: 'utf8', timeout: 45000 })
  if (r.status === 0) return r.stdout.trim()
  book.notes.push(`${what}: ${r.stderr?.trim() || 'no answer from Excel'}`)
  return null
}

async function excel(book) {
  const picture = join(book.dir, `${book.name}-excel.png`), screen = join(book.dir, `${book.name}-screen.png`)
  for (const f of [picture, screen]) rmSync(f, { force: true })
  // Opened as from the Finder: Excel then may read the file without asking.
  const copy = join(book.dir, `compare-${book.name}.xlsx`)
  copyFileSync(book.file, copy)
  spawnSync('open', ['-a', 'Microsoft Excel', copy])
  const opened = script(book, 'open', `on run {bookName}
    repeat 60 times
      tell application "Microsoft Excel"
        try
          if name of active workbook starts with bookName then return "ok"
        end try
      end tell
      delay 0.5
    end repeat
    error "the workbook did not open"
  end run`, `compare-${book.name}`)
  if (/-1743/.test(book.notes.at(-1) ?? '')) throw new Error('macOS does not let the terminal control Excel. System Settings > Privacy & Security > Automation: allow Microsoft Excel for the terminal, then run this again.')
  if (!opened) {
    process.stdout.write(`\n#${book.number} ${book.name}: Excel did not open it. Does it show a message, such as an offer to repair the file?\nClose the message, then press Enter here. `)
    readSync(0, Buffer.alloc(1000))
    return
  }
  script(book, 'window', `tell application "Microsoft Excel"
    activate
    set bounds of window 1 to {0, 30, 1400, 930}
    set zoom of active window to 100
  end tell`)
  const bounds = script(book, 'bounds', `tell application "Microsoft Excel"
    set {l, t, r, b} to bounds of window 1
    return (l as text) & "," & (t as text) & "," & ((r - l) as text) & "," & ((b - t) as text)
  end tell`)
  await new Promise(done => setTimeout(done, 1200)) // charts and pictures appear a little later
  const shot = bounds && spawnSync('screencapture', ['-x', '-R', bounds.replace(/\s/g, ''), screen], { encoding: 'utf8' })
  if (shot && !existsSync(screen)) book.notes.push(`screenshot: ${shot.stderr?.trim() || 'failed'} (System Settings > Privacy & Security > Screen Recording: allow the terminal)`)
  // "wanted", as "cells" may be a word of Excel itself.
  const copied = script(book, 'copy as picture', `on run {wanted}
    tell application "Microsoft Excel" to copy picture (range wanted of active sheet) appearance screen format bitmap
  end run`, book.range) ?? script(book, 'copy as picture, plain', `on run {wanted}
    tell application "Microsoft Excel" to copy picture (range wanted of active sheet)
  end run`, book.range)
  const save = (kind, file) => script(book, `clipboard as ${kind}`, `on run {savePath}
    delay 0.5
    set theData to the clipboard as ${kind}
    set f to open for access (POSIX file savePath) with write permission
    set eof f to 0
    write theData to f
    close access f
  end run`, file)
  if (copied !== null && save('«class PNGf»', picture) === null) {
    const tiff = picture.replace('.png', '.tiff')
    if (save('TIFF picture', tiff) !== null) spawnSync('sips', ['-s', 'format', 'png', tiff, '--out', picture])
    rmSync(tiff, { force: true })
  }
  // Only the workbook of this script: never one that was open already.
  script(book, 'close', `on run {bookName}
    tell application "Microsoft Excel"
      if name of active workbook starts with bookName then close active workbook saving no
    end tell
  end run`, `compare-${book.name}`)
  rmSync(copy, { force: true })
  console.log(`#${book.number} ${book.name}: ${[existsSync(picture) && 'picture', existsSync(screen) && 'screenshot'].filter(Boolean).join(' and ') || 'NO picture'} from Excel`)
}

function report() {
  const esc = s => String(s).replace(/[&<>"]/g, c => `&#${c.charCodeAt(0)};`)
  const image = (b, kind, label) => {
    const file = `${b.slug}/${b.name}-${kind}.png`
    return existsSync(join(out, file)) ? `<figure><figcaption>${label}</figcaption><a href="${esc(file)}" target="_blank"><img src="${esc(file)}" loading="lazy"></a></figure>` : ''
  }
  const points = body => /^## Excel で確認[^\n]*\n([\s\S]*?)(?=^## |$(?![\s\S]))/m.exec(body.replaceAll('\r', ''))?.[1].trim() ?? ''
  writeFileSync(join(out, 'index.html'), `<!doctype html><html lang="ja"><meta charset="utf-8"><title>xlsx2png と Excel の比較</title>
<style>
body { font: 14px/1.6 system-ui, sans-serif; margin: 24px; color: #1f2328; background: #fff }
section { border-top: 1px solid #d0d7de; padding: 16px 0 }
h2 { font-size: 17px; margin: 0 0 8px }
.images { display: grid; grid-template-columns: repeat(auto-fit, minmax(440px, 1fr)); gap: 16px }
figure { margin: 0 } figcaption { font-weight: 600 } img { max-width: 100%; border: 1px solid #d0d7de }
pre { white-space: pre-wrap; font: inherit; background: #f6f8fa; padding: 8px 12px; margin: 8px 0 }
.notes { color: #b42318 } label { margin-right: 16px } textarea { width: 100%; box-sizing: border-box; min-height: 44px; font: inherit }
header { position: sticky; top: 0; background: #fff; padding: 8px 0; z-index: 1 }
</style>
<header><strong>xlsx2png と Excel の比較</strong>（${books.length} 件） <button id="copy">結果をコピー</button> <span id="done"></span></header>
${books.map(b => `<section data-pr="${b.number}" data-name="${esc(b.name)}">
<h2><a href="${esc(b.url)}">#${b.number}</a> ${esc(b.title)}</h2>
${points(b.body) && `<pre>${esc(points(b.body))}</pre>`}
<div class="images">${image(b, 'excel', 'Excel（正解）')}${image(b, 'after', '変更後（このPR）')}${image(b, 'before', '変更前（main）')}${image(b, 'screen', 'Excel の画面')}</div>
${b.notes.length ? `<pre class="notes">${esc(b.notes.join('\n'))}</pre>` : ''}
<p>${['OK', '要修正', '保留'].map(v => `<label><input type="radio" name="v-${esc(b.slug)}-${esc(b.name)}" value="${v}"> ${v}</label>`).join('')}<a href="${esc(`${b.slug}/${b.name}.xlsx`)}">ブックを開く</a></p>
<textarea placeholder="違っていた点"></textarea></section>`).join('\n')}
<script>
const sections = [...document.querySelectorAll('section')], key = s => 'xlsx2png-' + s.dataset.pr + '-' + s.dataset.name
for (const s of sections) {
  let saved = {}
  try { saved = JSON.parse(localStorage.getItem(key(s))) ?? {} } catch {}
  for (const r of s.querySelectorAll('input')) r.checked = r.value === saved.verdict
  s.querySelector('textarea').value = saved.note ?? ''
  s.addEventListener('input', () => { try { localStorage.setItem(key(s), JSON.stringify(read(s))) } catch {} })
}
function read(s) { return { verdict: s.querySelector('input:checked')?.value, note: s.querySelector('textarea').value.trim() } }
document.getElementById('copy').onclick = async () => {
  const text = sections.map(s => { const { verdict, note } = read(s); return 'PR ' + s.dataset.pr + ' ' + s.dataset.name + ': ' + (verdict ?? '未確認') + (note ? ' - ' + note.replaceAll('\\n', ' / ') : '') }).join('\\n')
  try { await navigator.clipboard.writeText(text); document.getElementById('done').textContent = 'コピーしました' } catch { prompt('コピーしてください', text) }
}
</script></html>`)
  writeFileSync(join(out, 'notes.json'), JSON.stringify(books.map(b => ({ pr: b.number, name: b.name, range: b.range, notes: b.notes })), null, 1))
  const pictures = books.flatMap(b => ['excel', 'screen'].map(k => `${b.slug}/${b.name}-${k}.png`)).filter(f => existsSync(join(out, f)))
  if (pictures.length) {
    rmSync(join(out, 'excel-result.zip'), { force: true })
    spawnSync('zip', ['-q', 'excel-result.zip', 'notes.json', ...pictures], { cwd: out })
  }
  console.log(`\nReport: ${join(out, 'index.html')}${pictures.length ? `\nPictures of Excel: ${join(out, 'excel-result.zip')}` : ''}`)
  if (withExcel) spawnSync('open', [join(out, 'index.html')])
}
