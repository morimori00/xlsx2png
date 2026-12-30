// Decides whether a pull request of the daily rendering task may be merged without a review.
//   node .github/gate.mjs pr.json      pr.json: the pull request, as the GitHub API returns it
// Run from a clean checkout of main, with its node_modules. It judges the result of merging the pull request into main,
// always with the copy of this file on main, so a pull request cannot loosen its own rules. The report goes to report.md,
// and `pass` and `base` to $GITHUB_OUTPUT. Pixels prove that nothing old has changed, not that something new looks like Excel.
import { execFileSync, spawnSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { appendFileSync, cpSync, existsSync, mkdtempSync, readdirSync, readFileSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const TITLE = '[Daily rendering improvement]'
const MAX_LINES = 100 // added + removed lines in src/
const ALLOWED = /^(src\/[\w-]+\.js|test\/.+|README(\.ja)?\.md|SPEC\.md)$/
const SENSITIVE = /^src\/(index|xml)\.js$/ // the public API, and the parser of untrusted input
const LIMITS = /\bMAX_\w+|\bbudget\b|\bspend\b|\bexhausted\b|\d(e[4-9]|_000_000)\b/ // lines that bound time or memory
const EVIDENCE = /https:\/\/([\w-]+\.)*(microsoft\.com|ecma-international\.org|iso\.org)\/\S+/

if (process.argv[2] === 'render') await render(...process.argv.slice(3))
else judge(JSON.parse(readFileSync(process.argv[2], 'utf8')))

/** Prints { 'file > sheet': hash of the PNG, or the error } as drawn by the xlsx2png in `dir`. */
async function render(dir, ...files) {
  const { sheetNames, sheetToPng } = await import(pathToFileURL(join(dir, 'src/index.js')))
  const out = {}
  for (const file of files) {
    const data = readFileSync(file), name = file.replace(/^.*\/(?=(docs|test)\/)/, '')
    for (const sheet of await sheetNames(data)) {
      out[`${name} > ${sheet}`] = await sheetToPng(data, { sheet }).then(png => createHash('sha256').update(png).digest('hex'), e => `error: ${e.message}`)
    }
  }
  console.log('\n' + JSON.stringify(out))
}

function judge(pr) {
  const git = (...args) => execFileSync('git', args, { encoding: 'utf8', maxBuffer: 1 << 28 })
  const base = git('rev-parse', 'HEAD').trim(), main = resolve('.'), work = mkdtempSync(join(tmpdir(), 'gate-'))
  const merged = join(work, 'merged'), before = join(work, 'before'), checks = []
  const check = (label, bad) => checks.push({ label, bad: [bad].flat().filter(Boolean) })
  // Code of the pull request runs only in these children: without the environment of the job, and not forever.
  const run = (cwd, ...args) => spawnSync(process.execPath, args, {
    cwd, encoding: 'utf8', timeout: 300_000, maxBuffer: 1 << 28, env: { PATH: process.env.PATH, HOME: process.env.HOME }
  })

  check('このタスクが作成した main 向けのPRで、下書きではない', [
    !pr.title.trim().endsWith(TITLE) && `タイトルの末尾に ${TITLE} がない`, pr.draft && '下書き',
    pr.base.ref !== 'main' && 'main 向けではない', pr.head.repo?.full_name !== pr.base.repo.full_name && 'フォークからのPR'
  ])
  const evidence = /^#+[^\n]*根拠[^\n]*\n([\s\S]*?)(?=^#|$(?![\s\S]))/m.exec((pr.body ?? '').replaceAll('\r', ''))?.[1] ?? ''
  check('本文の「根拠」に公式資料のURLがある（内容が正しいかは判定しない）', !EVIDENCE.test(evidence) && 'Microsoft、ECMA、ISO のURLがない')

  for (const dir of [merged, before]) {
    git('worktree', 'add', '--quiet', '--detach', dir, base)
    symlinkSync(join(main, 'node_modules'), join(dir, 'node_modules'))
  }
  const merge = spawnSync('git', ['-C', merged, '-c', 'user.name=gate', '-c', 'user.email=gate@localhost', 'merge', '--quiet', '--no-commit', '--no-ff', pr.head.sha], { encoding: 'utf8' })
  check('main とコンフリクトしない', merge.status !== 0 && '自動でマージできない')
  if (merge.status === 0) inspect()
  for (const dir of [merged, before]) git('worktree', 'remove', '--force', dir)

  const pass = checks.every(c => !c.bad.length)
  writeFileSync('report.md', [
    '<!-- gate -->', `### 自動判定: ${pass ? '✅ 自動マージの条件を満たしています' : '👀 レビューが必要です'}`, '',
    ...checks.flatMap(c => [`- ${c.bad.length ? '❌' : '✅'} ${c.label}`, ...c.bad.map(b => `  - ${b}`)]), '',
    `\`${pr.head.sha.slice(0, 7)}\` を main の \`${base.slice(0, 7)}\` にマージした結果で判定しました。`, ''
  ].join('\n'))
  if (process.env.GITHUB_OUTPUT) appendFileSync(process.env.GITHUB_OUTPUT, `pass=${pass}\nbase=${base}\n`)
  console.log(readFileSync('report.md', 'utf8'))

  function inspect() {
    const diff = (...args) => git('-C', merged, 'diff', '--cached', '--no-renames', ...args, base)
    const raw = diff('--raw', '-z').split('\0'), changes = []
    for (let i = 0; i + 1 < raw.length; i += 2) {
      const [, mode, , , status] = raw[i].split(' ')
      changes.push({ path: raw[i + 1], status, mode })
    }
    const code = p => `\`${p.replaceAll('`', "'")}\``, list = (items, why) => items.map(c => `${code(c.path)}: ${why}`)
    check('変更は src/、test/、README、SPEC.md の通常ファイルだけで、削除がない', [
      ...list(changes.filter(c => !ALLOWED.test(c.path)), '対象外のファイル'), ...list(changes.filter(c => c.status === 'D'), '削除'),
      ...list(changes.filter(c => c.status !== 'D' && c.mode !== '100644'), '通常のファイルではない')
    ])
    check('既存のテストとサンプルを変更していない', list(changes.filter(c => c.path.startsWith('test/') && c.status !== 'A'), '既存のファイル'))

    const lines = diff('--numstat', '-z').split('\0').filter(Boolean).map(l => l.split('\t'))
      .filter(l => l[2].startsWith('src/')).reduce((n, [added, removed]) => n + (+added || 0) + (+removed || 0), 0)
    check(`src/ の差分が ${MAX_LINES} 行以内（${lines} 行）`, lines > MAX_LINES && '大きすぎる')

    const zip = dir => /\/\/ ---- ZIP ----[\s\S]*?(?=\/\/ ---- )/.exec(readFileSync(join(dir, 'src/xlsx.js'), 'utf8'))?.[0]
    const limits = diff('--unified=0', '--', 'src').split('\n').filter(l => /^[-+](?![-+]{2} )/.test(l) && LIMITS.test(l))
    check('公開API、ZIP・XMLの読み込み、処理量の上限に触れていない', [
      ...list(changes.filter(c => SENSITIVE.test(c.path)), '必ずレビューするファイル'),
      (!zip(before) || zip(before) !== zip(merged)) && '`src/xlsx.js` の ZIP の部分', ...limits.map(l => `上限に関わる行: ${code(l.slice(0, 120))}`)
    ])

    const tests = readdirSync(join(merged, 'test')).filter(f => f.endsWith('.test.js')).map(f => `test/${f}`)
    check('マージ後のコードで全テストが成功する', run(merged, '--test', ...tests).status !== 0 && '失敗したテストがある')

    const added = changes.filter(c => c.status === 'A' && c.path.startsWith('test/')).map(c => c.path)
    const books = dir => ['docs/samples', 'test', 'test/samples'].flatMap(d => !existsSync(join(dir, d)) ? []
      : readdirSync(join(dir, d)).filter(f => f.endsWith('.xlsx')).map(f => join(dir, d, f)))
    const draw = (dir, files) => {
      const r = files.length ? run(main, fileURLToPath(import.meta.url), 'render', dir, ...files) : { status: 0, stdout: '{}' }
      return r.status === 0 ? JSON.parse(r.stdout.trimEnd().split('\n').at(-1)) : null
    }
    const old = books(before), a = draw(before, old), b = draw(merged, old)
    const changed = a && b && Object.keys(a).filter(k => a[k] !== b[k])
    check(`既存のサンプル ${old.length} 冊（${Object.keys(a ?? {}).length} シート）の画像が完全に一致する`,
      changed ? changed.map(k => `${code(k)}: 画像が変わる`) : '描画を完了できない')

    const samples = added.filter(p => /^test\/samples\/[^/]+\.xlsx$/.test(p))
    check('新しいサンプルブックがあり、変更によって描画が変わる', samples.length ? samples.flatMap(p => {
      const file = join(merged, p), x = draw(before, [file]), y = draw(merged, [file])
      if (!y || Object.values(y).some(v => v.startsWith('error: '))) return `${code(p)}: 描画できない`
      return x && Object.keys(y).every(k => x[k] === y[k]) ? `${code(p)}: 変更前と同じ画像になる` : []
    }) : '`test/samples/*.xlsx` の追加がない')

    // Last, as it puts the new files of test/ next to the old code.
    const fresh = added.filter(p => /^test\/[^/]+\.test\.js$/.test(p))
    for (const p of added) cpSync(join(merged, p), join(before, p), { recursive: true })
    check('新しいテストがあり、変更前のコードでは失敗する', fresh.length
      ? fresh.filter(p => run(before, '--test', p).status === 0).map(p => `${code(p)}: 変更前でも成功する`) : '`test/*.test.js` の追加がない')
  }
}
