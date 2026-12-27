# sheetshot

Excel（`.xlsx`）のシートをPNGまたはbase64の画像に変換する軽量JavaScriptライブラリです。ブラウザでは依存ゼロ、Nodeでは `@napi-rs/canvas` だけを使います。ファイルは外部に送信されません。

```js
import { sheetNames, sheetToPng, sheetToBase64 } from 'sheetshot'

// ブラウザ（FileはそのままBlobとして渡せる）
const file = input.files[0]
img.src = 'data:image/png;base64,' + await sheetToBase64(file, { sheet: '見積書' })

// Node: npm install @napi-rs/canvas
await writeFile('out.png', await sheetToPng(await readFile('book.xlsx'), { sheet: 0, scale: 2 }))
```

| 関数 | 戻り値 |
|---|---|
| `sheetNames(data)` | シート名の配列 |
| `sheetToPng(data, options?)` | PNGの `Uint8Array` |
| `sheetToBase64(data, options?)` | base64文字列（`data:` 接頭辞なし） |

- `data`: `ArrayBuffer` / `Uint8Array` / `Blob`（`File`）
- `options.sheet`: シート名または0始まりの番号。既定は `0`
- `options.scale`: 拡大率。既定は `2`

## 対応範囲

対応: 文字、数値と日付の表示形式（和暦を含む）、フォント、塗りつぶし、テーマ色、罫線、結合、折り返し、列幅と行の高さ、非表示の行と列、目盛線、図形（四角形、角丸、楕円、直線、矢印、テキストボックス、グループ）、貼り付けた画像（PNG、JPEG、GIF）、グラフ、条件付き書式。

非対応: ウォーターフォールやツリーマップなど新しい種類のグラフ、等高線グラフ、EMF/WMF形式の画像、テーブルの縞模様、文字の回転、`.xls` / `.xlsb`、パスワード付きファイル。

- グラフ: 棒、折れ線、面、円、ドーナツ、散布図、バブル、レーダー、株価、複合（第2軸）。3-D は平面で、補助円グラフ付きの円は普通の円で描きます。誤差範囲、データテーブル、線形以外の近似曲線は描きません。項目軸が複数段のときは最も内側の段だけを表示します。
- 条件付き書式: 値、数式、文字列、日付、重複、上位/下位、平均、カラースケール、データバー、アイコン。数式はよく使う関数（`AND`、`COUNTIF`、`WEEKDAY`、`TODAY`、`VLOOKUP` など約110個）を計算します。`TODAY()` は変換した日の日付です。
- 描けないグラフと計算できない条件は飛ばし、`console.warn` に `sheetshot: ...` と出します。
- 上記以外の図形は外枠の四角形で、折れ線や曲線のコネクタは直線で描きます。影と縦書きは再現しません。
- 数式は再計算せず、ファイルに保存済みの計算結果を表示します。結果が保存されていないセルは空になります。
- 画像は1辺16384pxまでです。超える場合はエラーになるので `scale` を下げてください。
- 動作環境: Node 21.2以上、または `OffscreenCanvas` と `DecompressionStream('deflate-raw')` があるブラウザ。

## フォント

列幅、行の高さ、書体はWindows版Excelに合わせます。フォント自体は同梱していないので、次のものを使います。

| 環境 | 使うフォント |
|---|---|
| Mac + Node | Office for Macに同梱のWindows用フォント（游ゴシック、メイリオ、MS Pゴシック、Calibri、Aptosなど）を自動で読み込み |
| Windows | OSとOfficeのフォント |
| Linux、OfficeのないMac | 入っているフォント。なければ代替フォント |
| ブラウザ | 見ている人のPCに入っているフォント |

Linuxなどで正規のフォントファイルがある場合は、変換前に登録します。

```js
import { GlobalFonts } from '@napi-rs/canvas'
GlobalFonts.loadFontsFromDir('/path/to/fonts')
```

文字の輪郭のにじませ方（ClearTypeなど）は再現しないため、Windowsの画面とピクセル単位では一致しません。

開発: `npm install && npm test`
