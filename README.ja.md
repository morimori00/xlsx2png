# xlsx2png

[English](README.md)

Excel（`.xlsx`）のシートをPNGまたはbase64の画像に変換する軽量JavaScriptライブラリです。ブラウザでは依存ゼロ、Nodeでは `@napi-rs/canvas` だけを使います。ファイルは外部に送信されません。

```js
import { sheetNames, sheetToPng, sheetToBase64 } from 'xlsx2png'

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

## 見本

どの画像も、横のExcelファイルをxlsx2pngで変換したままのものです（MacでOfficeのフォントを使用）。ファイルをExcelで開いて見比べられます。

### グラフ

棒、折れ線、面、円、ドーナツ、散布図、バブル、レーダー、株価。積み上げ、100%積み上げ、第2軸、データラベル、凡例、線形近似曲線、日付軸、対数軸にも対応します。[charts.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/charts.xlsx)

![12種類のグラフ](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/charts.png)

### 条件付き書式

値、重複、上位/下位、平均、文字列、日付、カラースケール、データバー、アイコン、数式。[conditional.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/conditional.xlsx)

![条件付き書式](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/conditional.png)

数式では他のセルや別シートも参照できます。次の工程表は、バー、土日、祝日（別シートの一覧）をすべて条件付き書式で塗っています。[gantt.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/gantt.xlsx)

![条件付き書式の工程表](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/gantt.png)

### テーブル

「テーブルとして書式設定」の組み込みスタイル60種と独自スタイル。見出し行、集計行、縞模様（行・列）、最初と最後の列の強調に対応します。[tables.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/tables.xlsx)

![6種類のテーブル](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/tables.png)

### 図形、グループ、画像

四角形、角丸、楕円、三角形、ひし形、ブロック矢印、山形、フローチャートの主な記号、四角形の吹き出し、直線、矢印、テキストボックス。グループは入れ子、回転、反転、拡大縮小に対応します。画像はPNG、JPEG、GIFです。図形内の文字は、禁則処理も含めてExcelと同じ位置で折り返します。[shapes.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/shapes.xlsx)

![図形、グループ、画像](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/shapes.png)

### セル

数値と日付の表示形式、フォント、塗りつぶし、テーマ色、罫線（斜め線を含む）、配置、縦向きの文字（90°の回転、縦書き）、結合、折り返し、縮小して全体を表示、列幅と行の高さ、非表示の行と列、目盛線。[cells.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/cells.xlsx)

![セルの書式](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/cells.png)

### 日本語の帳票

日本語フォント、和暦、曜日、マイナスの▲、句読点の禁則処理。[japanese.xlsx](https://github.com/morimori00/xlsx2png/blob/main/docs/samples/japanese.xlsx)

![見積書](https://raw.githubusercontent.com/morimori00/xlsx2png/main/docs/samples/japanese.png)

## 制限

非対応: ウォーターフォールやツリーマップなど新しい種類のグラフ、等高線グラフ、EMF/WMF形式の画像、ピボットテーブルのスタイル、フィルターのボタン、90°以外の角度に回転したセルの文字（水平に描きます）、セル内の一部だけ変えた書式（1つの書式で描きます）、`.xls` / `.xlsb`、パスワード付きファイル。

- グラフ: 棒、折れ線、面、円、ドーナツ、散布図、バブル、レーダー、株価、複合（第2軸）。3-D は平面で、補助円グラフ付きの円は普通の円で描きます。誤差範囲、データテーブル、線形以外の近似曲線は描きません。項目軸が複数段のときは最も内側の段だけを表示します。
- 条件付き書式: 値、数式、文字列、日付、重複、上位/下位、平均、カラースケール、データバー、アイコン。数式はよく使う関数（`AND`、`COUNTIF`、`WEEKDAY`、`TODAY`、`VLOOKUP` など約110個）を計算します。`TODAY()` は変換した日の日付です。
- 描けないグラフと計算できない条件は飛ばし、`console.warn` に `xlsx2png: ...` と出します。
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

フォントが1つもないLinuxコンテナーでは文字が消えます。次のように入れてください。

```sh
apt-get install -y fonts-crosextra-carlito fonts-liberation fonts-noto-cjk
```

Linuxなどで正規のフォントファイルがある場合は、変換前に登録します。

```js
import { GlobalFonts } from '@napi-rs/canvas'
GlobalFonts.loadFontsFromDir('/path/to/fonts')
```

文字の輪郭のにじませ方（ClearTypeなど）は再現しないため、Windowsの画面とピクセル単位では一致しません。

開発: `npm install && npm test`
