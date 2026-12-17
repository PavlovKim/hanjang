# 한장 Hanjang

[![GitHub Sponsors](https://img.shields.io/badge/Sponsor-%E2%9D%A4-db61a2?logo=githubsponsors&logoColor=white)](https://github.com/sponsors/PavlovKim) [![Ko-fi](https://img.shields.io/badge/Ko--fi-Support-ff5e5b?logo=ko-fi&logoColor=white)](https://ko-fi.com/pavlovkim) [![Release](https://img.shields.io/github/v/release/PavlovKim/hanjang)](https://github.com/PavlovKim/hanjang/releases/latest) [![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

[English](README.md) | [한국어](README.ko.md) | **日本語** | [简体中文](README.zh-CN.md)

**VS Code の中で、ハングル文書(HWP・HWPX)・Word・Excel・PowerPoint・PDF をオフラインのまま、元のレイアウトどおりに表示・編集できます。**

한장(ハンジャン、韓国語で「一枚」)は、**HWP/HWPX**、**DOCX**、**XLSX/XLS/CSV**、**PPTX**、**PDF**、**Markdown** を VS Code の中でそのまま開きます。リモート環境(Remote-SSH・WSL・Codespaces)でも使えます。クラウドサービスは使わず、ファイルを外部に送信しません。すべてのライブラリが拡張機能の中で動きます。

| エディション | できること |
|---|---|
| **한장 에디터 / Hanjang Editor** (`hanjang-editor`) | 表示 + 編集 + `Ctrl+S` で元の形式に保存 + 新規文書の作成 + AI 連携 |
| **한장 뷰어 / Hanjang Viewer** (`hanjang-viewer`) | 閲覧専用(文書は変更されません)。見るだけのとき向け |

どちらか一方だけをインストールしてください。両方入れると、ファイルを開くたびに VS Code がどちらで開くか確認します。

## 機能

| 形式 | エディターでできること |
|---|---|
| **hwp · hwpx** | 文字・段落の書式、表(セルの結合・分割)、画像・図形、グラフ、ヘッダー・フッター・脚注、段組み、用紙設定、メモ、スペルチェック、上・横のルーラー(ドラッグで余白を変更) |
| **docx** | 文字・段落の書式、表、画像(トリミング・明るさ)、図形(回転・反転・色)、テキストボックス、グラフ、数式、ヘッダー・フッター、脚注・文末脚注、目次、コメント、変更履歴、スペルチェック、ルーラー |
| **xlsx · xls · csv** | 数式(Enter で計算、関数ウィザード)、書式、フィルター、ピボットテーブル、ウィンドウ分割、画像・図形・グラフ、10 万行でも高速、CSV は文字コード(CP949 など)と区切り文字を保持 |
| **pptx** | スライド編集、図形・テキストボックス・画像・表・グラフ、埋め込み Excel・Word オブジェクトの編集、ノート、画面切り替え・アニメーション、スライドショー、スペルチェック |
| **pdf** | 表示、注釈(ハイライト・テキストボックス・ペン・画像・署名) |
| **md** | プレビューの見た目のまま編集、Mermaid 図 |

- 全形式共通: 検索と置換、拡大・縮小、PDF への書き出し(印刷用)
- アクティビティバー: 新規文書・最近の文書・このフォルダーの文書・AI 連携
- **AI で作成**(エディターのみ): 文書内で右クリック、または `Ctrl+Shift+A`。Claude・Gemini・ChatGPT・Grok などを選べます。サブスクリプションのアカウントは各社公式の CLI(Claude Code・Gemini CLI・Codex)を呼び出して使い、ログイントークンを読み取ることはありません。ボタンを押したときだけ送信します。
- 画面の表示言語は韓国語です。
- **ダークモード**: VS Code のテーマに合わせて自動で暗くなります(テーマの色をそのまま使用)。ツールバーの「ダークテーマ / ホワイトテーマ」ボタンで文書も切り替えられ(PowerPoint は色・デザインそのままで明るさだけ下げます)、画像は元の色のまま。保存・印刷・PDF は常に白です。設定 `hanjang.theme`(auto・light・dark)・`hanjang.darkPaper`
- **その他の形式**: 旧形式 `.doc`・`.ppt` と OpenDocument `.odt`・`.odp` は開くときに docx・pptx に変換して編集でき、保存すると元のファイルはそのまま新しい形式で別に保存します。`.ods` はその場で保存。ハングル テンプレート `.hwt`、マクロ・テンプレート・スライドショー(`.docm` `.dotx` `.xltx` `.xltm` `.pptm` `.potx` `.ppsx` など)は元の形式のまま保存(マクロ保持)、`.tsv` にも対応

## インストール

- VS Code Marketplace / Open VSX で「한장」または `hanjang` を検索 *(公開準備中)*
- または [Releases](https://github.com/PavlovKim/hanjang/releases) から `.vsix` をダウンロードし、`拡張機能 → … → VSIX からのインストール`

## 制限事項

- 実際の Microsoft Office・Hancom Office で開き直す確認は順次増やしています。現時点では LibreOffice と OOXML スキーマ検証で確認しています。重要な文書はまずコピーで試してください。
- 旧形式の PowerPoint(.ppt)は開けません(.pptx で保存してから開いてください)。
- 非常に複雑な内容(特殊なオブジェクト、マクロの実行など)は、そのまま保持されるだけか、一部が失われることがあります。

## ビルド

```bash
cd build && npm ci && node build-docx.mjs   # docx エディターをバンドル
cd .. && ./pack.sh                          # dist/hanjang-editor-*.vsix · dist/hanjang-viewer-*.vsix
```

- HWP エンジン(rhwp)を再ビルドする場合は `build/rhwp-src/build-wasm.sh` を参照してください(Rust と wasm-bindgen が必要)。ビルド済みのものは `ext/media/lib/rhwp/` に入っています。
- テスト(`test/*.test.mjs`)には Playwright とサンプル文書(`test/samples/`、リポジトリには含まれません)が必要です。

## ライセンス・開発元

- コード: [MIT](LICENSE)。同梱のオープンソース: [THIRD_PARTY.md](THIRD_PARTY.md)
- 最初の開発元: FraxGen Inc.。AI 作曲・楽譜サービス [INGKM](https://ingkm.com) を作っています。
- 本製品は Hancom の HWP 文書ファイル形式の公開資料を参考に開発しました。「한글(Hangul)」は Hancom Inc. の商標、Word・Excel・PowerPoint は Microsoft の商標です。한장 はこれらの企業とは関係のない独立したプロジェクトです。

## スポンサー

한장 が役に立ったら、支援をお願いします。保守と対応形式の追加に使います。

- [**Ko-fi**](https://ko-fi.com/pavlovkim) — カード・PayPal、登録不要
- [**GitHub Sponsors**](https://github.com/sponsors/PavlovKim) — 一回または毎月
- **KakaoPay · Toss**（韓国）— スマホで QR を読み取り

  **KakaoPay**<br>
  <a href="https://qr.kakaopay.com/281006011167695172004204"><img src=".github/kakaopay-qr.png" width="180" alt="KakaoPay QR"></a>

  **Toss**<br>
  <img src=".github/toss-qr.png" width="180" alt="Toss QR">
