# Formulon

[![CI](https://img.shields.io/github/actions/workflow/status/libraz/formulon/develop-ci.yml?branch=develop&label=CI)](https://github.com/libraz/formulon/actions/workflows/develop-ci.yml)
[![npm](https://img.shields.io/npm/v/@libraz/formulon)](https://www.npmjs.com/package/@libraz/formulon)
[![PyPI](https://img.shields.io/pypi/v/formulon)](https://pypi.org/project/formulon/)
[![codecov](https://codecov.io/gh/libraz/formulon/branch/main/graph/badge.svg)](https://codecov.io/gh/libraz/formulon)
[![License](https://img.shields.io/badge/license-Apache--2.0-blue)](https://github.com/libraz/formulon/blob/main/LICENSE)
[![C++17](https://img.shields.io/badge/C%2B%2B-17-blue?logo=c%2B%2B)](https://en.cppreference.com/w/cpp/17)
[![Platform](https://img.shields.io/badge/platform-Linux%20%7C%20macOS%20%7C%20WebAssembly-lightgrey)](https://github.com/libraz/formulon)
[![Docs](https://img.shields.io/badge/docs-formulon.libraz.net-2563eb)](https://formulon.libraz.net)

**Formulon は、Excel なしで Excel のワークブックと数式を再計算するエンジンです。結果は実際の Excel 365 と照合しています。**
Excel のインストールも Windows も COM 操作も要りません。1 つの C++17 コアを、ブラウザと Node 向けの WebAssembly、Python パッケージ、ネイティブ CLI として配布しているので、どこで動かしても同じワークブックは同じ値になります。

**こんなときに使えます:**

- **サーバーでワークブックを再計算する** — バッチ処理、CI、データパイプラインで `.xlsx` / `.xlsb` を読み込み、入力を変えて、再計算した値で保存できます。
- **ブラウザで表計算ロジックを動かす** — 数式もワークブック全体もクライアント側で評価するので、アップロードされたファイルが利用者のマシンの外に出ません。
- **計算モデルは Excel のまま使う** — チームが保守している既存のワークブックを Node や Python から呼び出せます。数式を別の言語で書き直す必要はありません。
- **ロケールごとに Excel と同じ答えを得る** — 日本語のバイト数計算、ドイツ語の小数点カンマ、ローカライズされた `TRUE` / `FALSE` は、選んだ Excel プロファイルに従います。
- **AI エージェントに表計算の道具を渡す** — [formulon-mcp](https://github.com/libraz/formulon-mcp) がエンジンを MCP 経由で提供します。

Excel との既知の差分は [`tests/divergence.yaml`](https://github.com/libraz/formulon/blob/main/tests/divergence.yaml) にケースごとに記録し、それぞれに理由と最後に確認した Excel ビルドを添えています。

📖 **[ドキュメント](https://formulon.libraz.net/ja/)** &nbsp;·&nbsp; **[はじめに](https://formulon.libraz.net/ja/start/)** &nbsp;·&nbsp; **[ロケールプロファイル](https://formulon.libraz.net/ja/compatibility/locale-profiles)** &nbsp;·&nbsp; **[数式カバレッジ](https://formulon.libraz.net/ja/compatibility/formula-coverage)** &nbsp;·&nbsp; **[API](https://formulon.libraz.net/ja/api/)**

## 主な機能

- **数式エンジン** — Excel 関数名 539 件を認識し、524 件をローカルで実装しています。動的配列、`LET` / `LAMBDA`、`REGEX*` にも対応します。残りはクラウドや COM のサービスを呼ぶ関数で、決まったエラーを返します。プログラム側で登録した関数も数式から呼び出せ、同期・非同期・ストリーミングのいずれかで結果を返せます。[カバレッジ](https://formulon.libraz.net/ja/compatibility/formula-coverage)
- **ワークブック入出力** — `.xlsx` と `.xlsb` を読み込み、再計算し、書き出します。スタイル、条件付き書式、テーブル、ピボットテーブル（更新とグループ化）、グラフ、グラフシート、セル内画像、テーマの適用と保存、印刷レイアウトも扱い、`.xlsb` でも画像、グラフ、ピボットテーブルを保持します。読み込んだワークブックは、Excel と同じ条件でキャッシュ値を保ち、`recalcFull()` はすべてを再計算します。保存先の形式で保存できないもののうち一部は、含まれていると保存が何も書かずに `IoFeatureNotWritable` で失敗します。`.xlsb` のレコードで表せないピボットテーブルなど、そのほかは省いて保存し、`saveWithDiagnostics` がその数を返します。[ファイル形式](https://formulon.libraz.net/ja/compatibility/file-format-support)
- **ロケールプロファイル** — 14 ロケール × Mac / Windows ホストの、28 種類の Excel 挙動プロファイルを選べます。[ロケールプロファイル](https://formulon.libraz.net/ja/compatibility/locale-profiles)
- **Excel oracle** — 数式の結果は、14 ロケールの Mac Excel 365 から取得したゴールデンデータとビット単位で照合しています。ピボットと印刷レイアウトは Windows Excel 365 と照合しています。[Oracle テスト](https://formulon.libraz.net/ja/compatibility/oracle-testing)
- **サイズ上限つきの WASM** — 非圧縮 6 MiB、Brotli 1920 KiB を超えると CI が失敗します。[サイズ予算](https://formulon.libraz.net/ja/development/size-budgets)

## インストール

```bash
npm install @libraz/formulon   # ブラウザと Node 22+
pip install formulon            # Python 3.10+
```

`darwin-arm64`、`linux-x64`、`linux-arm64` 向けの CLI バイナリは [GitHub Releases](https://github.com/libraz/formulon/releases) にあります。リリース間の変更は [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md) にあります。1.0 までは、マイナーリリースで API が壊れることがあり、パッチリリースでは壊れません。

## クイックスタート

```js run
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
console.log(formulon.evaluateFormula('=SUM(1,2,3)')); // 6
```

```python run
import formulon

print(formulon.evaluate_formula("=SUM(1,2,3)"))  # 6.0
```

Python は数値を `float` で返します。Excel の数値はすべて double だからです。

```js run
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.setValue('A1', 0.256);
  ws.updateCellFormat('A1', { numberFormat: '0.0%', font: { bold: true } });
  console.log(ws.getDisplayText('A1').text); // 25.6%
} finally {
  wb.dispose();
}
```

```python run
import formulon

with formulon.Workbook.create_default() as wb:
    ws = wb.sheet(0)
    ws["A1"] = 0.256
    ws.update_cell_format("A1", number_format="0.0%", font={"bold": True})
    print(ws.get_display_text("A1").text)  # 25.6%
```

```bash
formulon eval '=SUM(1,2,3)'
formulon recalc input.xlsx -o output.xlsx
```

失敗時は、JavaScript では `FormulonError` が投げられ、Python では `FormulonError` のサブクラスが送出されます。JavaScript の `setValue`、Python の `set_value` や `ws[...] =` に `=` で始まる文字列を渡すと、セルの表示形式が文字列 (`@`) でない限り、数式として入力されます。信頼できない文字列は、常にテキストとして保存する `setText` / `set_text` で入れてください。ワークブックの読み込み、編集、保存は [ワークブックを再計算する](https://formulon.libraz.net/ja/start/recalculate) で説明しています。

## Excel プロファイルの切り替え

新しいワークブックの既定は `win-365-en_US` で、これが既定の Excel プロファイルです。数式は常に英語の関数名と保存形式の区切り文字で書きます。Excel プロファイルが変えるのは、文字列の解釈と結果の表示です。`=LENB("日本")` は `mac-365-en_US` では `2`、`mac-365-ja_JP` では `4` になり、`=ISEVEN(2)` は `mac-365-de_DE` では `WAHR` と表示されます。ワークブックごとに切り替えて再計算します。

```js run
import createFormulon from '@libraz/formulon';

const formulon = await createFormulon();
const wb = formulon.Workbook.createDefault();
try {
  const ws = wb.sheet(0);
  ws.setFormula('A1', '=LENB("日本")');
  wb.setProfileId('mac-365-ja_JP'); // Python: set_profile_id
  wb.recalc(); // プロファイルを変えると数式が再計算の対象になる
  console.log(ws.getDisplayText('A1').text); // 4
} finally {
  wb.dispose();
}
```

プロファイル ID は `{mac,win}-365-{ja_JP,en_US,de_DE,fr_FR,zh_CN,ko_KR,th_TH,es_ES,es_MX,pt_BR,ru_RU,zh_TW,it_IT,nl_NL}` です。`mac-*` のすべてと `win-365-ja_JP` は Excel で測定したもので、それ以外の `win-*` は Mac での測定値からの推定です。`win-*` は表示スケール 100% の Windows を表し、行の高さと列幅はこのスケールでの値になります。プロファイルはファイルに保存されないため、読み込み後に設定し直してください。`formulon.Workbook.createForProfile(id)` を使うと、新しいブックのフォント、スタイル名、シート名も Excel がそのロケールで使うものになります。詳しくは [ロケールプロファイル](https://formulon.libraz.net/ja/compatibility/locale-profiles) と [テキストの比較と並べ替え](https://formulon.libraz.net/ja/compatibility/text-collation) を参照してください。

## 対象外

VBA の実行、旧形式の `.xls`、グラフの描画、Power Query / DAX、外部データへのライブ接続、表計算 UI は、恒久的に対象外です。詳しくは [対象外の機能](https://formulon.libraz.net/ja/compatibility/non-goals) を参照してください。

## コントリビュート

小さな変更や未完成の変更も歓迎します。レビュー、仕上げ、マージはメンテナーが行います。いちばん役立つのは、コードを書かずに提供できる、お使いのロケールの Excel oracle データです。特に Windows Excel 365 のデータを歓迎します。`make oracle-contribute` が Excel を操作してゴールデンデータを取得します。[CONTRIBUTING.md](https://github.com/libraz/formulon/blob/main/CONTRIBUTING.md) と [Oracle データの提供](https://formulon.libraz.net/ja/development/oracle-contribution) を参照してください。

## ライセンス

[Apache License 2.0](LICENSE)。[NOTICE](NOTICE) も参照してください。

## 関連プロジェクト

- [formulon-cell](https://formulon.libraz.net/ja/cell/) — `@libraz/formulon` を使った、ブラウザ・React・Vue 向けの Excel ライクな表計算コンポーネント ([リポジトリ](https://github.com/libraz/formulon-cell))
- [formulon-mcp](https://formulon.libraz.net/ja/mcp/) — AI エージェントにワークブック操作ツールを提供する MCP サーバー ([リポジトリ](https://github.com/libraz/formulon-mcp))

Formulon の開発に使っている自作ツールは [開発に使っている自作ツール](https://formulon.libraz.net/ja/development/#development-tools) にまとめています。
