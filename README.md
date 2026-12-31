# excel-format-converter(作業標準書 書式変換)

旧書式の作業標準書(Excel)を新書式 **Z512-R01** の原紙へ転記する VBA(`modJisTransfer` ほか)を、
Windows の 1 つの exe(Rust)にしたものです。Python は使いません。

- 転記の判定は VBA と同じ手順。**VBA 実出力4冊と値・書体・結合・転記ログが一致**
- 旧書式の読み取りと新書式への書き込みは `cscript.exe → VBScript → Excel.Application`(Excel が要る)
- 窓(Tauri)でもブラウザ(`--browser`)でも使える。固定ポートは使わない。ランチャーとの連携契約 v1 に対応

## 文書

| ファイル | 内容 |
|---|---|
| [docs/05_起動と使い方.md](docs/05_起動と使い方.md) | 必要なもの・起動・画面ごとの VBA との対応・困ったとき |
| [docs/06_検証結果と意図した差異.md](docs/06_検証結果と意図した差異.md) | VBA との照合結果、承認済みの直し、試験の一覧、まだ確かめていないこと |
| [docs/Rust移行台帳.md](docs/Rust移行台帳.md) | Python から移した機能・データ・決めたこと・実機待ち・戻し方 |
| [docs/連携契約_v1.md](docs/連携契約_v1.md) | ランチャーとの約束(原本は python-business-tools-launcher) |
| [docs/変更履歴.md](docs/変更履歴.md) | 変更履歴 |
| [analysis/解析報告.html](analysis/解析報告.html) | VBA の解析・実データ照合・移植方針・判断事項(アーティファクト https://claude.ai/artifact/7yujGwQe3bKpnq8y7hRjAw と同じ) |
| [FOUNDATION_ORIGIN.md](FOUNDATION_ORIGIN.md) | 基盤(python-web-tools / db-viewer)から複製・改変したもの |

## 作る・試す

```
cd src-tauri && cargo build --release                                        # exe
node tools/make_exe_dist.mjs --out <フォルダ> --zip                          # 配る形(exe・入口・原紙・bridge.vbs)
cd rs && cargo test                                                          # 業務の処理・契約(Excel 不要)
cd tools && npm install && npm test                                          # 入口と配布物
node tests/e2e/e2e.mjs --exe rs/target/debug/format_converter                # 画面の通し試験
```

GitHub の Actions(`windows`)が同じ試験と、Python の無い状態での起動を確かめ、配る形を成果物 `ExcelFormatConverter-windows` に残します。

## 構成

```
Start.vbs / start.bat / stop.bat / launcher_*.bat   入口(exe を呼ぶだけ)
app/templates, app/static                           画面(exe に埋め込む)
excel_bridge/bridge.vbs                             Excel を動かす VBScript(ASCII のみ)
templates_xlsx/                                     同梱の原紙(Z512-R01)
config/app.json                                     名前・版
rs/                                                 本体(Rust)。src/tenki が転記エンジン(VBA modJisTransfer と1対1)
src-tauri/                                          exe(窓)
contract/                                           連携契約の確認スクリプト
tests/                                              golden(4冊)・画面の通し試験・Excel の代役
tools/                                              配布物づくりと試験の道具(Node)
analysis/                                           解析の材料(VBA ソース・旧書式・VBA 実出力)
```
