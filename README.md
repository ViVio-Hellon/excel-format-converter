# excel-format-converter(作業標準書 書式変換)

旧書式の作業標準書(Excel)を新書式 **Z512-R01** の原紙へ転記する VBA(`modJisTransfer` ほか)を、
python-web-tools の基盤に載せた Web システムにしたものです。

## いまの状態(0.1.1)

- 転記の判定は VBA と同じ手順。**VBA 実出力4冊と値・書体・結合・転記ログが一致**(golden テスト)
- 画面(書式変換・設定)と、Excel を動かすブリッジ(`cscript → VBScript → Excel.Application`)まで実装
- **Excel ブリッジは Windows + Excel での確認がまだ**です(開発環境に Excel が無いため)。docs/06 の「まだ確かめていないこと」

## 文書

| ファイル | 内容 |
|---|---|
| [analysis/解析報告.html](analysis/解析報告.html) | VBA の解析・実データ照合・移植方針・判断事項(アーティファクト https://claude.ai/artifact/7yujGwQe3bKpnq8y7hRjAw と同じ) |
| [docs/05_起動と使い方.md](docs/05_起動と使い方.md) | 必要なもの・起動・画面ごとの VBA との対応・困ったとき |
| [docs/06_検証結果と意図した差異.md](docs/06_検証結果と意図した差異.md) | VBA との照合結果、承認済みの直し、まだ確かめていないこと |
| [docs/変更履歴.md](docs/変更履歴.md) | 変更履歴 |
| [FOUNDATION_ORIGIN.md](FOUNDATION_ORIGIN.md) | 基盤(python-web-tools / db-viewer)から複製・改変したもの |

## 前提(配布先 PC の制約)

- Python は標準ライブラリ + Flask + waitress のみ(python-web-tools と同じ)
- 旧書式 .xls の読み取りと原紙への書き込みは `cscript.exe → VBScript → Excel.Application`(Excel が要る)
- `analysis/` の解析用スクリプトは xlrd / openpyxl / olefile を使う。**解析専用で、配布物には含めない**

## 起動とテスト

```
Start.vbs                                      # 現場 PC(ブラウザが開く)
start.bat --check                              # 環境確認だけ
python3 -m unittest discover -s tests -t .     # 全テスト(Excel 不要)
```

## 構成

```
Start.vbs / start.bat / stop.bat / start_app.py / server.py …   起動・停止(基盤の複製)
app/                       Flask: routes(health, convert, settings, log) / templates / static
format_converter/
  tenki/                   転記エンジン(VBA modJisTransfer と1対1。Excel に触らない)
  excel_bridge/            bridge.vbs(ASCII のみ)と runner.py(cscript の起動・受け渡し)
  service.py               1冊の変換を通しで(読む → 判定 → 書く)
  presenters/              画面に渡す値(convert / settings / jobs_view / fs_browse / log_view)
templates_xlsx/            同梱の原紙(Z512-R01)
tests/                     golden(4冊)・単体・ブリッジの受け渡し・画面 API・起動ファイル
analysis/                  解析の材料(VBA ソース・旧書式・VBA 実出力・試算器・照合)
```
