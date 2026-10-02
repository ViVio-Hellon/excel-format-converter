# excel-format-converter

旧書式の作業標準書(Excel)を新書式 **Z512-R01** の原紙へ転記する VBA(`modJisTransfer` ほか)を、
python-web-tools の基盤に載せた Web システムとして移植するためのリポジトリです。

## いまの状態

**解析と移植方針まで。実装はまだ入っていません(ご確認待ち)。**

- VBA の構造・業務フロー・判定ロジック・不明点・移植方針: [analysis/解析報告.html](analysis/解析報告.html)
  (同じ内容のアーティファクト: https://claude.ai/artifact/7yujGwQe3bKpnq8y7hRjAw)
- VBA の手順をなぞった Python の試算が、VBA 実出力4冊と **値・書体・結合・転記ログのすべてで一致** することを確認済み
  (`analysis/compare.py`)

## 前提(配布先 PC の制約)

- Python は標準ライブラリ + Flask + waitress のみ(python-web-tools と同じ)
- 旧書式 .xls の読み取りと原紙への書き込みは `cscript.exe → VBScript → Excel.Application` で行う
- `analysis/` の解析用スクリプトは xlrd / openpyxl / olefile を使う。**解析専用で、配布物には含めない**
