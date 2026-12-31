# Rust 移行台帳 — excel-format-converter(作業標準書 書式変換)

Python(Flask)0.2.4 を Rust の EXE 1 つに置き換えた記録です。移す前の姿はブランチ `before-rust`(`35cd427`)に残しています。
守ったこと: 機能・計算・判定・画面・帳票・保存先・データの形は変えない。既存のデータは消さない。
Python の側の誤りと思うものも、いまの動きに合わせて下の「気づいたこと」に書く。

## 1. 形

| 項目 | 前(Python 0.2.4) | 後(Rust 0.3.0) |
|---|---|---|
| 動くもの | `pythonw start_app.py` + Flask + waitress | `ExcelFormatConverter.exe` 1 つ |
| 画面 | ブラウザ | 引数なし = 窓(Tauri / WebView2。待ち受けなし)、`--browser` = ブラウザ版(Axum、127.0.0.1 のポート 0) |
| ポート | 8753〜8756 | 固定ポートなし |
| HTML・CSS・JS | `app/templates` `app/static` | 同じファイルを EXE に埋め込む |
| Excel | cscript → `bridge.vbs` → Excel.Application | 同じ(`excel_bridge/bridge.vbs`。中身は変えていない) |
| 起動・通知・状態・停止 | 独自 | 連携契約 v1([写し](連携契約_v1.md)。app_id `nlm.excel-format-converter`) |

## 2. 機能の一覧と確かめ方

「見本」= Python 0.2.4 の答えを固めたもの(`rs/tests/samples`)。「VBA」= VBA の実出力(`tests/golden`)。

| 機能 | Python | Rust | 確かめ方 |
|---|---|---|---|
| 転記の判定(見出し探し・ページ・明細・AB 分担・和暦・ログ) | `format_converter/tenki/*` | `rs/src/tenki/*` | VBA 4 冊(値・書体・結合・印刷範囲・改ページ・転記ログ)、試算 3 冊、見本(実物+乱数で作ったブック) |
| Excel とのやり取り | `excel_bridge/runner.py` | `rs/src/bridge.rs` | 見本、本物の cscript で `bridge.vbs` を最初から最後まで(`rs/tests/bridge_vbs.rs`)、止まらない cscript の停止 |
| 1 冊の変換・出力名・時間の CSV | `service.py` `timing.py` | `service.rs` `timing.rs` | 見本(応答・残ったファイル) |
| 書式変換の画面(参照・落とす・中断・開く・削除・説明書) | `routes/convert.py` `presenters/convert.py` | `convert.rs` `fs_browse.rs` | 見本 92 要求、画面の通し試験 |
| 設定の画面(原紙・出力先・説明書・行間・記録) | `routes/settings.py` `presenters/settings.py` | `settings.rs` `user_settings.rs` | 同上 |
| 記録(jsonl・詳しいログ・絞り込み・なぜなぜ) | `trace.py` `logging_utils.py` `presenters/log_view.py` | `trace.rs` `logging.rs` `log_view.rs` | 見本、`rs/tests/records.rs`(置き場所・名前・前の記録・片付け) |
| 長い処理・中断 | `jobs.py` | `jobs.rs` | 見本、画面の通し試験 |
| 合言葉・他サイトの断り | `app/__init__.py` | `web.rs` | 見本 |
| 二重起動・残ったロック | `launch_guard.py` `process_manager.py` | `launch_guard.rs` `control.rs` | 契約の確認、`rs/tests/contract.rs` |
| 自動終了 | `idle_exit.py` | `idle.rs` | 単体の試験(スリープ・裏・閉じた・処理中) |
| 原紙(.xlsx)のラベル確かめ | `vendor/xlsx_reader.py` | `template_xlsx.rs` | 見本 |
| 環境の確認 `start.bat --check` | `start_app.py --check` | `app_main.rs` | `contract/stdout_probe.ps1` |

## 3. データ(場所も形も同じ)

`%LOCALAPPDATA%\ExcelFormatConverter\` の下。DB は持たない。

| もの | 中身 |
|---|---|
| `data\user_config.json` | `template_path` `output_dir` `source_dir` `manual_path` `step_row_pitch` `log_keep_days` `log_dir`(知らない項目も残す) |
| `output\転記結果_<旧ブック名>_<日時>.xlsx` | 出力(既定の場所。設定で変えられる) |
| `work\last_result.json` | 前回の結果 |
| `cache\jobs.json` | 処理の一覧 |
| `logs\formatconverter\` | 記録・詳しいログ・転記時間 |
| `runtime\` | 前の版は `main.lock`。新しい版は `app.lock` と `app_owner.json` |

- 前の版が本当に残したデータ(`rs/tests/samples/old_0_2_4`)を置いて起こし、設定・出力・前回の結果・処理の一覧が出ることを確かめている。
- **Microsoft Store 版の Python**: `%LOCALAPPDATA%` への書き込みが専用の場所へ振り替わっていた。最初の起動で 1 回だけ、
  **無いファイルだけ**写す(元は残す。上書きしない)。写したら `data\store_migrated.txt` を置き、2 度しない。
- **localStorage は使っていない**。画面が持つのは sessionStorage(閉じれば消えてよい表示の状態)だけなので、移すものは無い。

## 4. 外とのつながり

| 相手 | つながり方 |
|---|---|
| Excel | cscript → VBScript → Excel.Application。読むブックは書き換えない |
| 説明書(共有フォルダの html) | 開くだけ |
| 記録の共有フォルダ(設定したときだけ) | `formatconverter\` の下に、PC 名の入ったファイルを書く |
| ランチャー | 連携契約 v1 |

## 5. 決めたこと(理由)

| 決めたこと | 理由 |
|---|---|
| 対象の行は `excel-format-converter` | 作業中の db-viewer は表に無い |
| 配る EXE の名前は `ExcelFormatConverter.exe` だけ | ローカル領域の名前と同じ。bat から呼ぶ名前を英数字にすると文字コードの心配が無い |
| `config/app.json` の `server`(ポート)を消した | 固定ポートを使わない |
| 前の版(Python)が動いている間は開かない。`--stop` は前の版も止める | 同じ設定・前回の結果を 2 つが同時に書かないため |
| 自動終了は表 3 分・裏 12 時間・閉じた 8 秒 | 契約 v1 の値。前は表 90 秒だった |
| 保存していない設定があるときは `--stop` が 3 を返す | 契約 v1。`dirty.js` を足し、見えている値が最後に保存した値と違うときだけ数える |
| 出力・記録はすべて決めた保存先に直接書く | 画面からのダウンロードは前から無い |
| × の確かめの窓は `rfd` を直接使う(tauri-plugin-dialog を使わない) | あの部品は画面の `confirm()` を「必ず真」の別物に差し替える。窓で「削除しますか?」「中断しますか?」を「やめる」にしても進んでしまった。窓の通し試験(C15・C18)で見つけて直した |
| 解析用の Python(`analysis/*.py`)も外した | 最終成果物に Python を残さない。結果は `tests/golden` にあり、道具は `before-rust` にある |

## 6. Python と違うところ(見た目や記録だけ)

- 設定「いまの状態」の 1 行目「Python」が「このアプリ」(Rust)になった
- 記録 `app.start` の `data` は、Python の版の代わりに `runtime`・`ui`(窓/ブラウザ)・`launcher` を持つ
- エラーの記録の `tb`(Python のたどり)は空
- 行き先の無い 302・使えない方法の 405 の本文(画面には出ない HTML)が違う
- 壊れた `jobs.json` があっても起動できる(前は起動に失敗した)
- 大きすぎる・壊れた送信は、理由の付いた 400 になる

## 7. 気づいたこと(いまの動きのまま残した)

- `settings.html` の「ファイルと既定を直す」のボタンは、最初の HTML では `section.action[0]` が取れず出ない。
  すぐ後に JS が描き直して出る。使う人から見た結果は同じなので、そのまま残した。
- VBA のまま残したもの(R1〜R6)と、承認済みの直し(D2・D5・D6)は [06](06_検証結果と意図した差異.md) のとおり。

## 8. 実機待ち

GitHub の Windows には Excel が無く、代役(VBScript で書いた偽の Excel)で確かめています。次は実機でしか確かめられません。

| 確かめること | 見るところ |
|---|---|
| 本物の Excel で 4 冊を転記 | 0.2.4 の出力と同じか(値・書体・印刷範囲) |
| 写真・図の複製 | 数・位置・転記ログ |
| 転記の途中で中断 | Excel がタスクマネージャーに残らない |
| 「Excel で開く」「出力フォルダを開く」「説明書」 | 前に出て開く |
| 窓が開くこと(WebView2) | ラインPC に WebView2 が入っているか。無ければ `Start.vbs`(ブラウザ版)を使う |
| 0.2.4 を使っていた PC(Store 版の Python を含む)での引き継ぎ | 設定・転記済みの一覧・前回の結果 |
| 共有フォルダに置いた EXE の起動 | セキュリティの警告・ウイルス対策 |
| ランチャーからの起動・停止 | ランチャーへの登録は利用者が行う |

## 9. 戻し方

前の版のフォルダ(または `before-rust`)をそのまま使えます。データの形は同じで、新しい版が書いた設定・記録・前回の結果も読めます。
Store 版の Python で動かしていた PC だけは、戻すと振り替え先の古い設定に戻ります(消してはいません)。
