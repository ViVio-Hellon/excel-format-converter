# 基盤の複製元

## 0.3.0(Rust)

| もの | 元 |
|---|---|
| `rs/src` の土台(起動・契約・ロック・自動終了・記録・長い処理)、`src-tauri/`、`tools/` | db-viewer 0.49.0 の Rust 版から複製し、DB とログインを外した |
| `docs/連携契約_v1.md` `contract/contract_check.ps1` | python-business-tools-launcher の写し(アプリIDの表に、このツールの 1 行だけ足した) |
| `contract/stdout_probe.ps1`、入口の bat・vbs、Actions の組み立て | all-lines-graph-analysis |
| 画面(`app/templates` `app/static`) | 0.2.4 のまま(`dirty.js` を足し、`health.js` が保存していない変更も知らせる) |

ここから下は、Python 版(0.2.4 まで)の記録です。書いてあるファイルはブランチ `before-rust` にあります。

起動・停止・待機画面・自動終了・長い処理・記録・画面の外枠は、python-web-tools(梱包資材総合ツール)の基盤です。
同じ基盤を1モード・業務 DB 付きに改変済みの db-viewer から複製し、業務 DB とログインを外しました。

| 項目 | 値 |
|---|---|
| 基盤 | https://github.com/ViVio-Hellon/python-web-tools(VER3.6.0 `4c0f010` を調査) |
| 直接の複製元 | https://github.com/ViVio-Hellon/db-viewer(0.4.0 `3776d34`。python-web-tools `d478462` VER3.5.8 からの複製) |
| 複製日 | 2026-10-02 |

## そのまま複製したもの(名前の置換のみ: `dbviewer` → `format_converter`、`DBVIEWER_` → `FORMAT_CONVERTER_`)

- `Start.vbs` `start.bat` `stop.bat`(CP932 / CRLF。表示名とローカル領域の名前だけ差し替え)
- `launch_guard.py` `server.py` `boot_server.py` `process_manager.py` `requirements.txt`
- `format_converter/{app_config,logging_utils,idle_exit,jobs,user_settings,boot_screen,modes,trace}.py`
- `format_converter/presenters/{fs_browse,log_view}.py`
- `app/routes/{health,pending,log}.py`、`app/templates/{base,pending}.html`
- `app/static/css/*.css`、`app/static/js/{api,app,busy,errlog,health,jobs,nav,running,tabs,toast,unsaved}.js`、`views/log_tab.js`
- `vendor/xlsx_writer.py`、`vendor/xlsx_reader.py`(python-web-tools `vendor/accdb_converter/` から)
- `tests/{_isolation,_web,conftest,test_launch_files}.py`、`tests/__init__.py`

## 改変したもの

| ファイル | 変えたところ |
|---|---|
| `start_app.py` | 起動時の業務 DB の確認 → 道具の確認(cscript・Excel・原紙・出力フォルダ)をログに出す |
| `app/__init__.py` | 業務 DB の接続とログインを外した(VBA の作業標準転記にもログインは無い) |
| `app/shell.py` | レールを「書式変換」「設定」に。帯は原紙と出力先 |
| `app/static/js/app.js` | ログアウトを外した |
| `format_converter/app_config.py` | app_id・ローカル領域名・ポート 8753。ローカル領域に `output` を足した |
| `format_converter/presenters/fs_browse.py` | 出すファイルを Excel ブック(.xls/.xlsx/.xlsm)と、説明書の .html に |
| `app/templates/settings.html` `views/settings.js` | db-viewer の骨格・状態の並べ方・参照ダイアログ・記録タブを使い、面を「いまの状態/ファイルと既定/記録/この端末」に |
| `format_converter/presenters/jobs_view.py` | db-viewer `presenters/settings.py` の長い処理の部分だけを移した |

## 新しく書いたもの

- `format_converter/tenki/` … VBA `modJisTransfer` の判定・検索・配置(Excel に触らない)
- `format_converter/excel_bridge/` … cscript → VBScript → Excel.Application(db-viewer の Access ブリッジと同じ流儀)
- `format_converter/service.py` `presenters/{convert,settings}.py` `app/routes/{convert,settings}.py`
- `app/templates/convert.html` `app/static/js/views/convert.js`
- `tests/{test_golden,test_rules_units,test_bridge_service,test_web,sheet_replay}.py`、`tests/golden/`

## 採らなかったもの

- 業務 DB(sqlite3)・Access 取り込み・マスタ管理・ログイン … このツールは DB を持たない
- 画面ロック(最後のタブ勝ち)… 作業状態をプロセスに持たない
- db-viewer の一覧画面の部品(grid / sort_table / export_ui / helpers / toggles)
