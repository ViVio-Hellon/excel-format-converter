"""画面とAPIの試験で毎回使う土台

【なぜまとめるか】
`test_web_*.py` は6つあり、どれも同じ3つを組んでいた。

    1. 手元のDBを `:memory:` で作ってスキーマを当てる
    2. その接続を掴ませるため `routes.get_db` を差し替える
    3. `create_app()` して `test_client()` を取る

2つ目が厄介で、**元に戻し忘れると次の試験が閉じた接続を掴む**。
症状は「別のファイルの試験だけが落ちる」なので、原因に辿り着くまでが遠い。
戻す約束をここ1か所に閉じ込めて、呼ぶ側が忘れられないようにする。

**判断は何もしません。** 組み立ての手順を短く書けるようにするだけです。
"""
from __future__ import annotations

import unittest
from typing import Any, Optional

# 試験用の起動トークン。**本物と同じ経路を通す**ために必ず付ける
TOKEN = "test-token-abc123"


def make_client(mode: str = "main", *, port: int = 8753, ready: bool = True):
    """トークン付きで叩ける `test_client`。"""
    from app import create_app

    app = create_app(mode, token=TOKEN, port=port)
    app.config["TESTING"] = True
    if ready:
        app.config["READY"] = True
    return app.test_client()


def auth() -> dict[str, str]:
    """トークンを載せるヘッダ。"""
    return {"X-Tool-Token": TOKEN}
