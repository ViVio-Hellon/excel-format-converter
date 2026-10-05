"""ほかのプログラム(cscript・Excel・エクスプローラー)に渡すパスを、実際の場所に直す。

Microsoft Store 版の Python は、AppData への書き込みを自分専用の場所へ振り替える:

    C:\\Users\\<人>\\AppData\\Local\\ExcelFormatConverter\\work\\read_xxx
      → C:\\Users\\<人>\\AppData\\Local\\Packages\\PythonSoftwareFoundation.Python.3.x_qbz5n2kfra8p0
          \\LocalCache\\Local\\ExcelFormatConverter\\work\\read_xxx

Python からは元の場所に見えるが、cscript や Excel からは振り替え先にしか無い。元のパスを渡すと
「パスが見つかりません」(VBScript エラー 76)になる(0.1.3 まで、作業フォルダに書く読み取りが失敗していた)。
`os.path.realpath()` は振り替え先を返す(Python の説明書「The Microsoft Store package」)。
Store 版でない Python では、ふつうのパスはそのまま返る。
"""
from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Union

_LONG_PREFIX = "\\\\?\\"


def real_path(path: Union[str, Path]) -> str:
    """ほかのプログラムに渡す実際の場所。まだ無いファイルは、親フォルダを直して名前をつなぐ。"""
    p = Path(path)
    try:
        if p.exists():
            real = os.path.realpath(p)
        else:
            real = os.path.join(os.path.realpath(p.parent), p.name)
    except (OSError, ValueError):
        return str(p)
    # \\?\ 付きのまま返ってきたら(長すぎるパスなど)、Excel が読めないので元のパスを使う
    if real.startswith(_LONG_PREFIX) and not str(p).startswith(_LONG_PREFIX):
        return str(p)
    return real


def store_python() -> bool:
    """Microsoft Store 版の Python で動いているか。"""
    exe = sys.executable or ""
    return "\\WindowsApps\\" in exe or "PythonSoftwareFoundation.Python" in exe


def redirected(path: Union[str, Path]) -> str:
    """振り替えられていれば実際の場所、されていなければ ""(画面と記録に出す用)。"""
    real = real_path(path)
    return real if os.path.normcase(real) != os.path.normcase(str(Path(path))) else ""
