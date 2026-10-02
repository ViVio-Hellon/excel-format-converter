"""bridge.vbs が VBScript として最後まで読めるか(Wine が入っている開発環境だけ)。

VBScript はファイル全体を読み込んでから動くので、構文の誤りがあると1行も動かない。
`Option Explicit` の直後に「読めた」の1行を差し込み、それが出れば全体が読めている。
Excel は無いので、Excel を動かす部分の中身はここでは確かめられない(Windows で確かめる)。
"""
from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

VBS = Path(__file__).resolve().parent.parent / "format_converter" / "excel_bridge" / "bridge.vbs"


@unittest.skipUnless(shutil.which("wine"), "Wine が無い(Windows では実物の cscript で確かめる)")
class BridgeVbsParseTest(unittest.TestCase):
    def test_whole_file_parses(self):
        src = VBS.read_bytes().decode("ascii")
        self.assertIn("Option Explicit\r\n", src)
        probe = src.replace("Option Explicit\r\n", 'Option Explicit\r\nWScript.Echo "PARSED-OK"\r\nWScript.Quit 0\r\n', 1)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "probe.vbs"
            path.write_bytes(probe.encode("ascii"))
            # cscript は "/" で始まる引数をオプションと読むので、作業フォルダから相対で渡す
            env = dict(os.environ, WINEDEBUG="-all", WINEPREFIX=os.environ.get("WINEPREFIX", str(Path(tmp) / "wine")))
            # Wine 自体の立ち上がりで落ちることがあるので、例外のときだけ1回やり直す
            # (構文の誤りは2回とも「読めた」が出ないので、やり直しでは隠れない)
            for attempt in (1, 2):
                try:
                    out = subprocess.run(["wine", "cscript", "//nologo", path.name], capture_output=True,
                                         timeout=300, cwd=tmp, env=env)
                    break
                except (OSError, subprocess.SubprocessError):
                    if attempt == 2:
                        raise
        self.assertIn(b"PARSED-OK", out.stdout, out.stderr.decode("utf-8", "replace")[-500:])


if __name__ == "__main__":
    unittest.main()
