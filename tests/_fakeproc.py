"""試験用: cscript の代わりの `subprocess.Popen`(標準出力・終了コード・止まらない処理を真似る)。"""
from __future__ import annotations

import io
import subprocess
from typing import Callable, Optional


class FakeProc:
    def __init__(self, returncode: int = 0, stdout: bytes = b"", stderr: bytes = b"", *,
                 hang: bool = False, on_wait: Optional[Callable[["FakeProc"], None]] = None) -> None:
        self.stdout = io.BytesIO(stdout)
        self.stderr = io.BytesIO(stderr)
        self._rc = returncode
        self.returncode: Optional[int] = None
        self.hang = hang                  # True: kill() されるまで終わらない
        self.killed = False
        self.on_wait = on_wait            # 待つたびに呼ぶ(途中で中断を押す、など)

    def wait(self, timeout: Optional[float] = None) -> int:
        if self.on_wait is not None:
            self.on_wait(self)
        if self.hang and not self.killed:
            raise subprocess.TimeoutExpired("cscript", timeout or 0)
        self.returncode = -9 if self.killed else self._rc
        return self.returncode

    def kill(self) -> None:
        self.killed = True


def popen_factory(calls: list, make: Callable[[list], FakeProc]):
    """`mock.patch.object(runner.subprocess, "Popen", side_effect=popen_factory(calls, make))`。"""
    def popen(cmd, **kw):
        calls.append((cmd, kw))
        return make(cmd)
    return popen
