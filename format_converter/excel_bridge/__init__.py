"""Excel を動かす部分(cscript → VBScript → Excel.Application)。

ラインPCの Python には追加ライブラリを入れられないので、db-viewer の Access ブリッジと
同じ流儀で、Windows に入っている cscript.exe から bridge.vbs を起こし、
UTF-16 の TSV で受け渡す。
"""
