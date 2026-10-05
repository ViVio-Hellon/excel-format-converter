' wine_shims.vbs -- built-in functions that Wine's VBScript does not have (tests only).
' Windows has them; tests/test_bridge_vbs_run.py appends this file only to its Wine copy of bridge.vbs.

' Join(array, delimiter): the same result for the 1-D arrays bridge.vbs joins
Function Join(a, d)
  Dim i, s: s = ""
  For i = LBound(a) To UBound(a)
    If i > LBound(a) Then s = s & d
    s = s & a(i)
  Next
  Join = s
End Function

' ChrW is only used by bridge.vbs to drop a byte order mark that FileSystemObject keeps.
' Wine's FileSystemObject already drops it, so a value that never matches is enough here.
Function ChrW(n)
  ChrW = "<ChrW " & n & ">"
End Function
