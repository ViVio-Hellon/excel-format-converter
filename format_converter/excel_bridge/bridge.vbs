' bridge.vbs -- let Python drive Excel for the work-standard format converter.
'
'   cscript //nologo bridge.vbs read  <book.xls>  <out.tsv>
'       dump every worksheet of <book> (values as VBA sees them, merges, fonts, shapes)
'   cscript //nologo bridge.vbs apply <plan.tsv> <template.xlsx> <oldbook|-> <out.xlsx> <result.tsv>
'       copy the template sheet into a new workbook, run the plan line by line, save
'
' Python (format_converter/excel_bridge/runner.py) starts this with cscript.exe, so
' no extra Python package is needed on the line PCs. Excel must be installed.
'
' Files are UTF-16LE with BOM, CRLF, tab separated. Cell escaping: \t \n \r \\
'
' read output lines:
'   S <TAB> index <TAB> name <TAB> visible(1/0) <TAB> r1 <TAB> c1 <TAB> r2 <TAB> c2      (UsedRange)
'   C <TAB> row <TAB> col <TAB> kind <TAB> text <TAB> bold(1/0/blank=mixed) <TAB> color(RRGGBB/blank=mixed)
'   M <TAB> r1 <TAB> c1 <TAB> r2 <TAB> c2
'   P <TAB> index <TAB> name <TAB> type <TAB> top <TAB> left <TAB> visible(1/0)
'   END <TAB> sheet count   (last line; missing = the read did not finish)
'   kind: s=string n=number d=date b=boolean x=error e=no value (formatted only)
'   text: CStr(Range.Value) as VBA would see it (error cells use Range.Text)
'
' This file is ASCII only on purpose: WSH reads .vbs in the system ANSI code page.
' Every Japanese word (sheet names, log text) comes from the plan file.
Option Explicit

Const xlSheetVisible = -1
Const msoComment = 4

Dim fso: Set fso = CreateObject("Scripting.FileSystemObject")
Dim args: Set args = WScript.Arguments
Dim xl
' apply state
Dim outWb, outWs, logWs, tplWs, oldWb, keepSystem, logRow, results, sheetOut, sheetLog, sheetTpl, shapeState
If args.Count < 1 Then Fail 2, "usage: bridge.vbs read <book> <out.tsv> | apply <plan> <template> <old|-> <out.xlsx> <result.tsv>"

Select Case LCase(args(0))
  Case "read"
    If args.Count < 3 Then Fail 2, "read needs <book> <out.tsv>"
    StartExcel
    DoRead args(1), args(2)
    StopExcel
  Case "apply"
    If args.Count < 6 Then Fail 2, "apply needs <plan> <template> <old|-> <out.xlsx> <result.tsv>"
    StartExcel
    DoApply args(1), args(2), args(3), args(4), args(5)
    StopExcel
  Case Else
    Fail 2, "unknown mode: " & args(0)
End Select
WScript.Quit 0

' ------------------------------------------------------------------ Excel
Sub StartExcel()
  On Error Resume Next
  Set xl = CreateObject("Excel.Application")
  If Err.Number <> 0 Then Fail 4, "Excel could not be started (" & Err.Number & ": " & Err.Description & ")"
  On Error GoTo 0
  xl.Visible = False
  xl.DisplayAlerts = False
  xl.ScreenUpdating = False
  xl.EnableEvents = False
  xl.AskToUpdateLinks = False
  ' 3 = msoAutomationSecurityForceDisable: never run macros in the books we open
  xl.AutomationSecurity = 3
End Sub

Sub StopExcel()
  On Error Resume Next
  Dim wb
  For Each wb In xl.Workbooks
    wb.Close False
  Next
  xl.Quit
  Set xl = Nothing
End Sub

Sub Fail(code, msg)
  WScript.StdErr.WriteLine msg
  If IsObject(xl) Then
    If Not xl Is Nothing Then StopExcel
  End If
  WScript.Quit code
End Sub

Function OpenBook(path, readOnly)
  If Not fso.FileExists(path) Then Fail 3, "file not found: " & path
  On Error Resume Next
  Set OpenBook = xl.Workbooks.Open(path, 0, readOnly)
  If Err.Number <> 0 Then Fail 5, "could not open " & path & " (" & Err.Number & ": " & Err.Description & ")"
  On Error GoTo 0
End Function

' ------------------------------------------------------------------ read
Sub DoRead(bookPath, outPath)
  Dim wb: Set wb = OpenBook(bookPath, True)
  Dim f: Set f = fso.CreateTextFile(outPath, True, True)
  Dim ws, i
  i = 0
  For Each ws In wb.Worksheets
    i = i + 1
    DumpSheet f, ws, i
  Next
  ' end marker: Python treats a file without it as a failed read (cscript may exit 0 on a script error)
  f.WriteLine "END" & vbTab & i
  f.Close
  wb.Close False
End Sub

Sub DumpSheet(f, ws, idx)
  Dim ur: Set ur = ws.UsedRange
  Dim r1, c1, r2, c2
  r1 = ur.Row: c1 = ur.Column
  r2 = ur.Row + ur.Rows.Count - 1
  c2 = ur.Column + ur.Columns.Count - 1
  f.WriteLine Join(Array("S", idx, Esc(ws.Name), B(ws.Visible = xlSheetVisible), r1, c1, r2, c2), vbTab)
  ' hidden sheets are never transferred (the VBA only looks at visible ones): name only
  If ws.Visible <> xlSheetVisible Then Exit Sub
  ' only UsedRange is read cell by cell: outside it every cell is empty (the VBA searches A1:Z100,
  ' but an empty cell there needs no record). One COM call fetches all the values at once.
  Dim vals: vals = ur.Value
  Dim oneCell: oneCell = (ur.Rows.Count = 1 And ur.Columns.Count = 1)
  Dim r, c, cell, v, kind, text
  For r = r1 To r2
    For c = c1 To c2
      If oneCell Then v = vals Else v = vals(r - r1 + 1, c - c1 + 1)
      Set cell = ws.Cells(r, c)
      kind = KindOf(v)
      If kind = "e" Then
        If HasFormat(cell) Then f.WriteLine Join(Array("C", r, c, "e", "", FontBold(cell), FontColor(cell)), vbTab)
      Else
        If kind = "x" Then text = cell.Text Else text = CStr(v)
        f.WriteLine Join(Array("C", r, c, kind, Esc(text), FontBold(cell), FontColor(cell)), vbTab)
      End If
      If cell.MergeCells Then
        If cell.MergeArea.Row = r And cell.MergeArea.Column = c Then
          f.WriteLine Join(Array("M", r, c, r + cell.MergeArea.Rows.Count - 1, c + cell.MergeArea.Columns.Count - 1), vbTab)
        End If
      End If
    Next
  Next
  Dim shp, k
  k = 0
  For Each shp In ws.Shapes
    k = k + 1
    f.WriteLine Join(Array("P", k, Esc(shp.Name), shp.Type, NumText(shp.Top), NumText(shp.Left), B(shp.Visible)), vbTab)
  Next
End Sub

Function KindOf(v)
  Select Case VarType(v)
    Case 0, 1: KindOf = "e"
    Case 8: KindOf = "s"
    Case 7: KindOf = "d"
    Case 11: KindOf = "b"
    Case 10: KindOf = "x"
    Case Else: KindOf = "n"
  End Select
End Function

Function HasFormat(cell)
  ' a blank cell only matters when its font differs from the default (R14)
  Dim b, c
  b = cell.Font.Bold: c = cell.Font.Color
  HasFormat = True
  If Not IsNull(b) And Not IsNull(c) Then
    If b = False And c = 0 Then HasFormat = False
  End If
End Function

Function FontBold(cell)
  Dim b: b = cell.Font.Bold
  If IsNull(b) Then FontBold = "" Else FontBold = B(b)
End Function

Function FontColor(cell)
  Dim c: c = cell.Font.Color
  If IsNull(c) Then
    FontColor = ""
  Else
    c = CLng(c)
    FontColor = Hex2(c And 255) & Hex2((c \ 256) And 255) & Hex2((c \ 65536) And 255)
  End If
End Function

' ------------------------------------------------------------------ apply
Sub DoApply(planPath, tplPath, oldPath, outPath, resultPath)
  Dim lines: lines = ReadLines(planPath)
  Set results = fso.CreateTextFile(resultPath, True, True)
  Set shapeState = CreateObject("Scripting.Dictionary")
  Set oldWb = Nothing
  keepSystem = False
  logRow = 1
  Dim i, p
  ' header lines first: names / opt / loghead
  For i = 0 To UBound(lines)
    If Len(lines(i)) > 0 Then
      p = Split(lines(i), vbTab)
      Select Case p(0)
        Case "names": sheetOut = Unesc(p(1)): sheetLog = Unesc(p(2)): sheetTpl = Unesc(p(3))
        Case "opt": If p(1) = "keep_system" Then keepSystem = (p(2) = "1")
      End Select
    End If
  Next
  Dim tplWb: Set tplWb = OpenBook(tplPath, True)
  On Error Resume Next
  Set tplWs = tplWb.Worksheets(sheetTpl)
  If Err.Number <> 0 Then Fail 6, "template sheet not found"
  On Error GoTo 0
  If oldPath <> "-" Then Set oldWb = OpenBook(oldPath, True)

  ' Worksheet.Copy without arguments makes a new workbook holding the copy
  tplWs.Copy
  Set outWb = xl.ActiveWorkbook
  Set outWs = outWb.Worksheets(1)
  outWs.Name = sheetOut
  If outWs.Visible <> xlSheetVisible Then outWs.Visible = xlSheetVisible
  If outWs.ProtectContents Then outWs.Unprotect
  Set logWs = outWb.Worksheets.Add(, outWs)
  logWs.Name = sheetLog

  For i = 0 To UBound(lines)
    If Len(lines(i)) > 0 Then RunOp Split(lines(i), vbTab)
  Next

  outWs.Activate
  outWs.Range("A1").Select
  If fso.FileExists(outPath) Then fso.DeleteFile outPath, True
  ' 51 = xlOpenXMLWorkbook (.xlsx)
  outWb.SaveAs outPath, 51
  outWb.Close False
  If Not oldWb Is Nothing Then oldWb.Close False
  tplWb.Close False
  results.WriteLine "done" & vbTab & Esc(outPath)
  results.Close
End Sub

Sub RunOp(p)
  Select Case p(0)
    Case "names", "opt", "": ' handled before
    Case "loghead"
      Dim k
      For k = 1 To 6
        logWs.Cells(1, k).Value = Unesc(p(k))
      Next
      logWs.Range("A1:F1").Font.Bold = True
    Case "start"
      Dim lastRow
      lastRow = outWs.UsedRange.Rows.Count + outWs.UsedRange.Row - 1
      If lastRow >= CLng(p(1)) Then outWs.Rows(p(1) & ":" & lastRow).Delete
      If p(2) <> "" Then ClearArea CLng(p(2)), CLng(p(3))
    Case "page"
      tplWs.Rows(p(5) & ":" & p(6)).Copy outWs.Rows(CLng(p(2)))
      ' the template copy may already carry this break; a duplicate must not stop the run
      On Error Resume Next
      outWs.HPageBreaks.Add outWs.Cells(CLng(p(2)), 1)
      Err.Clear
      On Error GoTo 0
      If p(3) <> "" Then ClearArea CLng(p(3)), CLng(p(4))
    Case "write"
      WriteCell p(1), p(2), Unesc(p(3)), p(4), p(5), p(6)
    Case "unmerge"
      Dim ru: Set ru = outWs.Range(p(1))
      Dim mu: mu = ru.MergeCells
      If Not IsNull(mu) Then
        If mu Then ru.UnMerge
      End If
    Case "merge"
      Dim rm: Set rm = outWs.Range(p(1))
      Dim mm: mm = rm.MergeCells
      If Not IsNull(mm) Then
        If Not mm Then rm.Merge
      End If
    Case "shape"
      CopyShape p
    Case "log"
      WriteLog p
    Case "printarea"
      outWs.PageSetup.PrintArea = p(1)
    Case Else
      Fail 7, "unknown plan line: " & p(0)
  End Select
End Sub

Sub ClearArea(rowFrom, rowTo)
  outWs.Rows(rowFrom & ":" & rowTo).ClearContents
  Dim i, shp
  For i = outWs.Shapes.Count To 1 Step -1
    Set shp = outWs.Shapes(i)
    If shp.Type <> msoComment Then
      If shp.TopLeftCell.Row >= rowFrom And shp.TopLeftCell.Row <= rowTo Then shp.Delete
    End If
  Next
End Sub

Sub WriteCell(addr, vtype, value, hasFont, bold, color)
  Dim rng: Set rng = outWs.Range(addr)
  If rng.MergeCells Then Set rng = rng.MergeArea.Cells(1, 1)
  Select Case vtype
    Case "n": rng.Value = CDbl(value)
    Case "e": rng.Value = Empty
    Case Else: rng.Value = value
  End Select
  If hasFont = "1" Then
    On Error Resume Next
    rng.Font.Name = "Meiryo UI"
    If bold <> "" Then rng.Font.Bold = (bold = "1")
    If color <> "" Then rng.Font.Color = RGB(CLng("&H" & Mid(color, 1, 2)), CLng("&H" & Mid(color, 3, 2)), CLng("&H" & Mid(color, 5, 2)))
    On Error GoTo 0
  End If
End Sub

Sub CopyShape(p)
  ' p: shape, ref, sheet, index, page_row, top, left
  Dim ref: ref = p(1)
  Dim src, shp, shpNew, n, d
  If oldWb Is Nothing Then Fail 8, "shape copy needs the old book"
  On Error Resume Next
  Set src = oldWb.Worksheets(Unesc(p(2)))
  Set shp = src.Shapes(CLng(p(3)))
  Err.Clear
  shp.Copy
  If Err.Number <> 0 Then
    n = Err.Number: d = Err.Description: Err.Clear
    On Error GoTo 0
    shapeState(ref) = "copy"
    results.WriteLine Join(Array("shape", ref, "copy", n, Esc(d)), vbTab)
    Exit Sub
  End If
  outWb.Activate
  outWs.Activate
  outWs.Paste
  If Err.Number <> 0 Then
    n = Err.Number: d = Err.Description: Err.Clear
    On Error GoTo 0
    shapeState(ref) = "paste"
    results.WriteLine Join(Array("shape", ref, "paste", n, Esc(d)), vbTab)
    Exit Sub
  End If
  On Error GoTo 0
  Set shpNew = outWs.Shapes(outWs.Shapes.Count)
  shpNew.Top = outWs.Cells(CLng(p(4)), 1).Top + CDbl(p(5))
  shpNew.Left = CDbl(p(6))
  shapeState(ref) = "ok"
  results.WriteLine Join(Array("shape", ref, "ok", 0, ""), vbTab)
End Sub

Sub WriteLog(p)
  ' p: log, page, name, result, position, placed, shape_ref, result_copy_fail, result_paste_fail, page_label
  Dim r, result
  If keepSystem Then
    logRow = logRow + 1
    r = logRow
  Else
    ' the VBA writes after the last row of column A, so a row with an empty A is overwritten
    r = logWs.Cells(logWs.Rows.Count, 1).End(-4162).Row + 1
  End If
  result = Unesc(p(3))
  If p(6) <> "" Then
    If shapeState.Exists(p(6)) Then
      If shapeState(p(6)) = "copy" Then result = Unesc(p(7))
      If shapeState(p(6)) = "paste" Then result = Unesc(p(8))
    End If
  End If
  If p(9) <> "" Then logWs.Cells(r, 1).Value = Unesc(p(9))
  logWs.Cells(r, 2).Value = Unesc(p(2))
  logWs.Cells(r, 3).Value = result
  logWs.Cells(r, 4).Value = Unesc(p(4))
  If CLng(p(5)) > 0 Then logWs.Cells(r, 5).Value = Unesc(p(10))
  logWs.Cells(r, 6).Value = Year(Now) & "/" & Pad2(Month(Now)) & "/" & Pad2(Day(Now)) & " " & _
                            Pad2(Hour(Now)) & ":" & Pad2(Minute(Now)) & ":" & Pad2(Second(Now))
End Sub

' ------------------------------------------------------------------ helpers
Function ReadLines(path)
  If Not fso.FileExists(path) Then Fail 3, "file not found: " & path
  Dim f: Set f = fso.OpenTextFile(path, 1, False, -1)
  Dim t: t = f.ReadAll
  f.Close
  t = Replace(t, vbCrLf, vbLf)
  ReadLines = Split(t, vbLf)
End Function

Function Esc(s)
  s = Replace(s, "\", "\\")
  s = Replace(s, vbTab, "\t")
  s = Replace(s, vbCr, "\r")
  s = Replace(s, vbLf, "\n")
  Esc = s
End Function

Function Unesc(s)
  Dim out, i, ch, nx
  out = ""
  i = 1
  Do While i <= Len(s)
    ch = Mid(s, i, 1)
    If ch = "\" And i < Len(s) Then
      nx = Mid(s, i + 1, 1)
      Select Case nx
        Case "t": out = out & vbTab: i = i + 2
        Case "n": out = out & vbLf: i = i + 2
        Case "r": out = out & vbCr: i = i + 2
        Case "\": out = out & "\": i = i + 2
        Case Else: out = out & ch: i = i + 1
      End Select
    Else
      out = out & ch
      i = i + 1
    End If
  Loop
  Unesc = out
End Function

Function B(v)
  If v Then B = "1" Else B = "0"
End Function

Function Hex2(n)
  Hex2 = Right("0" & Hex(n), 2)
End Function

Function Pad2(n)
  Pad2 = Right("0" & CStr(n), 2)
End Function

Function NumText(x)
  ' locale independent decimal point
  NumText = Replace(CStr(CDbl(x)), ",", ".")
End Function
