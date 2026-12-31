' bridge.vbs -- let Python drive Excel for the work-standard format converter.
'
'   cscript //nologo bridge.vbs read  <book.xls>  <out.tsv>  [<options.tsv>]
'       dump the worksheets of <book> (values as VBA sees them, merges, fonts, shapes).
'       options (UTF-16 like the plan): exclude <TAB> name... / prefix <TAB> p / cancel <TAB> path
'       Sheets the transfer never uses (hidden, excluded) get their S line only.
'   cscript //nologo bridge.vbs apply <plan.tsv> <template.xlsx> <oldbook|-> <out.xlsx> <result.tsv>
'       copy the template sheet into a new workbook, run the plan line by line, save
'
' Python (format_converter/excel_bridge/runner.py) starts this with cscript.exe, so
' no extra Python package is needed on the line PCs. Excel must be installed.
'
' Files are UTF-16LE with BOM, CRLF, tab separated. Cell escaping: \t \n \r \\
'
' read output lines:
'   S <TAB> index <TAB> name <TAB> visible(1/0) <TAB> r1 <TAB> c1 <TAB> r2 <TAB> c2 <TAB> read(1/0)
'       (UsedRange; read 0 = hidden or excluded, no C/M/P lines follow)
'   C <TAB> row <TAB> col <TAB> kind <TAB> text <TAB> bold(1/0/blank=mixed) <TAB> color(RRGGBB/blank=mixed)
'   M <TAB> r1 <TAB> c1 <TAB> r2 <TAB> c2
'   P <TAB> index <TAB> name <TAB> type <TAB> top <TAB> left <TAB> visible(1/0)
'   END <TAB> sheet count   (last line; missing = the read did not finish)
' apply result lines: shape <TAB> ref <TAB> ok|copy|paste <TAB> err <TAB> text / warn <TAB> what <TAB> err <TAB> text /
'   done <TAB> saved path (last line)
'   kind: s=string n=number d=date b=boolean x=error e=no value (formatted only)
'   text: CStr(Range.Value) as VBA would see it (error cells use Range.Text)
'
' Exit codes: 0 ok, 2 usage, 3 file not found, 4 no Excel, 5 cannot open a book, 6 no template sheet,
' 7 bad plan line, 8 shape without old book, 9 a script error (the message names the step),
' 10 cancelled (the cancel file named in the options / plan appeared; Excel is closed first).
' Progress goes to stdout as "step <TAB> name <TAB> Timer" so Python can show where a run is, time
' each step and say where it stopped. "excel <TAB> hwnd" names Excel's window (Python can end that
' Excel if the run has to be killed).
'
' This file is ASCII only on purpose: WSH reads .vbs in the system ANSI code page.
' Every Japanese word (sheet names, log text) comes from the plan file.
'
' tests/test_bridge_vbs_run.py runs this file under Wine with a fake Excel written in VBScript
' (tests/vbs/fake_excel.vbs). Collections are read with an explicit .Item(...) (the same thing
' in Excel) because Wine's VBScript cannot pass an index through to a script class's default member.
Option Explicit

Const xlSheetVisible = -1
Const msoComment = 4

Dim fso: Set fso = CreateObject("Scripting.FileSystemObject")
Dim args: Set args = WScript.Arguments
Dim xl
' apply state
Dim outWb, outWs, logWs, tplWs, oldWb, keepSystem, logRow, results, sheetOut, sheetLog, sheetTpl, shapeState
' where the run is now (named in the error message when a script error stops it)
Dim stepName: stepName = "start"
' read options (Python's rules.sheet_excluded) and the cancel file
Dim skipNames: skipNames = Array()
Dim needPrefix: needPrefix = ""
Dim cancelPath: cancelPath = ""

Main
WScript.Quit 0

Sub Main()
  If args.Count < 1 Then Fail 2, "usage: bridge.vbs read <book> <out.tsv> | apply <plan> <template> <old|-> <out.xlsx> <result.tsv>"
  Dim mode: mode = LCase(args(0))
  Select Case mode
    Case "read"
      If args.Count < 3 Then Fail 2, "read needs <book> <out.tsv>"
    Case "apply"
      If args.Count < 6 Then Fail 2, "apply needs <plan> <template> <old|-> <out.xlsx> <result.tsv>"
    Case Else
      Fail 2, "unknown mode: " & args(0)
  End Select
  Progress "start " & mode
  ' a script error inside a mode must not end with exit code 0 and no output (cscript may do
  ' exactly that): catch it here, name the step, close Excel and exit 9
  On Error Resume Next
  If mode = "read" And args.Count >= 4 Then ReadOptions args(3)
  If Err.Number = 0 Then StartExcel
  If Err.Number = 0 Then ReportExcel
  If Err.Number = 0 Then
    If mode = "read" Then
      DoRead args(1), args(2)
    Else
      DoApply args(1), args(2), args(3), args(4), args(5)
    End If
  End If
  If Err.Number <> 0 Then
    Dim n, d: n = Err.Number: d = Err.Description
    On Error GoTo 0
    Fail 9, "script error at " & stepName & " (" & n & ": " & d & ")"
  End If
  On Error GoTo 0
  Progress "stop excel"
  StopExcel
  Progress "done"
End Sub

' "step <TAB> name <TAB> seconds since midnight": Python times each step from these
Sub Progress(name)
  stepName = name
  WScript.Echo "step" & vbTab & name & vbTab & NumText(Timer)
End Sub

' Excel's window handle: Python turns it into the process id, to end this Excel if it must
Sub ReportExcel()
  On Error Resume Next
  Dim h: h = xl.Hwnd
  If Err.Number = 0 Then WScript.Echo "excel" & vbTab & h
  Err.Clear
End Sub

Sub ReadOptions(path)
  Dim lines: lines = ReadLines(path)
  Dim i, p, k, names
  For i = 0 To UBound(lines)
    If Len(lines(i)) > 0 Then
      p = Split(lines(i), vbTab)
      Select Case p(0)
        Case "exclude"
          If UBound(p) >= 1 Then
            ReDim names(UBound(p) - 1)
            For k = 1 To UBound(p)
              names(k - 1) = Unesc(p(k))
            Next
            skipNames = names
          End If
        Case "prefix"
          If UBound(p) >= 1 Then needPrefix = Unesc(p(1))
        Case "cancel"
          If UBound(p) >= 1 Then cancelPath = Unesc(p(1))
      End Select
    End If
  Next
End Sub

' Python makes the cancel file when someone presses Cancel: stop here (Fail closes Excel)
Sub CheckCancel()
  If cancelPath <> "" Then
    If fso.FileExists(cancelPath) Then Fail 10, "cancelled at " & stepName
  End If
End Sub

' ------------------------------------------------------------------ Excel
Sub StartExcel()
  Progress "start excel"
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
  Dim i
  For i = xl.Workbooks.Count To 1 Step -1
    xl.Workbooks.Item(i).Close False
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
  Progress "open " & path
  If Not fso.FileExists(path) Then Fail 3, "file not found: " & path
  On Error Resume Next
  Set OpenBook = xl.Workbooks.Open(path, 0, readOnly)
  If Err.Number <> 0 Then Fail 5, "could not open " & path & " (" & Err.Number & ": " & Err.Description & ")"
  On Error GoTo 0
End Function

' ------------------------------------------------------------------ read
Sub DoRead(bookPath, outPath)
  Dim wb: Set wb = OpenBook(bookPath, True)
  Progress "create " & outPath
  Dim f: Set f = fso.CreateTextFile(outPath, True, True)
  Dim ws, i, n
  n = wb.Worksheets.Count
  For i = 1 To n
    CheckCancel
    Set ws = wb.Worksheets.Item(i)
    ' hidden and excluded sheets are never transferred: their name is enough
    If ws.Visible <> xlSheetVisible Or SkipSheet(ws.Name) Then
      Progress "skip sheet " & i & "/" & n
      DumpSheet f, ws, i, False
    Else
      Progress "read sheet " & i & "/" & n
      DumpSheet f, ws, i, True
    End If
  Next
  ' end marker: Python treats a file without it as a failed read (cscript may exit 0 on a script error)
  f.WriteLine "END" & vbTab & n
  f.Close
  wb.Close False
End Sub

' The same test as Python's rules.sheet_excluded (layout.select_page_sheets): exact name or prefix
' in the exclude list, or missing the required prefix
Function SkipSheet(name)
  Dim i
  SkipSheet = False
  For i = 0 To UBound(skipNames)
    If skipNames(i) <> "" Then
      If Left(name, Len(skipNames(i))) = skipNames(i) Then SkipSheet = True
    End If
  Next
  If needPrefix <> "" Then
    If Left(name, Len(needPrefix)) <> needPrefix Then SkipSheet = True
  End If
End Function

Sub DumpSheet(f, ws, idx, full)
  Dim ur: Set ur = ws.UsedRange
  Dim r1, c1, r2, c2
  r1 = ur.Row: c1 = ur.Column
  r2 = ur.Row + ur.Rows.Count - 1
  c2 = ur.Column + ur.Columns.Count - 1
  f.WriteLine Join(Array("S", idx, Esc(ws.Name), B(ws.Visible = xlSheetVisible), r1, c1, r2, c2, B(full)), vbTab)
  If Not full Then Exit Sub
  ' only UsedRange is read: outside it every cell is empty (the VBA searches A1:Z100, but an empty
  ' cell there needs no record). One COM call fetches all the values at once.
  Dim vals: vals = ur.Value
  Dim oneCell: oneCell = (ur.Rows.Count = 1 And ur.Columns.Count = 1)
  ' Excel answers a font or merge question for a whole range at once: the common value when every
  ' cell agrees, Null when they differ. Ask once per row and per cell only in a mixed row (asking
  ' every cell was most of the time of a read).
  Dim anyMerge: anyMerge = ur.MergeCells
  ' coverRow(c): the last row of a merge already reported in column c (its other cells need no look)
  Dim coverRow: ReDim coverRow(c2)
  ' (k is declared with the shapes below: one Dim per name in a procedure)
  Dim r, c, cell, v, kind, text, rowRg, rowFont, rb, rc, rowSame, rm, rowMerged, fb, fc, ma
  For r = r1 To r2
    stepName = "read sheet " & idx & " row " & r
    CheckCancel
    Set rowRg = ws.Range(CellAddr(r, c1) & ":" & CellAddr(r, c2))
    Set rowFont = rowRg.Font
    rb = rowFont.Bold
    rc = rowFont.Color
    rowSame = Not (IsNull(rb) Or IsNull(rc))
    If IsNull(anyMerge) Then
      rm = rowRg.MergeCells
      If IsNull(rm) Then rowMerged = True Else rowMerged = rm
    Else
      rowMerged = anyMerge
    End If
    For c = c1 To c2
      stepName = "read sheet " & idx & " row " & r & " col " & c
      If oneCell Then v = vals Else v = vals(r - r1 + 1, c - c1 + 1)
      kind = KindOf(v)
      Set cell = Nothing
      If rowSame Then
        fb = rb: fc = rc
      Else
        Set cell = ws.Cells(r, c)
        Set rowFont = cell.Font
        fb = rowFont.Bold: fc = rowFont.Color
      End If
      If kind = "e" Then
        If HasFormat(fb, fc) Then f.WriteLine Join(Array("C", r, c, "e", "", BoldText(fb), ColorText(fc)), vbTab)
      Else
        If kind = "x" Then
          If cell Is Nothing Then Set cell = ws.Cells(r, c)
          text = cell.Text
        Else
          text = CStr(v)
        End If
        f.WriteLine Join(Array("C", r, c, kind, Esc(text), BoldText(fb), ColorText(fc)), vbTab)
      End If
      If rowMerged And coverRow(c) < r Then
        If cell Is Nothing Then Set cell = ws.Cells(r, c)
        If cell.MergeCells Then
          Set ma = cell.MergeArea
          If ma.Row = r And ma.Column = c Then
            f.WriteLine Join(Array("M", r, c, r + ma.Rows.Count - 1, c + ma.Columns.Count - 1), vbTab)
          End If
          For k = ma.Column To ma.Column + ma.Columns.Count - 1
            If k <= c2 Then
              If coverRow(k) < ma.Row + ma.Rows.Count - 1 Then coverRow(k) = ma.Row + ma.Rows.Count - 1
            End If
          Next
        End If
      End If
    Next
  Next
  Dim shp, k
  For k = 1 To ws.Shapes.Count
    stepName = "read sheet " & idx & " shape " & k
    Set shp = ws.Shapes.Item(k)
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

' a blank cell only matters when its font differs from the default (R14)
' (no name here may be b: VBScript ignores case, so it would hide the function B)
Function HasFormat(fb, fc)
  HasFormat = True
  If Not IsNull(fb) And Not IsNull(fc) Then
    If fb = False And fc = 0 Then HasFormat = False
  End If
End Function

Function BoldText(fb)
  If IsNull(fb) Then BoldText = "" Else BoldText = B(fb)
End Function

Function ColorText(fc)
  If IsNull(fc) Then
    ColorText = ""
  Else
    Dim n: n = CLng(fc)
    ColorText = Hex2(n And 255) & Hex2((n \ 256) And 255) & Hex2((n \ 65536) And 255)
  End If
End Function

' A1-style address (CellAddr(5, 28) = "AB5")
Function CellAddr(r, c)
  Dim s, m: s = "": m = c
  Do While m > 0
    s = Chr(65 + ((m - 1) Mod 26)) & s
    m = (m - 1) \ 26
  Loop
  CellAddr = s & r
End Function

' ------------------------------------------------------------------ apply
Sub DoApply(planPath, tplPath, oldPath, outPath, resultPath)
  Progress "read plan"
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
        Case "cancel": cancelPath = Unesc(p(1))
      End Select
    End If
  Next
  Dim tplWb: Set tplWb = OpenBook(tplPath, True)
  On Error Resume Next
  Set tplWs = tplWb.Worksheets.Item(sheetTpl)
  If Err.Number <> 0 Then Fail 6, "template sheet not found"
  On Error GoTo 0
  If oldPath <> "-" Then Set oldWb = OpenBook(oldPath, True)

  ' Worksheet.Copy without arguments makes a new workbook holding the copy
  Progress "copy template"
  tplWs.Copy
  Set outWb = xl.ActiveWorkbook
  Set outWs = outWb.Worksheets.Item(1)
  outWs.Name = sheetOut
  If outWs.Visible <> xlSheetVisible Then outWs.Visible = xlSheetVisible
  If outWs.ProtectContents Then outWs.Unprotect
  Set logWs = outWb.Worksheets.Add(, outWs)
  logWs.Name = sheetLog

  Progress "run plan"
  Dim total: total = UBound(lines) + 1
  For i = 0 To UBound(lines)
    If i Mod 10 = 0 Then CheckCancel
    If i Mod 100 = 0 And i > 0 Then Progress "plan " & i & "/" & total
    If Len(lines(i)) > 0 Then
      stepName = "plan line " & (i + 1) & " (" & Left(lines(i), 40) & ")"
      RunOp Split(lines(i), vbTab)
    End If
  Next

  outWs.Activate
  ' cosmetic only: a hidden Excel may refuse Select
  On Error Resume Next
  outWs.Range("A1").Select
  Err.Clear
  On Error GoTo 0
  Progress "save " & outPath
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
    Case "names", "opt", "cancel", "": ' handled before
    Case "loghead"
      Dim k
      For k = 1 To 6
        logWs.Cells(1, k).Value = Unesc(p(k))
      Next
      logWs.Range("A1:F1").Font.Bold = True
    Case "start"
      Dim lastRow
      lastRow = outWs.UsedRange.Rows.Count + outWs.UsedRange.Row - 1
      If lastRow >= CLng(p(1)) Then outWs.Range(p(1) & ":" & lastRow).Delete
      If p(2) <> "" Then ClearArea CLng(p(2)), CLng(p(3))
    Case "page"
      tplWs.Range(p(5) & ":" & p(6)).Copy outWs.Range(p(2) & ":" & p(2))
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
      ' print settings must not stop a transfer (Excel may refuse PageSetup on a PC without a printer):
      ' report it and go on
      On Error Resume Next
      outWs.PageSetup.PrintArea = p(1)
      If Err.Number <> 0 Then results.WriteLine Join(Array("warn", "printarea", Err.Number, Esc(Err.Description)), vbTab)
      Err.Clear
      On Error GoTo 0
    Case Else
      Fail 7, "unknown plan line: " & p(0)
  End Select
End Sub

Sub ClearArea(rowFrom, rowTo)
  outWs.Range(rowFrom & ":" & rowTo).ClearContents
  Dim i, shp
  For i = outWs.Shapes.Count To 1 Step -1
    Set shp = outWs.Shapes.Item(i)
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
    ' a font that cannot be set is skipped (as before); leave no error behind for Main to see
    Err.Clear
    On Error GoTo 0
  End If
End Sub

Sub CopyShape(p)
  ' p: shape, ref, sheet, index, page_row, top, left
  Dim ref: ref = p(1)
  Dim src, shp, shpNew, n, d
  If oldWb Is Nothing Then Fail 8, "shape copy needs the old book"
  On Error Resume Next
  Set src = oldWb.Worksheets.Item(Unesc(p(2)))
  Set shp = src.Shapes.Item(CLng(p(3)))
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
  Set shpNew = outWs.Shapes.Item(outWs.Shapes.Count)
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
  If Left(t, 1) = ChrW(&HFEFF) Then t = Mid(t, 2)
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
