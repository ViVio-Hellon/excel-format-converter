' fake_excel.vbs -- just enough of Excel for rs/tests/bridge_vbs.rs to run bridge.vbs
' under Wine, where there is no Excel. Tests only; never shipped with the tool.
'
' It is not a model of Excel in general: only the calls bridge.vbs makes, with the Excel
' behaviour that changes its output (text that is all digits becomes a number on write, deleting
' rows shrinks the print area and drops their page breaks, merges, fonts, shapes, the clipboard).
' The rules are the same as rs/tests/common/mod.rs (Replay), so both can be checked against the VBA output.
'
' Wine's VBScript also needs one member per Public/Private line inside a class, and has no
' ChrW / AscW: the ideographic space and full-width digits come from the book file instead.
'
' The test appends this file to a copy of bridge.vbs and changes three things in that copy:
'   CreateObject("Excel.Application") -> New FakeExcel
'   shp.Type -> shp.ShapeType, .End( -> .EndAt(   (Wine cannot define members named Type / End)
'   WScript.StdErr.WriteLine -> WScript.Echo         (Wine's cscript has no StdErr)
'
' Book files (UTF-16, tab separated, escaped like bridge.vbs):
'   chars  <ideographic space>  <full-width 0..9>   (optional; needed for Excel's text -> number)
'   sheet  name  visible(-1/0)  r1 c1 r2 c2      (UsedRange; 0 0 0 0 = work it out from the cells)
'   cell   r c kind(s/n/d/b/e) text bold(1/0/blank=mixed) color(RRGGBB/blank=mixed) fmt fontname
'   merge  r1 c1 r2 c2
'   shape  name type top left visible(-1/0)
'   printarea  $B$1:$Q$75
'   break  row                                   (a page break after this row)
' SaveAs writes every sheet back:
'   sheet name r1 c1 r2 c2 / v r c kind text / f r c fontname bold color / m r1 c1 r2 c2 /
'   pa area / br row / shape name type top left

Const FAKE_ROW_PT = 15
Const FAKE_COL_PT = 48
Const FAKE_MAX_ROW = 1048576
Const FAKE_MAX_COL = 16384
Dim fakeClip: Set fakeClip = Nothing
Dim fakeNextId: fakeNextId = 0
Dim fakeWideSpace: fakeWideSpace = ""
' how many questions bridge.vbs asked "Excel" (each is a slow cross-process call in real Excel)
Dim fakeCalls: fakeCalls = 0
Dim fakeWideDigits: fakeWideDigits = ""

Function FakeNewId()
  fakeNextId = fakeNextId + 1
  FakeNewId = "id" & fakeNextId
End Function

Function FakeKey(r, c)
  FakeKey = CStr(r) & "|" & CStr(c)
End Function

Function FakeRangeOf(sh, r1, c1, r2, c2)
  Dim rg: Set rg = New FakeRange
  rg.Init sh, r1, c1, r2, c2
  Set FakeRangeOf = rg
End Function

Function FakeCountOf(n)
  Dim o: Set o = New FakeCount
  o.Count = n
  Set FakeCountOf = o
End Function

Function FakeColNum(letters)
  Dim i, n: n = 0
  For i = 1 To Len(letters)
    n = n * 26 + Asc(UCase(Mid(letters, i, 1))) - 64
  Next
  FakeColNum = n
End Function

' Python's \d: ASCII or full-width digits
Function FakeIsDigit(ch)
  FakeIsDigit = (InStr("0123456789", ch) > 0)
  If fakeWideDigits <> "" Then
    If InStr(fakeWideDigits, ch) > 0 Then FakeIsDigit = True
  End If
End Function

Function FakeIsDigits(t)
  Dim i
  FakeIsDigits = False
  If Len(t) = 0 Then Exit Function
  For i = 1 To Len(t)
    If Not FakeIsDigit(Mid(t, i, 1)) Then Exit Function
  Next
  FakeIsDigits = True
End Function

Function FakeAsciiDigits(t)
  Dim i, ch, pos, out: out = ""
  For i = 1 To Len(t)
    ch = Mid(t, i, 1)
    pos = 0
    If fakeWideDigits <> "" Then pos = InStr(fakeWideDigits, ch)
    If pos > 0 Then out = out & CStr(pos - 1) Else out = out & ch
  Next
  FakeAsciiDigits = out
End Function

Function FakeIsSpace(ch)
  FakeIsSpace = (ch = " " Or ch = vbTab)
  If fakeWideSpace <> "" Then
    If ch = fakeWideSpace Then FakeIsSpace = True
  End If
End Function

Function FakeStrip(t)
  ' Python str.strip(): ASCII and ideographic spaces
  Dim s: s = t
  Do While Len(s) > 0
    If FakeIsSpace(Left(s, 1)) Then s = Mid(s, 2) Else Exit Do
  Loop
  Do While Len(s) > 0
    If FakeIsSpace(Right(s, 1)) Then s = Left(s, Len(s) - 1) Else Exit Do
  Loop
  FakeStrip = s
End Function

' Excel turns text that is a whole number into a number, unless the cell is formatted as text (@)
Function FakeCoerce(v, fmt)
  FakeCoerce = v
  If VarType(v) <> 8 Then Exit Function
  If fmt = "@" Then Exit Function
  Dim t, body: t = FakeStrip(v): body = t
  If Left(t, 1) = "+" Or Left(t, 1) = "-" Then body = Mid(t, 2)
  If Not FakeIsDigits(body) Then Exit Function
  FakeCoerce = CDbl(FakeAsciiDigits(t))
End Function

Function FakeKindText(v)
  Select Case VarType(v)
    Case 8: FakeKindText = Array("s", v)
    Case 7: FakeKindText = Array("d", Year(v) & "/" & Month(v) & "/" & Day(v))
    Case 11: FakeKindText = Array("b", CStr(v))
    Case Else: FakeKindText = Array("n", NumText(v))
  End Select
End Function

Function FakeColorHex(c)
  If IsNull(c) Then
    FakeColorHex = ""
  Else
    Dim n: n = CLng(c)
    FakeColorHex = Hex2(n And 255) & Hex2((n \ 256) And 255) & Hex2((n \ 65536) And 255)
  End If
End Function

Function FakeColorFromHex(h)
  If h = "" Then
    FakeColorFromHex = Null
  Else
    FakeColorFromHex = CDbl(RGB(CLng("&H" & Mid(h, 1, 2)), CLng("&H" & Mid(h, 3, 2)), CLng("&H" & Mid(h, 5, 2))))
  End If
End Function

Class FakeCount
  Public Count
End Class

Class FakeExcel
  Public Hwnd
  Public Visible
  Public DisplayAlerts
  Public ScreenUpdating
  Public EnableEvents
  Public AskToUpdateLinks
  Public AutomationSecurity
  Public Workbooks
  Public ActiveWorkbook
  Private Sub Class_Initialize()
    Set Workbooks = New FakeWorkbooks
    Set ActiveWorkbook = Nothing
    Hwnd = 0
  End Sub
  Public Sub Quit()
    WScript.Echo "fake_calls" & vbTab & fakeCalls
  End Sub
End Class

Class FakeWorkbooks
  Private books
  Private Sub Class_Initialize()
    Set books = CreateObject("Scripting.Dictionary")
  End Sub
  Public Property Get Count()
    Count = books.Count
  End Property
  Public Function Item(i)
    Dim a: a = books.Items
    Set Item = a(i - 1)
  End Function
  Public Function Open(path, updateLinks, readOnly)
    Dim wb: Set wb = New FakeWorkbook
    wb.LoadFrom path
    Track wb
    Set Open = wb
  End Function
  Public Sub Track(wb)
    books.Add wb.Id, wb
  End Sub
  Public Sub Untrack(wb)
    If books.Exists(wb.Id) Then books.Remove wb.Id
  End Sub
End Class

Class FakeWorkbook
  Public Id
  Public Worksheets
  Private Sub Class_Initialize()
    Id = FakeNewId()
    Set Worksheets = New FakeSheets
  End Sub
  Public Sub Activate()
  End Sub
  Public Sub Close(saveChanges)
    xl.Workbooks.Untrack Me
  End Sub
  Public Sub LoadFrom(path)
    Dim f: Set f = fso.OpenTextFile(path, 1, False, -1)
    Dim t: t = f.ReadAll
    f.Close
    Dim lines: lines = Split(Replace(t, vbCrLf, vbLf), vbLf)
    Dim i, p, sh
    For i = 0 To UBound(lines)
      If Len(lines(i)) > 0 Then
        p = Split(lines(i), vbTab)
        Select Case p(0)
          Case "chars"
            fakeWideSpace = p(1)
            fakeWideDigits = p(2)
          Case "sheet"
            Set sh = New FakeSheet
            sh.Name = Unesc(p(1))
            sh.Visible = CLng(p(2))
            If CLng(p(3)) > 0 Then sh.FixUsed CLng(p(3)), CLng(p(4)), CLng(p(5)), CLng(p(6))
            Worksheets.AddSheet sh, Nothing
          Case "cell"
            sh.LoadCell CLng(p(1)), CLng(p(2)), p(3), Unesc(p(4)), p(5), p(6), Unesc(p(7)), Unesc(p(8))
          Case "merge"
            sh.AddMerge CLng(p(1)), CLng(p(2)), CLng(p(3)), CLng(p(4))
          Case "shape"
            sh.LoadShape Unesc(p(1)), CLng(p(2)), CDbl(p(3)), CDbl(p(4)), CLng(p(5))
          Case "printarea"
            sh.PageSetup.PrintArea = p(1)
          Case "break"
            sh.LoadBreak CLng(p(1))
        End Select
      End If
    Next
  End Sub
  Public Sub SaveAs(path, fileFormat)
    Dim f: Set f = fso.CreateTextFile(path, True, True)
    Dim i
    For i = 1 To Worksheets.Count
      Worksheets.Item(i).DumpTo f
    Next
    f.Close
  End Sub
End Class

Class FakeSheets
  Private items
  Private Sub Class_Initialize()
    Set items = CreateObject("Scripting.Dictionary")
  End Sub
  Public Property Get Count()
    Count = items.Count
  End Property
  Public Function Item(key)
    Dim a: a = items.Items
    Dim i
    If VarType(key) = 8 Then
      For i = 0 To UBound(a)
        If a(i).Name = key Then
          Set Item = a(i)
          Exit Function
        End If
      Next
      Err.Raise 9, "FakeSheets", "Subscript out of range: " & key
    End If
    Set Item = a(key - 1)
  End Function
  ' Add(Before, After): only After is used by bridge.vbs
  Public Function Add(before, after)
    Dim sh: Set sh = New FakeSheet
    sh.Name = "Sheet" & (items.Count + 1)
    If IsObject(after) Then AddSheet sh, after Else AddSheet sh, Nothing
    Set Add = sh
  End Function
  Public Sub AddSheet(sh, after)
    Dim a: a = items.Items
    Dim fresh: Set fresh = CreateObject("Scripting.Dictionary")
    Dim i, placed: placed = False
    For i = 0 To UBound(a)
      fresh.Add fresh.Count + 1, a(i)
      If Not after Is Nothing Then
        If a(i) Is after Then
          fresh.Add fresh.Count + 1, sh
          placed = True
        End If
      End If
    Next
    If Not placed Then fresh.Add fresh.Count + 1, sh
    Set items = fresh
  End Sub
End Class

Class FakeSheet
  Public Name
  Public Visible
  Public ProtectContents
  Private vals
  Private fname
  Private fbold
  Private fcolor
  Private fmts
  Private merges
  Private breaks
  Private area
  Private shapeList
  Private usedFixed
  Private Sub Class_Initialize()
    Set vals = CreateObject("Scripting.Dictionary")
    Set fname = CreateObject("Scripting.Dictionary")
    Set fbold = CreateObject("Scripting.Dictionary")
    Set fcolor = CreateObject("Scripting.Dictionary")
    Set fmts = CreateObject("Scripting.Dictionary")
    Set merges = CreateObject("Scripting.Dictionary")
    Set breaks = CreateObject("Scripting.Dictionary")
    Set shapeList = New FakeShapes
    Visible = -1
    ProtectContents = False
    area = ""
    usedFixed = Empty
  End Sub

  ' ---- what bridge.vbs calls
  Public Property Get UsedRange()
    fakeCalls = fakeCalls + 1
    If IsArray(usedFixed) Then
      Set UsedRange = FakeRangeOf(Me, usedFixed(0), usedFixed(1), usedFixed(2), usedFixed(3))
      Exit Property
    End If
    Dim r1, c1, r2, c2, d, k, p, any
    r1 = FAKE_MAX_ROW: c1 = FAKE_MAX_COL: r2 = 1: c2 = 1: any = False
    For Each d In Array(vals, fname, fbold, fcolor, fmts)
      For Each k In d.Keys
        p = Split(k, "|")
        any = True
        If CLng(p(0)) < r1 Then r1 = CLng(p(0))
        If CLng(p(0)) > r2 Then r2 = CLng(p(0))
        If CLng(p(1)) < c1 Then c1 = CLng(p(1))
        If CLng(p(1)) > c2 Then c2 = CLng(p(1))
      Next
    Next
    If Not any Then r1 = 1: c1 = 1
    Set UsedRange = FakeRangeOf(Me, r1, c1, r2, c2)
  End Property
  Public Function Cells(r, c)
    fakeCalls = fakeCalls + 1
    Set Cells = FakeRangeOf(Me, r, c, r, c)
  End Function
  Public Function Range(spec)
    fakeCalls = fakeCalls + 1
    Dim parts: parts = Split(Replace(spec, "$", ""), ":")
    Dim a, b
    a = FakeParseRef(parts(0))
    If UBound(parts) >= 1 Then b = FakeParseRef(parts(1)) Else b = a
    If a(1) = 0 Then
      Set Range = FakeRangeOf(Me, a(0), 1, b(0), FAKE_MAX_COL)
    Else
      Set Range = FakeRangeOf(Me, a(0), a(1), b(0), b(1))
    End If
  End Function
  Public Property Get Rows()
    Set Rows = FakeCountOf(FAKE_MAX_ROW)
  End Property
  Public Property Get Shapes()
    Set Shapes = shapeList
  End Property
  Public Property Get HPageBreaks()
    Dim o: Set o = New FakeBreaks
    o.Init Me
    Set HPageBreaks = o
  End Property
  Public Property Get PageSetup()
    Dim o: Set o = New FakePageSetup
    o.Init Me
    Set PageSetup = o
  End Property
  Public Sub Activate()
  End Sub
  Public Sub Unprotect()
    ProtectContents = False
  End Sub
  Public Sub Paste()
    If fakeClip Is Nothing Then Err.Raise 1004, "FakeSheet", "nothing to paste"
    Dim s: Set s = fakeClip.CloneTo(Me)
    shapeList.AddShape s
  End Sub
  ' Worksheet.Copy without arguments: a new workbook holding a copy, which becomes active
  Public Sub Copy()
    Dim wb: Set wb = New FakeWorkbook
    wb.Worksheets.AddSheet CloneSheet(), Nothing
    xl.Workbooks.Track wb
    Set xl.ActiveWorkbook = wb
  End Sub

  ' ---- used by the fake itself
  Public Function FakeParseRef(t)
    Dim i, letters, digits: letters = "": digits = ""
    For i = 1 To Len(t)
      If Mid(t, i, 1) >= "0" And Mid(t, i, 1) <= "9" Then digits = digits & Mid(t, i, 1) Else letters = letters & Mid(t, i, 1)
    Next
    If letters = "" Then FakeParseRef = Array(CLng(digits), 0) Else FakeParseRef = Array(CLng(digits), FakeColNum(letters))
  End Function
  Public Sub FixUsed(r1, c1, r2, c2)
    usedFixed = Array(r1, c1, r2, c2)
  End Sub
  Public Sub LoadCell(r, c, kind, text, bold, color, fmt, fontName)
    Dim k: k = FakeKey(r, c)
    Select Case kind
      Case "s": vals.Item(k) = text
      Case "n": vals.Item(k) = CDbl(text)
      Case "d"
        Dim ymd: ymd = Split(text, "/")
        vals.Item(k) = DateSerial(CLng(ymd(0)), CLng(ymd(1)), CLng(ymd(2)))
      Case "b": vals.Item(k) = (text = "True")
    End Select
    If bold = "" Then fbold.Item(k) = Null Else fbold.Item(k) = (bold = "1")
    fcolor.Item(k) = FakeColorFromHex(color)
    If fmt <> "" Then fmts.Item(k) = fmt
    If fontName <> "" Then fname.Item(k) = fontName
  End Sub
  Public Sub AddMerge(r1, c1, r2, c2)
    merges.Item(r1 & "|" & c1 & "|" & r2 & "|" & c2) = True
  End Sub
  Public Sub LoadShape(nm, typ, t, l, vis)
    Dim s: Set s = New FakeShape
    s.Name = nm: s.ShapeType = typ: s.Top = t: s.Left = l: s.Visible = vis
    s.SetSheet Me
    shapeList.AddShape s
  End Sub
  Public Sub LoadBreak(r)
    breaks.Item(CLng(r)) = True
  End Sub
  Public Sub AddBreak(r)
    If breaks.Exists(CLng(r)) Then Err.Raise 1004, "FakeSheet", "page break already there"
    breaks.Item(CLng(r)) = True
  End Sub
  ' the last row above belowRow whose cell in column c has a value; 1 when there is none
  Public Function LastValueRow(c, belowRow)
    Dim k, p, r, best: best = 1
    For Each k In vals.Keys
      p = Split(k, "|")
      r = CLng(p(0))
      If CLng(p(1)) = c And r < belowRow And r > best Then best = r
    Next
    LastValueRow = best
  End Function
  Public Property Get PrintArea()
    PrintArea = area
  End Property
  Public Property Let PrintArea(v)
    area = Replace(v, "'" & Name & "'!", "")
  End Property

  Public Function ValueAt(r, c)
    Dim k: k = FakeKey(r, c)
    If vals.Exists(k) Then ValueAt = vals.Item(k) Else ValueAt = Empty
  End Function
  Public Sub SetValueAt(r, c, v)
    Dim k: k = FakeKey(r, c)
    Dim fmt: fmt = ""
    If fmts.Exists(k) Then fmt = fmts.Item(k)
    Dim x: x = FakeCoerce(v, fmt)
    If vals.Exists(k) Then vals.Remove k
    If IsEmpty(x) Then Exit Sub
    If VarType(x) = 8 Then
      If x = "" Then Exit Sub
    End If
    vals.Add k, x
  End Sub
  Public Function FontAt(r, c, what)
    Dim k: k = FakeKey(r, c)
    Select Case what
      Case "name": If fname.Exists(k) Then FontAt = fname.Item(k) Else FontAt = "Calibri"
      Case "bold": If fbold.Exists(k) Then FontAt = fbold.Item(k) Else FontAt = False
      Case "color": If fcolor.Exists(k) Then FontAt = fcolor.Item(k) Else FontAt = 0
    End Select
  End Function
  Public Sub SetFontAt(r, c, what, v)
    Dim k: k = FakeKey(r, c)
    Select Case what
      Case "name": fname.Item(k) = v
      Case "bold": fbold.Item(k) = CBool(v)
      Case "color": fcolor.Item(k) = CDbl(v)
    End Select
  End Sub
  Public Function MergeOf(r, c)
    Dim k, p
    MergeOf = Empty
    For Each k In merges.Keys
      p = Split(k, "|")
      If r >= CLng(p(0)) And r <= CLng(p(2)) And c >= CLng(p(1)) And c <= CLng(p(3)) Then
        MergeOf = Array(CLng(p(0)), CLng(p(1)), CLng(p(2)), CLng(p(3)))
        Exit Function
      End If
    Next
  End Function
  Public Sub UnmergeArea(r1, c1, r2, c2)
    Dim k, p
    For Each k In merges.Keys
      p = Split(k, "|")
      If CLng(p(0)) <= r2 And CLng(p(2)) >= r1 And CLng(p(1)) <= c2 And CLng(p(3)) >= c1 Then merges.Remove k
    Next
  End Sub
  Public Sub ClearValues(r1, c1, r2, c2)
    Dim k, p
    For Each k In vals.Keys
      p = Split(k, "|")
      If CLng(p(0)) >= r1 And CLng(p(0)) <= r2 And CLng(p(1)) >= c1 And CLng(p(1)) <= c2 Then vals.Remove k
    Next
  End Sub
  Public Sub DeleteRows(r1, r2)
    Dim n: n = r2 - r1 + 1
    Dim d
    For Each d In Array(vals, fname, fbold, fcolor, fmts)
      ShiftCells d, r1, r2, n
    Next
    Dim k, p, fresh
    Set fresh = CreateObject("Scripting.Dictionary")
    For Each k In merges.Keys
      p = Split(k, "|")
      If CLng(p(2)) < r1 Then
        fresh.Item(k) = True
      ElseIf CLng(p(0)) > r2 Then
        fresh.Item((CLng(p(0)) - n) & "|" & p(1) & "|" & (CLng(p(2)) - n) & "|" & p(3)) = True
      End If
    Next
    Set merges = fresh
    Set fresh = CreateObject("Scripting.Dictionary")
    For Each k In breaks.Keys
      If k < r1 Then
        fresh.Item(k) = True
      ElseIf k > r2 Then
        fresh.Item(k - n) = True
      End If
    Next
    Set breaks = fresh
    ' the print area loses the deleted rows (rows above it move it up)
    Dim a: a = Split(Replace(area, "$", ""), ":")
    If UBound(a) = 1 Then
      Dim ta, tb, top, bottom
      ta = FakeParseRef(a(0)): tb = FakeParseRef(a(1))
      top = ta(0): bottom = tb(0)
      If r2 < top Then
        top = top - n: bottom = bottom - n
      ElseIf r1 <= bottom Then
        bottom = bottom - (Min2(r2, bottom) - Max2(r1, top) + 1)
        If r1 < top Then top = r1
      End If
      area = "$" & ColName(ta(1)) & "$" & top & ":$" & ColName(tb(1)) & "$" & bottom
    End If
  End Sub
  Private Sub ShiftCells(d, r1, r2, n)
    Dim k, p, r, keep: Set keep = CreateObject("Scripting.Dictionary")
    For Each k In d.Keys
      p = Split(k, "|")
      r = CLng(p(0))
      If r < r1 Then
        keep.Add k, d.Item(k)
      ElseIf r > r2 Then
        keep.Add FakeKey(r - n, p(1)), d.Item(k)
      End If
    Next
    d.RemoveAll
    For Each k In keep.Keys
      d.Add k, keep.Item(k)
    Next
  End Sub
  ' whole rows r1..r2 of this sheet onto dest from row top (values, fonts, formats, merges)
  Public Sub CopyRowsTo(r1, r2, dest, top)
    dest.ClearRowsAll top, top + (r2 - r1)
    Dim k, p, r
    For Each k In vals.Keys
      p = Split(k, "|"): r = CLng(p(0))
      If r >= r1 And r <= r2 Then dest.PutRaw "v", r - r1 + top, CLng(p(1)), vals.Item(k)
    Next
    For Each k In fname.Keys
      p = Split(k, "|"): r = CLng(p(0))
      If r >= r1 And r <= r2 Then dest.PutRaw "name", r - r1 + top, CLng(p(1)), fname.Item(k)
    Next
    For Each k In fbold.Keys
      p = Split(k, "|"): r = CLng(p(0))
      If r >= r1 And r <= r2 Then dest.PutRaw "bold", r - r1 + top, CLng(p(1)), fbold.Item(k)
    Next
    For Each k In fcolor.Keys
      p = Split(k, "|"): r = CLng(p(0))
      If r >= r1 And r <= r2 Then dest.PutRaw "color", r - r1 + top, CLng(p(1)), fcolor.Item(k)
    Next
    For Each k In fmts.Keys
      p = Split(k, "|"): r = CLng(p(0))
      If r >= r1 And r <= r2 Then dest.PutRaw "fmt", r - r1 + top, CLng(p(1)), fmts.Item(k)
    Next
    For Each k In merges.Keys
      p = Split(k, "|")
      If CLng(p(0)) >= r1 And CLng(p(2)) <= r2 Then
        dest.AddMerge CLng(p(0)) - r1 + top, CLng(p(1)), CLng(p(2)) - r1 + top, CLng(p(3))
      End If
    Next
  End Sub
  Public Sub ClearRowsAll(r1, r2)
    Dim d, k, p
    For Each d In Array(vals, fname, fbold, fcolor, fmts)
      For Each k In d.Keys
        p = Split(k, "|")
        If CLng(p(0)) >= r1 And CLng(p(0)) <= r2 Then d.Remove k
      Next
    Next
    UnmergeArea r1, 1, r2, FAKE_MAX_COL
  End Sub
  Public Sub PutRaw(what, r, c, v)
    Dim k: k = FakeKey(r, c)
    Select Case what
      Case "v": vals.Item(k) = v
      Case "name": fname.Item(k) = v
      Case "bold": fbold.Item(k) = v
      Case "color": fcolor.Item(k) = v
      Case "fmt": fmts.Item(k) = v
    End Select
  End Sub
  Public Function CloneSheet()
    Dim sh: Set sh = New FakeSheet
    sh.Name = Name: sh.Visible = Visible: sh.ProtectContents = ProtectContents
    Dim k, p
    For Each k In vals.Keys
      p = Split(k, "|"): sh.PutRaw "v", CLng(p(0)), CLng(p(1)), vals.Item(k)
    Next
    For Each k In fname.Keys
      p = Split(k, "|"): sh.PutRaw "name", CLng(p(0)), CLng(p(1)), fname.Item(k)
    Next
    For Each k In fbold.Keys
      p = Split(k, "|"): sh.PutRaw "bold", CLng(p(0)), CLng(p(1)), fbold.Item(k)
    Next
    For Each k In fcolor.Keys
      p = Split(k, "|"): sh.PutRaw "color", CLng(p(0)), CLng(p(1)), fcolor.Item(k)
    Next
    For Each k In fmts.Keys
      p = Split(k, "|"): sh.PutRaw "fmt", CLng(p(0)), CLng(p(1)), fmts.Item(k)
    Next
    For Each k In merges.Keys
      p = Split(k, "|"): sh.AddMerge CLng(p(0)), CLng(p(1)), CLng(p(2)), CLng(p(3))
    Next
    For Each k In breaks.Keys
      sh.LoadBreak k
    Next
    sh.PrintArea = area
    Dim i
    For i = 1 To shapeList.Count
      sh.Shapes.AddShape shapeList.Item(i).CloneTo(sh)
    Next
    Set CloneSheet = sh
  End Function
  Public Sub DumpTo(f)
    Dim ur: Set ur = UsedRange
    f.WriteLine Join(Array("sheet", Esc("" & Name), ur.Row, ur.Column, ur.Row + ur.Rows.Count - 1, ur.Column + ur.Columns.Count - 1), vbTab)
    Dim k, p, kt
    For Each k In vals.Keys
      p = Split(k, "|")
      kt = FakeKindText(vals.Item(k))
      f.WriteLine Join(Array("v", p(0), p(1), kt(0), Esc(kt(1))), vbTab)
    Next
    Dim seen: Set seen = CreateObject("Scripting.Dictionary")
    Dim d
    For Each d In Array(fname, fbold, fcolor)
      For Each k In d.Keys
        If Not seen.Exists(k) Then seen.Add k, True
      Next
    Next
    Dim nm, bd, co
    For Each k In seen.Keys
      p = Split(k, "|")
      nm = "": bd = "": co = ""
      If fname.Exists(k) Then nm = fname.Item(k)
      If fbold.Exists(k) Then
        If Not IsNull(fbold.Item(k)) Then bd = B(fbold.Item(k))
      End If
      If fcolor.Exists(k) Then co = FakeColorHex(fcolor.Item(k))
      f.WriteLine Join(Array("f", p(0), p(1), Esc(nm), bd, co), vbTab)
    Next
    For Each k In merges.Keys
      f.WriteLine "m" & vbTab & Replace(k, "|", vbTab)
    Next
    f.WriteLine "pa" & vbTab & area
    For Each k In breaks.Keys
      f.WriteLine "br" & vbTab & k
    Next
    Dim i, s
    For i = 1 To shapeList.Count
      Set s = shapeList.Item(i)
      f.WriteLine Join(Array("shape", Esc(s.Name), s.ShapeType, NumText(s.Top), NumText(s.Left)), vbTab)
    Next
  End Sub
End Class

Function Min2(a, b)
  If a < b Then Min2 = a Else Min2 = b
End Function

Function Max2(a, b)
  If a > b Then Max2 = a Else Max2 = b
End Function

Function ColName(n)
  Dim s, m: s = "": m = n
  Do While m > 0
    s = Chr(65 + ((m - 1) Mod 26)) & s
    m = (m - 1) \ 26
  Loop
  ColName = s
End Function

Class FakeRange
  Public Sheet
  Public Row
  Public Column
  Public LastRow
  Public LastColumn
  Public Sub Init(sh, r1, c1, r2, c2)
    Set Sheet = sh
    Row = r1: Column = c1: LastRow = r2: LastColumn = c2
  End Sub
  Public Property Get Rows()
    Set Rows = FakeCountOf(LastRow - Row + 1)
  End Property
  Public Property Get Columns()
    Set Columns = FakeCountOf(LastColumn - Column + 1)
  End Property
  Private Function IsOneCell()
    IsOneCell = (Row = LastRow And Column = LastColumn)
  End Function
  Public Property Get Value()
    fakeCalls = fakeCalls + 1
    If IsOneCell() Then
      Value = Sheet.ValueAt(Row, Column)
      Exit Property
    End If
    Dim a, r, c
    ReDim a(LastRow - Row + 1, LastColumn - Column + 1)
    For r = Row To LastRow
      For c = Column To LastColumn
        a(r - Row + 1, c - Column + 1) = Sheet.ValueAt(r, c)
      Next
    Next
    Value = a
  End Property
  Public Property Let Value(v)
    Dim r, c
    For r = Row To LastRow
      For c = Column To LastColumn
        Sheet.SetValueAt r, c, v
      Next
    Next
  End Property
  Public Property Get Text()
    Dim v: v = Sheet.ValueAt(Row, Column)
    If IsEmpty(v) Then Text = "" Else Text = CStr(v)
  End Property
  Public Property Get Font()
    fakeCalls = fakeCalls + 1
    Dim o: Set o = New FakeFont
    o.Init Me
    Set Font = o
  End Property
  ' True when every cell is merged, False when none is, Null when some are
  Public Property Get MergeCells()
    fakeCalls = fakeCalls + 1
    Dim r, c, n, m: n = 0: m = 0
    For r = Row To LastRow
      For c = Column To LastColumn
        m = m + 1
        If IsArray(Sheet.MergeOf(r, c)) Then n = n + 1
      Next
    Next
    If n = 0 Then
      MergeCells = False
    ElseIf n = m Then
      MergeCells = True
    Else
      MergeCells = Null
    End If
  End Property
  Public Property Get MergeArea()
    fakeCalls = fakeCalls + 1
    Dim m: m = Sheet.MergeOf(Row, Column)
    If IsArray(m) Then Set MergeArea = FakeRangeOf(Sheet, m(0), m(1), m(2), m(3)) Else Set MergeArea = Me
  End Property
  Public Function Cells(r, c)
    Set Cells = FakeRangeOf(Sheet, Row + r - 1, Column + c - 1, Row + r - 1, Column + c - 1)
  End Function
  Public Sub UnMerge()
    Sheet.UnmergeArea Row, Column, LastRow, LastColumn
  End Sub
  Public Sub Merge()
    Sheet.AddMerge Row, Column, LastRow, LastColumn
  End Sub
  Public Property Get Top()
    Top = (Row - 1) * FAKE_ROW_PT
  End Property
  ' End(xlUp) from below the data: the last row of this column with a value, else row 1
  Public Function EndAt(direction)
    If direction <> -4162 Then Err.Raise 5, "FakeRange", "only End(xlUp) is faked"
    Dim r: r = Sheet.LastValueRow(Column, Row)
    Set EndAt = FakeRangeOf(Sheet, r, Column, r, Column)
  End Function
  Public Sub Delete()
    If Column <> 1 Or LastColumn <> FAKE_MAX_COL Then Err.Raise 5, "FakeRange", "only whole rows are deleted"
    Sheet.DeleteRows Row, LastRow
  End Sub
  Public Sub ClearContents()
    Sheet.ClearValues Row, Column, LastRow, LastColumn
  End Sub
  Public Sub Copy(dest)
    If Column <> 1 Or LastColumn <> FAKE_MAX_COL Then Err.Raise 5, "FakeRange", "only whole rows are copied"
    Sheet.CopyRowsTo Row, LastRow, dest.Sheet, dest.Row
  End Sub
End Class

Class FakeFont
  Private rg
  Public Sub Init(r)
    Set rg = r
  End Sub
  Public Property Get Bold()
    Bold = Common("bold")
  End Property
  Public Property Let Bold(v)
    SetAll "bold", v
  End Property
  Public Property Get Color()
    Color = Common("color")
  End Property
  Public Property Let Color(v)
    SetAll "color", v
  End Property
  Public Property Get Name()
    Name = Common("name")
  End Property
  ' the value every cell of the range shares, or Null when they differ (or one cell is mixed)
  Private Function Common(what)
    fakeCalls = fakeCalls + 1
    Dim r, c, v, first, out: first = True
    out = Null
    For r = rg.Row To rg.LastRow
      For c = rg.Column To rg.LastColumn
        v = rg.Sheet.FontAt(r, c, what)
        If IsNull(v) Then
          Common = Null
          Exit Function
        End If
        If first Then
          out = v: first = False
        ElseIf v <> out Then
          Common = Null
          Exit Function
        End If
      Next
    Next
    Common = out
  End Function
  Public Property Let Name(v)
    SetAll "name", v
  End Property
  Private Sub SetAll(what, v)
    Dim r, c
    For r = rg.Row To rg.LastRow
      For c = rg.Column To rg.LastColumn
        rg.Sheet.SetFontAt r, c, what, v
      Next
    Next
  End Sub
End Class

Class FakeBreaks
  Private sh
  Public Sub Init(s)
    Set sh = s
  End Sub
  ' HPageBreaks.Add(cell): a break above the cell
  Public Sub Add(cell)
    sh.AddBreak cell.Row - 1
  End Sub
End Class

Class FakePageSetup
  Private sh
  Public Sub Init(s)
    Set sh = s
  End Sub
  Public Property Get PrintArea()
    PrintArea = sh.PrintArea
  End Property
  ' a print area containing REFUSE is refused, like Excel on a PC without a printer
  Public Property Let PrintArea(v)
    If InStr(v, "REFUSE") > 0 Then Err.Raise 1004, "FakePageSetup", "Unable to set the PrintArea property"
    sh.PrintArea = v
  End Property
End Class

Class FakeShapes
  Private items
  Private Sub Class_Initialize()
    Set items = CreateObject("Scripting.Dictionary")
  End Sub
  Public Property Get Count()
    Count = items.Count
  End Property
  Public Function Item(i)
    Dim a: a = items.Items
    Set Item = a(i - 1)
  End Function
  Public Sub AddShape(s)
    items.Add s.Id, s
  End Sub
  Public Sub RemoveShape(s)
    items.Remove s.Id
  End Sub
End Class

Class FakeShape
  Public Id
  Public Name
  Public ShapeType
  Public Top
  Public Left
  Public Visible
  Private sh
  Private Sub Class_Initialize()
    Id = FakeNewId()
  End Sub
  Public Sub SetSheet(s)
    Set sh = s
  End Sub
  Public Property Get TopLeftCell()
    Set TopLeftCell = FakeRangeOf(sh, Int(Top / FAKE_ROW_PT) + 1, Int(Left / FAKE_COL_PT) + 1, Int(Top / FAKE_ROW_PT) + 1, Int(Left / FAKE_COL_PT) + 1)
  End Property
  Public Sub Copy()
    Set fakeClip = Me
  End Sub
  Public Sub Delete()
    sh.Shapes.RemoveShape Me
  End Sub
  Public Function CloneTo(target)
    Dim s: Set s = New FakeShape
    s.Name = Name: s.ShapeType = ShapeType: s.Top = Top: s.Left = Left: s.Visible = Visible
    s.SetSheet target
    Set CloneTo = s
  End Function
End Class
