Attribute VB_Name = "modJisTransfer"
'作業標準転記用
Option Explicit

'---------------- 型定義(すべてここ。他の場所に置かない) ----------------

Public Type HeaderItem
    Name     As String      ' 項目名(ログ表示用)
    Keyword  As String      ' 旧書式を探すキーワード(|区切りで別名可)
    DestCell As String      ' 新書式の書き込み先セル番地(固定)。空欄なら転記しない
End Type

Public Type DetailBlock
    Name        As String   ' ブロック名(ログ表示用)
    Keyword     As String   ' 旧書式の見出しキーワード(|区切りで別名可)
    HasPhoto    As Boolean  ' 写真/図の回収対象か(TRANSFER_MODE=2のときのみ意味を持つ)
    NewColValue As String   ' 新書式側でデータを書く列(固定)
End Type

Private Type BlockRange
    Name     As String
    colFrom  As Long
    colTo    As Long
    HasPhoto As Boolean
    Found    As Boolean
End Type

'---------------- 設定(ここだけ直せばよい) ----------------

'--- 転記対象の選択(3本柱。起動フォームで選択) ---
' 直接Main_Transferを実行した場合は文字列のみ
Public g_DoText   As Boolean   ' 文字列(ステップ配置転記)
Public g_DoPhoto  As Boolean   ' 写真(旧書式の位置サイズ保持で丸ごと複製)
Public g_DoShape  As Boolean   ' 図(オートシェイプ等。同じく位置サイズ保持)
Public g_ModeSet  As Boolean   ' フォームから設定済みか

'--- 起動側ブックのテンプレートシート名(原紙) ---
Public Const SHEET_TPL As String = "作業標準"

'--- 出力先のシート名(自動命名。重複時は_2,_3...) ---
Public Const SHEET_OUTPUT_BASE As String = "転記結果"
Public Const SHEET_LOG_BASE    As String = "転記ログ"

'--- 旧書式ブックの対象シート判定 ---
Public Const OLD_SHEET_PREFIX  As String = ""
Public Const OLD_SHEET_EXCLUDE As String = "改訂履歴|RA|危険源分析例|目次|表紙"

'--- 新書式テンプレートの行範囲(実測値) ---
Public Const TPL_P1_ROW_FROM As Long = 1
Public Const TPL_P1_ROW_TO   As Long = 29
Public Const TPL_P2_ROW_FROM As Long = 30
Public Const TPL_P2_ROW_TO   As Long = 52
Public Const TPL_P1_ROWS As Long = TPL_P1_ROW_TO - TPL_P1_ROW_FROM + 1   ' =29
Public Const TPL_P2_ROWS As Long = TPL_P2_ROW_TO - TPL_P2_ROW_FROM + 1   ' =23

'--- テンプレートの記入例データを生成時に消すか ---
Public Const CLEAR_TEMPLATE_DATA As Boolean = True

'--- データ領域(ページブロック内の相対行)。この外には明細を書かない ---
Public Const DATA_START_ROW_P1 As Long = 11
Public Const DATA_END_ROW_P1   As Long = 27
Public Const DATA_START_ROW_P2 As Long = 4
Public Const DATA_END_ROW_P2   As Long = 22

'--- ステップ配置ルール ---
' 明細1件を書いたら次の明細まで何行進めるか。起動フォームで選択される。
' 直接Main_Transferを実行した場合の既定値は2(1行空け)
Public g_StepRowPitch As Long
Public Const NO_COL_NEW     As String = "B"  ' 新書式のNO列

'--- 明細の末尾異常対策 : 最後のNO行から許容する行数 ---
Public Const MAX_TRAILING_ROWS As Long = 10

'--- 写真枠(TRANSFER_MODE=2のときのみ使用) ---
Public Const PHOTO_ROWS     As Long = 8
Public Const PHOTO_COL_FROM As String = "K"
Public Const PHOTO_COL_TO   As String = "P"

'--- 未検出時にログへ記録する(明細行の消費はしない) ---
Public Const RESERVE_SLOT_ON_MISS As Boolean = True

'--- 値として採用してはいけないラベル語(ヘッダー値取得のガード) ---
Public Const EXTRA_LABEL_KEYWORDS As String = _
    "課長|組長|作業長|危険度レベル|品証|制定|改定|改訂|区分|工程|作業名|分類|ＮＯ|NO"

'---------------- モジュール内共有変数 ----------------
Private mwsOut      As Worksheet
Private mCurRow     As Long
Private mPageCount  As Long
Private mDataEndRow As Long
Private msLogSheet  As String

'--- AB分担時の新書式書き込み列(担当見出しを捕まえた時だけ使用) ---
' 新書式の作業手順欄C:E(3列)を、その行だけ結合解除して分割する
Public Const AB_NEW_COL_A_FROM As String = "C"   ' A担当の開始列
Public Const AB_NEW_COL_A_TO   As String = "D"   ' A担当の終端列
Public Const AB_NEW_COL_B_FROM As String = "E"   ' B担当の開始列
Public Const AB_NEW_COL_B_TO   As String = "E"   ' B担当の終端列

'---------------- 定義一覧 ----------------
'-----------------------------------------------------
' ヘッダー項目の定義一覧(原紙実測に基づく確定値)
' 原紙レイアウト : 6行目=ラベル行 / 7行目=値行
'  B6:C6=分類ＮＯ, D6=区分, E6=工程, F6=作業名,
'  G6:H6=危険度レベル, I6=制定(値はJ6), I7=改訂(値はJ7)
'-----------------------------------------------------
Public Function GetHeaderItems() As HeaderItem()
    Dim items() As HeaderItem
    ReDim items(1 To 7)
    '            項目名          旧キーワード                            新書式の書き込み先
    Call SetHeader(items(1), "分類No", "分類ＮＯ|分類Ｎ０|分類NO|分類N0|分類", "B7")
    Call SetHeader(items(2), "区分", "区分", "D7")
    Call SetHeader(items(3), "工程", "工程", "E7")
    Call SetHeader(items(4), "作業名", "作業名", "F7")
    Call SetHeader(items(5), "危険度レベル", "危険度レベル", "G7")
    Call SetHeader(items(6), "制定", "制定", "J6")
    Call SetHeader(items(7), "改定", "改定|改訂", "J7")
    GetHeaderItems = items
End Function

Private Sub SetHeader(ByRef itm As HeaderItem, ByVal sName As String, _
                      ByVal sKey As String, ByVal sDest As String)
    itm.Name = sName
    itm.Keyword = sKey
    itm.DestCell = sDest
End Sub

Public Function GetDetailBlocks() As DetailBlock()
    Dim items() As DetailBlock
    ReDim items(1 To 6)
    '             ブロック名     旧キーワード   写真   新データ列
    Call SetBlock(items(1), "作業手順", "作業手順", True, "C")
    Call SetBlock(items(2), "急所", "急所|成否", True, "F")
    Call SetBlock(items(3), "使用治工具", "使用治工具", True, "G")
    Call SetBlock(items(4), "判定基準", "判定基準", True, "H")
    Call SetBlock(items(5), "異常処置", "異常処置", True, "J")
    Call SetBlock(items(6), "備考", "備考", True, "K")
    GetDetailBlocks = items
End Function

Private Sub SetBlock(ByRef itm As DetailBlock, ByVal sName As String, ByVal sKey As String, _
                     ByVal bPhoto As Boolean, ByVal sColValue As String)
    itm.Name = sName
    itm.Keyword = sKey
    itm.HasPhoto = bPhoto
    itm.NewColValue = sColValue
End Sub

'-----------------------------------------------------
' 正規化 : 半角/全角スペースと類似空白文字を総当たりで除去。
' Chr()の単一コード比較は環境差で一致しないことが実データで
' 確認されたため、コードポイント直接比較の1文字ループとする
'-----------------------------------------------------
Public Function NormalizeForMatch(ByVal s As String) As String
    Dim i As Long
    Dim result As String
    Dim code As Long
    result = ""
    For i = 1 To Len(s)
        code = AscW(Mid(s, i, 1))
        If code < 0 Then code = code + 65536
        Select Case code
            Case 32, 12288, 160, 8192 To 8202, 8239, 8288, 65279, 9
                ' 空白系文字 : 除去
            Case Else
                result = result & Mid(s, i, 1)
        End Select
    Next i
    NormalizeForMatch = result
End Function

'-----------------------------------------------------
' 作業手順ブロック内の担当分担(複数人が同じ時間軸で作業する
' 書式)を検出する。
'
' 厳格化した判定方法 :
'  1. スキャン範囲を「最初の明細行(NO=1相当)の直前1?3行」に
'     限定する。ヘッダー領域(区分・工程等のラベル行)や、
'     捺印欄(組長・作業長)、ブロック見出し行そのもの
'     (ＮＯ・作業手順等)を拾わないようにするため
'  2. ブロック名やヘッダー項目のキーワードと一致する文字列は
'     候補から除外する(ＮＯ・作業手順・急所・使用治工具・
'     判定基準・異常処置・備考・分類No・区分・工程・作業名・
'     制定・改定等)
'  3. 候補文字列は3文字以上とする(1?2文字の記号的な文字列に
'     よる誤爆を防ぐ)
'-----------------------------------------------------
Private Function DetectAbHeaders(ByVal wsOldPage As Worksheet, _
                                 ByVal colFrom As Long, ByVal colTo As Long, _
                                 ByVal firstDetailRow As Long, _
                                 ByRef colA As Long, ByRef colB As Long, _
                                 ByRef nameA As String, ByRef nameB As String) As Boolean
    Dim r As Long, c As Long
    Dim sVal As String
    Dim candCols As New Collection
    Dim candNames As New Collection
    Dim scanRowFrom As Long, scanRowTo As Long
    Dim sExclude As String

    colA = 0: colB = 0

    ' スキャン範囲 : 作業手順ブロックの見出し行を特定し、その直後1行のみとする。
    ' 担当名(フォークマン/誘導者等)は必ずブロック見出し(「作業手順」等)の
    ' 直下1行にあり、区分・工程などヘッダー領域の値を誤って
    ' 拾わないようにするため、範囲を最小限に絞る
    Dim headerRowFound As Range
    Set headerRowFound = FindKeywordNormalized( _
        wsOldPage.Range(wsOldPage.Cells(1, colFrom), wsOldPage.Cells(firstDetailRow - 1, colTo)), _
        "作業手順")
    If headerRowFound Is Nothing Then Exit Function

    scanRowFrom = headerRowFound.Row + 1
    scanRowTo = scanRowFrom
    If scanRowTo >= firstDetailRow Then Exit Function   ' 見出し直後が既に明細行なら担当名欄は無い

    ' 除外語 : ブロック名・ヘッダー項目名など、担当者名ではない
    ' 見出し文言をあらかじめ除外する
    sExclude = "|ＮＯ|NO|作業手順|急所|成否|使用治工具|判定基準|異常処置|備考|" & _
               "分類No|分類|区分|工程|作業名|危険度レベル|制定|改定|改訂|" & _
               "課長|組長|作業長|品証|"

    Call DebugLog("    [担当分担検索] 検索範囲=" & wsOldPage.Cells(scanRowFrom, colFrom).Address(False, False) & _
                  ":" & wsOldPage.Cells(scanRowTo, colTo).Address(False, False), True)

    For r = scanRowFrom To scanRowTo
        Set candCols = New Collection
        Set candNames = New Collection

        For c = colFrom To colTo
            sVal = Trim(CStr(wsOldPage.Cells(r, c).value))
            If Len(sVal) >= 3 And Len(sVal) <= 20 And Not IsNumeric(sVal) And Not IsDate(sVal) Then
                If InStr(sExclude, "|" & NormalizeForMatch(sVal) & "|") = 0 Then
                    candCols.Add c
                    candNames.Add sVal
                End If
            End If
        Next c

        If candCols.count >= 2 Then
            colA = candCols(1)
            nameA = candNames(1)
            colB = candCols(2)
            nameB = candNames(2)
            Call DebugLog("      担当見出し発見(行" & r & ") : " & _
                          wsOldPage.Cells(r, colA).Address(False, False) & "=[" & nameA & "] / " & _
                          wsOldPage.Cells(r, colB).Address(False, False) & "=[" & nameB & "]", True)
            Exit For
        End If
    Next r

    DetectAbHeaders = (colA > 0 And colB > 0 And colB > colA)
    Call DebugLog("    [担当分担結果] colA=" & colA & " colB=" & colB & " 判定=" & DetectAbHeaders, True)
End Function

'---------------- メイン処理 ----------------
Public Sub Main_Transfer()
    Dim wbOld As Workbook
    Dim colPages As Collection
    Dim P As Long
    Dim pp As Long
    Dim sPath As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
 
    If Not g_ModeSet Then
        If g_StepRowPitch < 1 Then g_StepRowPitch = 2   ' 未設定なら1行空け相当
        g_DoText = True: g_DoPhoto = False: g_DoShape = False
    End If
    
    Call ResetDebugLog
    Call DebugLog("=== Main_Transfer 開始 (文字列=" & g_DoText & _
                  " 写真=" & g_DoPhoto & " 図=" & g_DoShape & _
                  " 行間隔=" & (g_StepRowPitch - 1) & "行空け) ===", True)

    sPath = Application.GetOpenFilename( _
            "Excelブック,*.xls;*.xlsx;*.xlsm", , "旧書式ブックを選択してください")
    If sPath = "False" Then
        Call DebugLog("旧書式ブック選択がキャンセルされました。処理中断。", True)
        GoTo Finalize
    End If
    Call DebugLog("旧書式ブック選択: " & sPath, True)
    Set wbOld = Workbooks.Open(sPath, ReadOnly:=True)

    Set colPages = GetOldPageSheets(wbOld)
    Call DebugLog("対象ページシート数: " & colPages.count, True)
    If colPages.count = 0 Then
        MsgBox "旧書式ブック内に対象シートが見つかりません。", vbExclamation
        GoTo Finalize
    End If
    For pp = 1 To colPages.count
        Call DebugLog("  " & pp & "枚目 = シート[" & colPages(pp).Name & "]", True)
    Next pp

    '--- 原紙の健全性チェック(主要ラベルの存在確認) ---
    If Not ValidateTemplate() Then
        MsgBox "原紙シート[" & SHEET_TPL & "]のレイアウトが想定と異なります。" & vbCrLf & _
               "原紙が破損しているか、別のシートに差し替わっている可能性があります。" & vbCrLf & _
               "詳細はDebugLogを確認してください。", vbCritical
        GoTo Finalize
    End If

    Call CreateOutputSheet
    Call DebugLog("出力シート生成: " & mwsOut.Name & " / 明細カーソル初期=" & mCurRow & _
                  " / 1枚目データ終端=" & mDataEndRow, True)

    Call InitLogSheet
    Call DebugLog("ログシート生成: " & msLogSheet, True)

    For P = 1 To colPages.count
        Call DebugLog("--- 旧書式 " & P & "枚目[" & colPages(P).Name & "] スキャン開始 ---", True)
        Call ScanAndPlace(colPages(P), P)
        Call DebugLog("--- 旧書式 " & P & "枚目 終了(カーソル=" & mCurRow & _
                      " / 新書式ページ=" & mPageCount & ") ---", True)
    Next P

    Call DebugLog("=== Main_Transfer 正常終了 : 新書式ページ数=" & mPageCount & " ===", True)

    MsgBox "転記が完了しました。" & vbCrLf & _
           "旧書式ページ数: " & colPages.count & vbCrLf & _
           "新書式ページ数: " & mPageCount & vbCrLf & _
           "出力シート: " & mwsOut.Name & vbCrLf & _
           "ログシート: " & msLogSheet, vbInformation

Finalize:
    If Not wbOld Is Nothing Then wbOld.Close SaveChanges:=False
    Set mwsOut = Nothing
    Application.ScreenUpdating = True
    Call CloseDebugLog
    Exit Sub

ErrHandler:
    ' 重要 : DebugLogを呼ぶとErrがクリアされるため、先に変数へ退避する
    errNum = Err.Number
    errDesc = Err.Description
    Call DebugLog("!!! エラー発生 : 番号=" & errNum & " / 内容=" & errDesc, True)
    MsgBox "エラーが発生しました。" & vbCrLf & _
           "番号: " & errNum & vbCrLf & _
           "内容: " & errDesc & vbCrLf & _
           "詳細はDebugLogファイルを確認してください。", vbCritical
    Resume Finalize
End Sub

'-----------------------------------------------------
' 旧書式ブックから対象ページシートを収集する(除外リスト対応)。
' シートの並び順は、ブック内の見た目の順序ではなく、各シート内の
' 「全○ページ中△ページ」という表記から実際のページ番号を読み取り、
' その番号順に並べ替える(ブック内のシート順が実際のページ順と
' 一致しない実データが確認されたため)
'-----------------------------------------------------
Public Function GetOldPageSheets(ByVal wbOld As Workbook) As Collection
    Dim col As New Collection
    Dim ws As Worksheet
    Dim vExclude As Variant
    Dim k As Long
    Dim bExcluded As Boolean
    Dim wsArr() As Worksheet
    Dim pageNoArr() As Long
    Dim cnt As Long
    Dim i As Long, j As Long
    Dim tmpWs As Worksheet
    Dim tmpNo As Long

    vExclude = Split(OLD_SHEET_EXCLUDE, "|")
    cnt = 0
    ReDim wsArr(1 To wbOld.Worksheets.count)
    ReDim pageNoArr(1 To wbOld.Worksheets.count)

    For Each ws In wbOld.Worksheets
        If ws.visible = xlSheetVisible Then
            bExcluded = False
            For k = LBound(vExclude) To UBound(vExclude)
                If CStr(vExclude(k)) <> "" Then
                    If ws.Name = CStr(vExclude(k)) _
                       Or left(ws.Name, Len(CStr(vExclude(k)))) = CStr(vExclude(k)) Then
                        bExcluded = True
                        Exit For
                    End If
                End If
            Next k
            If Not bExcluded Then
                If OLD_SHEET_PREFIX = "" Then
                    cnt = cnt + 1
                    Set wsArr(cnt) = ws
                    pageNoArr(cnt) = GetPageNumberFromSheet(ws, cnt)
                ElseIf left(ws.Name, Len(OLD_SHEET_PREFIX)) = OLD_SHEET_PREFIX Then
                    cnt = cnt + 1
                    Set wsArr(cnt) = ws
                    pageNoArr(cnt) = GetPageNumberFromSheet(ws, cnt)
                End If
            End If
        End If
    Next ws

    ' ページ番号の昇順で並べ替え(単純選択ソート)
    For i = 1 To cnt - 1
        For j = i + 1 To cnt
            If pageNoArr(j) < pageNoArr(i) Then
                tmpNo = pageNoArr(i): pageNoArr(i) = pageNoArr(j): pageNoArr(j) = tmpNo
                Set tmpWs = wsArr(i): Set wsArr(i) = wsArr(j): Set wsArr(j) = tmpWs
            End If
        Next j
    Next i

    For i = 1 To cnt
        col.Add wsArr(i)
        Call DebugLog("  シート順序確定 : " & i & "番目 = [" & wsArr(i).Name & _
                      "] (検出ページ番号=" & pageNoArr(i) & ")", True)
    Next i

    Set GetOldPageSheets = col
End Function

'-----------------------------------------------------
' シート内の「全○ページ中△ページ」という表記からページ番号(△)を
' 読み取る。見つからない場合はブック内の並び順(fallbackOrder)を
' そのまま使う(表記が無い旧書式にも対応するため)
'-----------------------------------------------------
Private Function GetPageNumberFromSheet(ByVal ws As Worksheet, ByVal fallbackOrder As Long) As Long
    Dim rngHit As Range
    Dim sVal As String
    Dim posNaka As Long
    Dim posPage As Long
    Dim sNum As String
    Dim i As Long
    Dim ch As String

    Set rngHit = FindKeywordNormalized(ws.UsedRange, "ページ中")
    If rngHit Is Nothing Then
        GetPageNumberFromSheet = fallbackOrder
        Exit Function
    End If

    sVal = NormalizeForMatch(CStr(rngHit.value))
    posNaka = InStr(sVal, "ページ中")
    If posNaka = 0 Then
        GetPageNumberFromSheet = fallbackOrder
        Exit Function
    End If

    ' 「ページ中」より後ろの部分から、最初に現れる数字の並びを取り出す
    sNum = ""
    For i = posNaka + Len("ページ中") To Len(sVal)
        ch = Mid(sVal, i, 1)
        If (ch >= "0" And ch <= "9") Or (ch >= "０" And ch <= "９") Then
            If ch >= "０" And ch <= "９" Then
                ch = Chr(Asc("0") + AscW(ch) - AscW("０"))
            End If
            sNum = sNum & ch
        ElseIf sNum <> "" Then
            Exit For
        End If
    Next i

    If sNum <> "" And IsNumeric(sNum) Then
        GetPageNumberFromSheet = CLng(sNum)
    Else
        GetPageNumberFromSheet = fallbackOrder
    End If
End Function

'-----------------------------------------------------
' 出力シートを生成する。
'  - 原紙は非表示運用を想定 : コピーは可視状態を引き継ぐため、
'    出力シートを明示的に表示化する(これをしないと非表示の
'    まま生成され、Rows.Delete等もエラーになる)
'  - 原紙はProtectで書き込み禁止(コピー先はUnprotect)
'  - AB担当見出しの書き込み済み状態をリセット(再実行対応)
'-----------------------------------------------------
Public Sub CreateOutputSheet()
    Dim lastRow As Long
    Dim wsTpl As Worksheet

    Set wsTpl = ThisWorkbook.Worksheets(SHEET_TPL)

    wsTpl.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count)
    Set mwsOut = ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count)
    mwsOut.Name = GetUniqueSheetName(SHEET_OUTPUT_BASE)

    ' 非表示の原紙からコピーすると出力も非表示になるため、必ず表示化する
    If mwsOut.visible <> xlSheetVisible Then
        mwsOut.visible = xlSheetVisible
        Call DebugLog("出力シートを表示状態にしました(原紙の非表示を引き継いでいたため)", True)
    End If

    ' コピーで引き継がれた保護を解除する(出力シートは加工が必要)
    If mwsOut.ProtectContents Then
        mwsOut.Unprotect
    End If

    ' 原紙を書き込み禁止にする(既に保護済みなら何もしない)
    If Not wsTpl.ProtectContents Then
        wsTpl.Protect
        Call DebugLog("原紙シート[" & SHEET_TPL & "]を保護しました(書き込み禁止)", True)
    End If

    lastRow = mwsOut.UsedRange.rows.count + mwsOut.UsedRange.Row - 1
    If lastRow > TPL_P1_ROWS Then
        mwsOut.rows((TPL_P1_ROWS + 1) & ":" & lastRow).Delete
    End If

    mPageCount = 1
    mCurRow = DATA_START_ROW_P1
    mDataEndRow = DATA_END_ROW_P1

    If CLEAR_TEMPLATE_DATA Then Call ClearDataArea(mCurRow, mDataEndRow)
End Sub

Public Function GetNewPageStartRow(ByVal P As Long) As Long
    If P <= 1 Then
        GetNewPageStartRow = 1
    Else
        GetNewPageStartRow = TPL_P1_ROWS + (P - 2) * TPL_P2_ROWS + 1
    End If
End Function

Public Sub EnsureSpace(ByVal rowsNeeded As Long)
    Dim wsTpl As Worksheet
    Dim pageTop As Long

    If mCurRow + rowsNeeded - 1 <= mDataEndRow Then Exit Sub

    Set wsTpl = ThisWorkbook.Worksheets(SHEET_TPL)
    pageTop = GetNewPageStartRow(mPageCount + 1)

    wsTpl.rows(TPL_P2_ROW_FROM & ":" & TPL_P2_ROW_TO).Copy _
        Destination:=mwsOut.rows(pageTop)
    mwsOut.HPageBreaks.Add Before:=mwsOut.Cells(pageTop, 1)

    mPageCount = mPageCount + 1
    mCurRow = pageTop + DATA_START_ROW_P2 - 1
    mDataEndRow = pageTop + DATA_END_ROW_P2 - 1

    If CLEAR_TEMPLATE_DATA Then Call ClearDataArea(mCurRow, mDataEndRow)

    Call DebugLog("[ページ追加] " & mPageCount & "枚目 : 貼付先=" & pageTop & _
                  " / 新カーソル=" & mCurRow & " / 新データ終端=" & mDataEndRow, True)
    Call WriteLog(0, "(システム)", mPageCount & "枚目を自動追加", "", mCurRow)
End Sub

Public Function GetUniqueSheetName(ByVal sBase As String) As String
    Dim sName As String
    Dim n As Long
    Dim ws As Worksheet
    Dim bExists As Boolean

    sName = sBase
    n = 1
    Do
        bExists = False
        For Each ws In ThisWorkbook.Worksheets
            If ws.Name = sName Then
                bExists = True
                Exit For
            End If
        Next ws
        If Not bExists Then Exit Do
        n = n + 1
        sName = sBase & "_" & n
    Loop
    GetUniqueSheetName = sName
End Function

'-----------------------------------------------------
' 原紙の健全性チェック。
' 主要ラベルが定位置に存在するかを確認し、1つでも欠けていれば
' Falseを返す(破損した原紙からの量産事故を防ぐ)
'-----------------------------------------------------
Public Function ValidateTemplate() As Boolean
    Dim wsTpl As Worksheet
    Dim ok As Boolean

    On Error Resume Next
    Set wsTpl = ThisWorkbook.Worksheets(SHEET_TPL)
    On Error GoTo 0

    If wsTpl Is Nothing Then
        Call DebugLog("[原紙検証NG] シート[" & SHEET_TPL & "]が存在しません", True)
        ValidateTemplate = False
        Exit Function
    End If

    ok = True
    ok = ok And CheckLabel(wsTpl, "B6", "分類ＮＯ")
    ok = ok And CheckLabel(wsTpl, "D6", "区分")
    ok = ok And CheckLabel(wsTpl, "E6", "工程")
    ok = ok And CheckLabel(wsTpl, "F6", "作業名")
    ok = ok And CheckLabel(wsTpl, "I6", "制定")
    ok = ok And CheckLabel(wsTpl, "B8", "ＮＯ")
    ok = ok And CheckLabel(wsTpl, "C8", "作業手順")

    If ok Then Call DebugLog("[原紙検証OK] 主要ラベルすべて正常", True)
    ValidateTemplate = ok
End Function

Private Function CheckLabel(ByVal ws As Worksheet, ByVal sAddr As String, _
                            ByVal sExpected As String) As Boolean
    Dim sActual As String
    sActual = NormalizeForMatch(CStr(ws.Range(sAddr).value))
    If InStr(sActual, NormalizeForMatch(sExpected)) > 0 Then
        CheckLabel = True
    Else
        Call DebugLog("[原紙検証NG] " & sAddr & " に[" & sExpected & "]が見つかりません" & _
                      "(実際=[" & sActual & "])", True)
        CheckLabel = False
    End If
End Function

'-----------------------------------------------------
' データ領域から記入例(文字と図形)を消す。罫線と書式は残る。
' 図形はコメント以外すべて削除する(画像限定だとテンプレ由来の
' オートシェイプがページ複製のたびに増殖するため)
'-----------------------------------------------------
Private Sub ClearDataArea(ByVal rowFrom As Long, ByVal rowTo As Long)
    Dim shp As Shape
    Dim i As Long

    mwsOut.rows(rowFrom & ":" & rowTo).ClearContents

    For i = mwsOut.Shapes.count To 1 Step -1
        Set shp = mwsOut.Shapes(i)
        If shp.Type <> msoComment Then
            If shp.TopLeftCell.Row >= rowFrom And shp.TopLeftCell.Row <= rowTo Then
                shp.Delete
            End If
        End If
    Next i
End Sub

'-----------------------------------------------------
' 旧書式の1シート分を処理する(3本柱)。
'  文字列 : ヘッダー(1枚目のみ) + 明細のステップ配置転記
'  写真/図 : 旧書式での位置サイズを保持したまま、出力シートの
'            対応ページブロックへ丸ごと複製する
'-----------------------------------------------------
Public Sub ScanAndPlace(ByVal wsOldPage As Worksheet, ByVal oldP As Long)
    Dim hitems() As HeaderItem
    Dim i As Long

    Call DebugLog("[ScanAndPlace診断] シート[" & wsOldPage.Name & "] oldP=" & oldP & _
                  " g_DoText=" & g_DoText & " g_DoPhoto=" & g_DoPhoto & " g_DoShape=" & g_DoShape, True)

    If g_DoText Then
        If oldP = 1 Then
            Call DebugLog("[ScanAndPlace診断] ヘッダー処理ブロックに入りました", True)
            hitems = GetHeaderItems()
            Call DebugLog("[ScanAndPlace診断] GetHeaderItems戻り値 : LBound=" & LBound(hitems) & _
                          " UBound=" & UBound(hitems), True)
            For i = LBound(hitems) To UBound(hitems)
                Call DebugLog("[ScanAndPlace診断] PlaceHeaderText呼び出し前 : i=" & i & _
                              " Name=" & hitems(i).Name, True)
                Call PlaceHeaderText(wsOldPage, hitems(i), oldP)
            Next i
        Else
            Call DebugLog("[ScanAndPlace診断] oldP<>1のためヘッダー処理をスキップ", True)
        End If
        Call ScanDetailRows(wsOldPage, oldP)
    Else
        Call DebugLog("[ScanAndPlace診断] g_DoText=Falseのため文字列処理を全スキップ", True)
    End If

    If g_DoPhoto Or g_DoShape Then
        Call CopyShapesKeepLayout(wsOldPage, oldP)
    End If
End Sub

'-----------------------------------------------------
' ヘッダー項目の転記(固定セル方式)
'  1. 旧書式からキーワードを探し、値を取得する
'  2. 制定/改定の場合は西暦形式(yyyy/m/d)へ変換する
'  3. 定義されたDestCell(新書式の固定セル)へ書く
'  4. フォントはMeiryo UIを適用し、太字/文字色は転記元から引き継ぐ
'-----------------------------------------------------
Private Sub PlaceHeaderText(ByVal wsOldPage As Worksheet, _
                            ByRef itm As HeaderItem, ByVal oldP As Long)
    Dim rngHitOld As Range
    Dim rngDest As Range
    Dim sValue As String
    Dim sConverted As String

    If itm.DestCell = "" Then Exit Sub

    ' 診断ログ : A2セルの実際の状態を直接確認する
    Call DebugLog("  [A2直接確認] シート[" & wsOldPage.Name & "] A2の値=[" & _
                  CStr(wsOldPage.Range("A2").value) & "] " & _
                  "A2結合=" & wsOldPage.Range("A2").MergeCells & " " & _
                  "A1の値=[" & CStr(wsOldPage.Range("A1").value) & "]", True)

    ' UsedRangeがA列を含まない実データが確認されたため、
    ' UsedRangeに頼らず固定範囲(A1:Z100)で検索する
    Set rngHitOld = FindKeywordNormalized(wsOldPage.Range("A1:Z100"), itm.Keyword)

    ' 診断ログ : 検索結果を確認する(IIfは両分岐を評価するため使わない)
    If rngHitOld Is Nothing Then
        Call DebugLog("  [検索実行確認] " & itm.Name & " キーワード=[" & itm.Keyword & "] 結果=未検出", True)
    Else
        Call DebugLog("  [検索実行確認] " & itm.Name & " キーワード=[" & itm.Keyword & "] 結果=" & _
                      rngHitOld.Address(False, False), True)
    End If

    If rngHitOld Is Nothing Then
        Call DebugLog("[ヘッダー] " & itm.Name & " : 旧書式で未検出のためスキップ", True)
        Call WriteLog(oldP, itm.Name, "未検出のためスキップ", "", 0)
        Exit Sub
    End If

    sValue = GetAdjacentValue(rngHitOld, itm.Keyword)
    If sValue = "" Then
        Call DebugLog("[ヘッダー] " & itm.Name & " : キーワードは有るがデータ空欄", True)
        Call WriteLog(oldP, itm.Name, "キーワードは有るがデータ空欄", _
                      wsOldPage.Name & "!" & rngHitOld.Address(False, False), 0)
        Exit Sub
    End If

    If itm.Name = "制定" Or itm.Name = "改定" Then
        sConverted = ConvertToSeireki(sValue)
        If sConverted <> sValue Then
            Call DebugLog("[西暦変換] " & itm.Name & " : [" & sValue & "] -> [" & sConverted & "]", True)
        End If
        sValue = sConverted
    End If

    Set rngDest = mwsOut.Range(itm.DestCell)
    If rngDest.MergeCells Then Set rngDest = rngDest.mergeArea.Cells(1, 1)
    rngDest.value = sValue
    Call ApplySourceFont(rngHitOld, rngDest)

    Call DebugLog("[ヘッダー転記OK] " & itm.Name & " : 値=[" & sValue & "] -> " & itm.DestCell, True)
    Call WriteLog(oldP, itm.Name, "転記成功", _
                  wsOldPage.Name & "!" & rngHitOld.Address(False, False), rngDest.Row)
End Sub

'-----------------------------------------------------
' 正規化一致でキーワードを探す
'  単セル一致(結合セル含む)を最優先。単セル一致が1件も無い場合のみ、
'  右方向に値が連続するセルの連結(「急」「所」の分割見出し対応)で
'  フォールバック判定する。複数ヒット時は最も左の列を採用
'-----------------------------------------------------
Public Function FindKeywordNormalized(ByVal rngScan As Range, ByVal sKeys As String) As Range
    Const PAIR_SPAN As Long = 5

    Dim c As Range
    Dim vKeys As Variant
    Dim k As Long, n As Long
    Dim sNormKey As String
    Dim sNormCell As String
    Dim sNormJoin As String
    Dim rngBestSingle As Range
    Dim rngBestJoin As Range
    Dim bHitSingle As Boolean
    Dim bHitJoin As Boolean

    vKeys = Split(sKeys, "|")

    For Each c In rngScan.Cells
        If Not IsEmpty(c.value) Then
            sNormCell = NormalizeForMatch(CStr(c.value))

            bHitSingle = False
            For k = LBound(vKeys) To UBound(vKeys)
                sNormKey = NormalizeForMatch(CStr(vKeys(k)))
                If sNormKey <> "" Then
                    If InStr(sNormCell, sNormKey) > 0 Then
                        bHitSingle = True
                        Exit For
                    End If
                End If
            Next k

            If bHitSingle Then
                If rngBestSingle Is Nothing Then
                    Set rngBestSingle = c
                ElseIf c.Column < rngBestSingle.Column Then
                    Set rngBestSingle = c
                End If
            Else
                sNormJoin = sNormCell
                On Error Resume Next
                For n = 1 To PAIR_SPAN
                    If IsEmpty(c.Offset(0, n).value) Then Exit For
                    sNormJoin = sNormJoin & NormalizeForMatch(CStr(c.Offset(0, n).value))
                Next n
                On Error GoTo 0

                bHitJoin = False
                For k = LBound(vKeys) To UBound(vKeys)
                    sNormKey = NormalizeForMatch(CStr(vKeys(k)))
                    If sNormKey <> "" Then
                        If InStr(sNormJoin, sNormKey) > 0 Then
                            bHitJoin = True
                            Exit For
                        End If
                    End If
                Next k

                If bHitJoin Then
                    If rngBestJoin Is Nothing Then
                        Set rngBestJoin = c
                    ElseIf c.Column < rngBestJoin.Column Then
                        Set rngBestJoin = c
                    End If
                End If
            End If
        End If
    Next c

    If Not rngBestSingle Is Nothing Then
        Set FindKeywordNormalized = rngBestSingle
    Else
        Set FindKeywordNormalized = rngBestJoin
    End If
End Function

'-----------------------------------------------------
' キーワードセル周辺からデータ文字列を取得(ヘッダー項目用)
' 優先順位 : 右隣 - 真下 - 同一セル切出 - 右下
' ガード : ラベル語 / 未記入日付プレースホルダは採用しない
'-----------------------------------------------------
Public Function GetAdjacentValue(ByVal rngHit As Range, ByVal sKeys As String) As String
    Dim rngBase As Range
    Dim rngNext As Range
    Dim sSelf As String
    Dim sWork As String
    Dim sCand As String
    Dim pos As Long
    Dim vKeys As Variant
    Dim k As Long

    If rngHit.MergeCells Then
        Set rngBase = rngHit.mergeArea
    Else
        Set rngBase = rngHit
    End If

    ' 1. 右隣
    Set rngNext = rngBase.Cells(1, rngBase.Columns.count).Offset(0, 1)
    If rngNext.MergeCells Then Set rngNext = rngNext.mergeArea.Cells(1, 1)
    sCand = Trim(CStr(rngNext.value))
    If sCand <> "" And Not IsLabelLikeText(sCand) And Not IsBlankDatePlaceholder(sCand) Then
        GetAdjacentValue = sCand
        Exit Function
    End If

    ' 2. 真下
    Set rngNext = rngBase.Cells(rngBase.rows.count, 1).Offset(1, 0)
    If rngNext.MergeCells Then Set rngNext = rngNext.mergeArea.Cells(1, 1)
    sCand = Trim(CStr(rngNext.value))
    If sCand <> "" And Not IsLabelLikeText(sCand) And Not IsBlankDatePlaceholder(sCand) Then
        GetAdjacentValue = sCand
        Exit Function
    End If

    ' 3. 同一セル内切出(長い別名から順に試す)
    sSelf = Trim(CStr(rngHit.value))
    vKeys = Split(sKeys, "|")
    For k = LBound(vKeys) To UBound(vKeys)
        pos = InStr(sSelf, CStr(vKeys(k)))
        If pos > 0 Then
            sWork = Mid(sSelf, pos + Len(CStr(vKeys(k))))
            Do While Len(sWork) > 0 And InStr(":： 　", left(sWork, 1)) > 0
                sWork = Mid(sWork, 2)
            Loop
            sWork = Trim(sWork)
            If sWork <> "" And Not IsBlankDatePlaceholder(sWork) Then
                GetAdjacentValue = sWork
                Exit Function
            End If
            Exit For
        End If
    Next k

    ' 4. 右下
    Set rngNext = rngBase.Cells(rngBase.rows.count, rngBase.Columns.count).Offset(1, 1)
    If rngNext.MergeCells Then Set rngNext = rngNext.mergeArea.Cells(1, 1)
    sCand = Trim(CStr(rngNext.value))
    If Not IsLabelLikeText(sCand) And Not IsBlankDatePlaceholder(sCand) Then
        GetAdjacentValue = sCand
    End If
End Function

'-----------------------------------------------------
' ラベル語判定(ヘッダー別名 + ブロック別名 + 追加語で始まるか)
'-----------------------------------------------------
Public Function IsLabelLikeText(ByVal sVal As String) As Boolean
    Dim sNorm As String
    Dim sAll As String
    Dim sKey As String
    Dim vKeys As Variant
    Dim k As Long
    Dim hitems() As HeaderItem
    Dim blocks() As DetailBlock
    Dim i As Long

    sNorm = NormalizeForMatch(sVal)
    If sNorm = "" Then Exit Function

    hitems = GetHeaderItems()
    For i = LBound(hitems) To UBound(hitems)
        sAll = sAll & "|" & hitems(i).Keyword
    Next i
    blocks = GetDetailBlocks()
    For i = LBound(blocks) To UBound(blocks)
        sAll = sAll & "|" & blocks(i).Keyword
    Next i
    sAll = sAll & "|" & EXTRA_LABEL_KEYWORDS

    vKeys = Split(sAll, "|")
    For k = LBound(vKeys) To UBound(vKeys)
        sKey = NormalizeForMatch(CStr(vKeys(k)))
        If Len(sKey) >= 2 Then
            If left(sNorm, Len(sKey)) = sKey Then
                IsLabelLikeText = True
                Exit Function
            End If
        End If
    Next k
End Function

'-----------------------------------------------------
' 和暦/混在形式の日付文字列を西暦形式(yyyy/m/d)へ変換する。
' 対応形式 :
'  「H19年8月16日」「平成19年8月16日」 -> 2007/8/16
'  「R3年5月1日」 「令和3年5月1日」   -> 2021/5/1
'  「S60年1月1日」「昭和60年1月1日」  -> 1985/1/1
'  「2007年8月16日」(4桁西暦+年月日)   -> 2007/8/16
'  「2024/7/4」等の日付値/西暦表記     -> そのままyyyy/m/dに整形
'  年号なしの2桁以下の年 :
'    12以下 -> 令和と推定 (例「6年4月1日」  -> 2024/4/1)
'    13以上 -> 平成と推定 (例「18年10月17日」-> 2006/10/17)
'    ※閾値ルール。推定した場合はDebugLogに根拠を記録する
' 変換できない場合は元の文字列をそのまま返す(データを失わない)
'-----------------------------------------------------
Public Function ConvertToSeireki(ByVal sVal As String) As String

    Dim sNorm As String
    Dim yy As Long, mm As Long, dd As Long
    Dim posY As Long, posM As Long, posD As Long
    Dim sYear As String, sMonth As String, sDay As String
    Dim baseYear As Long
    Dim i As Long
    Dim ch As String
    Dim sGuessNote As String

    ConvertToSeireki = sVal

    ' IsDateショートカットは「年」を含まない値に限定する。
    ' 「30年6月17日」等はIsDateがTrueになりCDateが2030年と
    ' 誤解釈するため、年月日を含む文字列は必ず下の和暦解析へ回す
    If InStr(sVal, "年") = 0 Then
        If IsDate(sVal) Then
            ConvertToSeireki = Format(CDate(sVal), "yyyy年m月d日")
            Exit Function
        End If
    End If

    sNorm = NormalizeForMatch(sVal)
    If sNorm = "" Then Exit Function

    ' 全角数字を半角へ
    Dim sHankaku As String
    sHankaku = ""
    For i = 1 To Len(sNorm)
        ch = Mid(sNorm, i, 1)
        If ch >= "０" And ch <= "９" Then
            sHankaku = sHankaku & Chr(Asc("0") + AscW(ch) - AscW("０"))
        Else
            sHankaku = sHankaku & ch
        End If
    Next i
    sNorm = sHankaku

    posY = InStr(sNorm, "年")
    posM = InStr(sNorm, "月")
    posD = InStr(sNorm, "日")
    If posY = 0 Or posM = 0 Or posM < posY Then Exit Function

    Dim sHead As String
    sHead = left(sNorm, posY - 1)
    baseYear = 0
    sGuessNote = ""

    If left(sHead, 2) = "平成" Then
        baseYear = 1988: sYear = Mid(sHead, 3)
    ElseIf left(sHead, 2) = "令和" Then
        baseYear = 2018: sYear = Mid(sHead, 3)
    ElseIf left(sHead, 2) = "昭和" Then
        baseYear = 1925: sYear = Mid(sHead, 3)
    ElseIf UCase(left(sHead, 1)) = "H" Then
        baseYear = 1988: sYear = Mid(sHead, 2)
    ElseIf UCase(left(sHead, 1)) = "R" Then
        baseYear = 2018: sYear = Mid(sHead, 2)
    ElseIf UCase(left(sHead, 1)) = "S" Then
        baseYear = 1925: sYear = Mid(sHead, 2)
    ElseIf IsNumeric(sHead) Then
        If Len(sHead) = 4 Then
            baseYear = 0: sYear = sHead
        Else
            ' 年号なしの2桁以下の年はすべて平成と推定する。
            ' 実データ上、年号を省略した手打ち日付は平成時代の
            ' 書類に集中しており、令和の書類は西暦の日付型で
            ' 入力されている傾向があるため
            sYear = sHead
            baseYear = 1988
            sGuessNote = "年号なし" & sYear & "年 -> 平成と推定"
        End If
    Else
        Exit Function
    End If

    If Not IsNumeric(sYear) Then Exit Function
    yy = CLng(sYear)
    If baseYear > 0 Then yy = baseYear + yy

    sMonth = Mid(sNorm, posY + 1, posM - posY - 1)
    If Not IsNumeric(sMonth) Then Exit Function
    mm = CLng(sMonth)

    If posD > posM Then
        sDay = Mid(sNorm, posM + 1, posD - posM - 1)
        If Not IsNumeric(sDay) Then Exit Function
        dd = CLng(sDay)
    Else
        dd = 1
    End If

    If yy < 1900 Or yy > 2100 Or mm < 1 Or mm > 12 Or dd < 1 Or dd > 31 Then Exit Function

    If sGuessNote <> "" Then
        Call DebugLog("[西暦変換/推定] " & sGuessNote & " : [" & sVal & "] -> " & _
                      yy & "年" & mm & "月" & dd & "日", True)
    End If

    ConvertToSeireki = yy & "年" & mm & "月" & dd & "日"
End Function

'-----------------------------------------------------
' 未記入の日付プレースホルダ判定(数字を含まない「年..日」)
'-----------------------------------------------------
Public Function IsBlankDatePlaceholder(ByVal sVal As String) As Boolean
    Dim sNorm As String
    Dim i As Long
    Dim ch As String

    sNorm = NormalizeForMatch(sVal)
    If sNorm = "" Then Exit Function
    If InStr(sNorm, "年") = 0 Or InStr(sNorm, "日") = 0 Then Exit Function

    For i = 1 To Len(sNorm)
        ch = Mid(sNorm, i, 1)
        If (ch >= "0" And ch <= "9") Or (ch >= "０" And ch <= "９") Then
            Exit Function
        End If
    Next i
    IsBlankDatePlaceholder = True
End Function

'---------------- 明細ブロックの列範囲特定と行スキャン ----------------

'-----------------------------------------------------
' 明細ブロックの列範囲を特定する。
' 注意 : VBAのAndはショートサーキット評価をしないため、
' 配列の次要素(i+1)を参照する判定は必ずネストしたIfで書く
' (1行のAndで書くと最終要素で配列範囲外エラー9が発生する)
'-----------------------------------------------------
Private Function DetectBlockRanges(ByVal wsOldPage As Worksheet) As BlockRange()
    Dim blocks() As DetailBlock
    Dim ranges() As BlockRange
    Dim i As Long, j As Long
    Dim rngHit As Range
    Dim tmp As BlockRange

    blocks = GetDetailBlocks()
    ReDim ranges(LBound(blocks) To UBound(blocks))

    For i = LBound(blocks) To UBound(blocks)
        Set rngHit = FindKeywordNormalized(wsOldPage.Range("A1:Z100"), blocks(i).Keyword)
        ranges(i).Name = blocks(i).Name
        ranges(i).HasPhoto = blocks(i).HasPhoto
        If rngHit Is Nothing Then
            ranges(i).Found = False
        Else
            ranges(i).Found = True
            ranges(i).colFrom = rngHit.Column
        End If
    Next i

    ' 列の昇順ソート(未検出は末尾へ)
    For i = LBound(ranges) To UBound(ranges) - 1
        For j = i + 1 To UBound(ranges)
            If ranges(j).Found And ranges(i).Found Then
                If ranges(j).colFrom < ranges(i).colFrom Then
                    tmp = ranges(i): ranges(i) = ranges(j): ranges(j) = tmp
                End If
            ElseIf ranges(j).Found And Not ranges(i).Found Then
                tmp = ranges(i): ranges(i) = ranges(j): ranges(j) = tmp
            End If
        Next j
    Next i

    ' ColTo確定(ネストしたIfで配列範囲外を防止)
    For i = LBound(ranges) To UBound(ranges)
        If ranges(i).Found Then
            If i < UBound(ranges) Then
                If ranges(i + 1).Found Then
                    If ranges(i + 1).colFrom > ranges(i).colFrom Then
                        ranges(i).colTo = ranges(i + 1).colFrom - 1
                    Else
                        ranges(i).colTo = ranges(i).colFrom
                    End If
                Else
                    ranges(i).colTo = wsOldPage.UsedRange.Columns.count + wsOldPage.UsedRange.Column - 1
                End If
            Else
                ranges(i).colTo = wsOldPage.UsedRange.Columns.count + wsOldPage.UsedRange.Column - 1
            End If
        End If
    Next i

    Call DebugLog("[列検出] シート[" & wsOldPage.Name & "]", True)
    For i = LBound(ranges) To UBound(ranges)
        If ranges(i).Found Then
            Call DebugLog("  " & ranges(i).Name & " : " & _
                          Split(wsOldPage.Cells(1, ranges(i).colFrom).Address, "$")(1) & "-" & _
                          Split(wsOldPage.Cells(1, ranges(i).colTo).Address, "$")(1) & _
                          " (列" & ranges(i).colFrom & "-" & ranges(i).colTo & ")", True)
        Else
            Call DebugLog("  " & ranges(i).Name & " : 見出し未検出", True)
        End If
    Next i

    Call FixColumnShiftForAllBlocks(ranges, wsOldPage)

    DetectBlockRanges = ranges
End Function

'-----------------------------------------------------
' 全ブロック共通 : 見出し列と実データ列のズレを検出・補正する。
' 「見出しはG列にあるが本文はF列から始まる」のような書式が
' 急所以外のブロック(使用治工具・判定基準等)でも起こりうるため、
' 特定のブロック名に依存しない汎用ロジックとする。
'
' 判定方法 : 各ブロックについて、見出し列そのものにあるデータ行数と、
' 見出し列の1つ手前の列にあるデータ行数を、明細が並ぶ行範囲
' (見出し行より下、次のブロックの見出し行より上)で数える。
' 手前の列の方が明らかにデータが多ければ、本文は1列手前から
' 始まっていると判断し、そのブロックのColFromを1つ広げる。
' 広げた列が前のブロックの領域と重なる場合は、前のブロックの
' ColToを1つ削って譲る(重複を防ぐ)
'-----------------------------------------------------
Private Sub FixColumnShiftForAllBlocks(ByRef ranges() As BlockRange, ByVal wsOldPage As Worksheet)
    Dim i As Long, j As Long
    Dim lastRow As Long
    Dim colHeader As Long, colPrev As Long
    Dim cntHeader As Long, cntPrev As Long
    Dim r As Long

    lastRow = wsOldPage.UsedRange.rows.count + wsOldPage.UsedRange.Row - 1

    For i = LBound(ranges) To UBound(ranges)
        If ranges(i).Found And ranges(i).colFrom > 1 Then
            colHeader = ranges(i).colFrom
            colPrev = ranges(i).colFrom - 1

            ' 見出し列そのものと、その1つ手前の列で、それぞれ
            ' 何行にデータが入っているかを数える(明細データ領域全体を対象)
            cntHeader = 0: cntPrev = 0
            For r = 1 To lastRow
                If Not IsEmpty(wsOldPage.Cells(r, colHeader).value) Then
                    If Trim(CStr(wsOldPage.Cells(r, colHeader).value)) <> "" Then
                        cntHeader = cntHeader + 1
                    End If
                End If
                If Not IsEmpty(wsOldPage.Cells(r, colPrev).value) Then
                    If Trim(CStr(wsOldPage.Cells(r, colPrev).value)) <> "" Then
                        cntPrev = cntPrev + 1
                    End If
                End If
            Next r

            ' 手前の列の方が明らかにデータが多い(2倍以上)場合のみ、
            ' ズレていると判断する。僅差では誤判定のリスクがあるため
            ' 閾値を設けて保守的に判定する
            If cntPrev > 0 And cntPrev >= cntHeader * 2 Then
                ' 手前の列が既に別ブロックの領域として使われていないか確認
                Dim conflictIdx As Long
                conflictIdx = -1
                For j = LBound(ranges) To UBound(ranges)
                    If j <> i And ranges(j).Found Then
                        If ranges(j).colTo = colPrev Then
                            conflictIdx = j
                            Exit For
                        End If
                    End If
                Next j

                If conflictIdx >= 0 Then
                    ' 前のブロックから1列削って譲る
                    ranges(conflictIdx).colTo = ranges(conflictIdx).colTo - 1
                    Call DebugLog("  [列ズレ補正] " & ranges(i).Name & " : 見出し列=" & colHeader & _
                                  "(データ" & cntHeader & "行) より手前列=" & colPrev & _
                                  "(データ" & cntPrev & "行)が濃厚のため、" & _
                                  ranges(conflictIdx).Name & "から1列譲り受け", True)
                    ranges(i).colFrom = colPrev
                ElseIf colPrev >= ranges(i).colFrom - 1 And _
                       (i = LBound(ranges) Or Not IsColOwnedByOther(ranges, i, colPrev)) Then
                    ' 明確な競合ブロックが無ければ、単純に手前へ広げる
                    Call DebugLog("  [列ズレ補正] " & ranges(i).Name & " : 見出し列=" & colHeader & _
                                  "(データ" & cntHeader & "行) より手前列=" & colPrev & _
                                  "(データ" & cntPrev & "行)が濃厚のため範囲を拡張", True)
                    ranges(i).colFrom = colPrev
                End If
            End If
        End If
    Next i
End Sub

'-----------------------------------------------------
' 指定した列が、自分以外の既検出ブロックの範囲内に
' 既に含まれているかどうかを判定する(FixColumnShiftForAllBlocksの補助)
'-----------------------------------------------------
Private Function IsColOwnedByOther(ByRef ranges() As BlockRange, ByVal selfIdx As Long, _
                                   ByVal col As Long) As Boolean
    Dim j As Long
    For j = LBound(ranges) To UBound(ranges)
        If j <> selfIdx And ranges(j).Found Then
            If col >= ranges(j).colFrom And col <= ranges(j).colTo Then
                IsColOwnedByOther = True
                Exit Function
            End If
        End If
    Next j
End Function

Private Sub ScanDetailRows(ByVal wsOldPage As Worksheet, ByVal oldP As Long)
    Dim ranges() As BlockRange
    Dim noCells As Collection
    Dim c As Range
    Dim i As Long
    Dim rowFrom As Long, rowTo As Long
    Dim lastRow As Long
    Dim abColA As Long, abColB As Long
    Dim abNameA As String, abNameB As String
    Dim abDetected As Boolean
    Dim wsColFrom As Long, wsColTo As Long

    ranges = DetectBlockRanges(wsOldPage)

    Set noCells = New Collection
    ' lastRowもUsedRange起点に頼らず、A1:Z列を対象に実データの最終行を
    ' 別途算出する(UsedRangeの開始行列がズレているシートに対応するため)
    lastRow = GetActualLastRow(wsOldPage)
    For Each c In wsOldPage.Range("A1:B" & lastRow).Cells
        If IsNumeric(c.value) Then
            If c.value > 0 And c.value = Int(c.value) Then
                noCells.Add c.Row
            End If
        End If
    Next c

    Call DebugLog("[NO列検出] シート[" & wsOldPage.Name & "] 明細件数=" & noCells.count, True)

    If noCells.count = 0 Then
        Call WriteLog(oldP, "(明細)", "NO列が検出できず明細スキャンをスキップ", wsOldPage.Name, 0)
        Exit Sub
    End If

    ' AB担当分担の判定はシート単位で1回だけ行う。
    ' 作業手順ブロックの列範囲と、最初のNO行を使って判定し、
    ' 以降すべての明細で同じ列位置(abColA/abColB)を使い回す。
    ' 明細ごとに毎回判定すると、前の明細の本文の断片(「写真３」等)
    ' を担当名と誤認する事故が起きるため、シート単位判定に固定する
    abDetected = False
    For i = LBound(ranges) To UBound(ranges)
        If ranges(i).Name = "作業手順" And ranges(i).Found Then
            wsColFrom = ranges(i).colFrom
            wsColTo = ranges(i).colTo
            abDetected = DetectAbHeaders(wsOldPage, wsColFrom, wsColTo, noCells(1), _
                                         abColA, abColB, abNameA, abNameB)
            Exit For
        End If
    Next i

    Call DebugLog("[AB分担判定(シート単位)] " & wsOldPage.Name & " : " & abDetected & _
                  IIf(abDetected, " (A列=" & abColA & "[" & abNameA & "] B列=" & abColB & _
                      "[" & abNameB & "])", ""), True)

    For i = 1 To noCells.count
        rowFrom = noCells(i)
        If i < noCells.count Then
            rowTo = noCells(i + 1) - 1
        Else
            rowTo = rowFrom + MAX_TRAILING_ROWS - 1
            If rowTo > lastRow Then rowTo = lastRow
        End If
        If rowTo < rowFrom Then rowTo = rowFrom

        Call PlaceDetailRow(wsOldPage, ranges, rowFrom, rowTo, oldP, _
                            abDetected, abColA, abColB, abNameA, abNameB)
    Next i
End Sub

'-----------------------------------------------------
' UsedRangeに頼らず、A列からZ列の範囲で実際にデータが
' 入っている最終行を算出する。UsedRangeの開始行/開始列が
' 実データとズレているシート(例: 開始列がB列になっている等)
' に対応するため
'-----------------------------------------------------
Private Function GetActualLastRow(ByVal ws As Worksheet) As Long
    Dim lastR As Long
    Dim c As Long
    Dim r As Long

    lastR = 0
    For c = 1 To 26   ' A列からZ列
        r = ws.Cells(ws.rows.count, c).End(xlUp).Row
        If r > lastR Then lastR = r
    Next c

    If lastR < 1 Then lastR = 100   ' 念のためのフォールバック
    GetActualLastRow = lastR
End Function

'-----------------------------------------------------
' 明細1件分の配置(文字列専用)。
'  - 文字列は全ブロックともdetailRow(同じ行)へ書く
'  - AB分担書式(A○○/B○○の担当見出しが実在する場合)は
'    作業手順のみ専用関数PlaceWorkStepsABへ委譲する
'  - 写真/図はこの関数では扱わない(位置サイズ保持の丸ごと複製
'    経路CopyShapesKeepLayoutへ完全分離済み)
'-----------------------------------------------------
Private Sub PlaceDetailRow(ByVal wsOldPage As Worksheet, ByRef ranges() As BlockRange, _
                           ByVal rowFrom As Long, ByVal rowTo As Long, ByVal oldP As Long, _
                           ByVal abDetected As Boolean, ByVal abColA As Long, ByVal abColB As Long, _
                           ByVal abNameA As String, ByVal abNameB As String)
    Dim blocks() As DetailBlock
    Dim i As Long, b As Long
    Dim sValue As String
    Dim sDestCol As String
    Dim rngDest As Range
    Dim rngBlock As Range
    Dim wroteAny As Boolean
    Dim detailRow As Long

    blocks = GetDetailBlocks()
    Call EnsureSpace(1)
    detailRow = mCurRow
    wroteAny = False

    '--- 文字列 : 全ブロックをdetailRow(同一行)へ ---
    For i = LBound(ranges) To UBound(ranges)
        If ranges(i).Found Then
            Set rngBlock = wsOldPage.Range( _
                wsOldPage.Cells(rowFrom, ranges(i).colFrom), _
                wsOldPage.Cells(rowTo, ranges(i).colTo))

            If ranges(i).Name = "作業手順" And abDetected Then
                Dim abEndCol As Long
                abEndCol = GetKyushoStartColOrDefault(ranges, ranges(i).colTo)

                Call PlaceWorkStepsAB(wsOldPage, rowFrom, rowTo, _
                                      abColA, abColB, abEndCol, abNameA, abNameB, oldP, detailRow)
                sValue = ""
                wroteAny = True
            Else
                sValue = JoinCellsText(rngBlock)
            End If

            If sValue <> "" Then
                sDestCol = ""
                For b = LBound(blocks) To UBound(blocks)
                    If blocks(b).Name = ranges(i).Name Then
                        sDestCol = blocks(b).NewColValue
                        Exit For
                    End If
                Next b

                If sDestCol <> "" Then
                    Set rngDest = mwsOut.Range(sDestCol & detailRow)
                    If rngDest.MergeCells Then Set rngDest = rngDest.mergeArea.Cells(1, 1)
                    rngDest.value = sValue
                    Call ApplySourceFont(rngBlock.Cells(1, 1), rngDest)
                    wroteAny = True

                    Call DebugLog("    [転記OK] " & ranges(i).Name & " -> " & _
                                  sDestCol & detailRow & " 値=[" & left(sValue, 30) & "]", True)
                    Call WriteLog(oldP, ranges(i).Name, "転記成功", _
                                  wsOldPage.Name & "!" & rngBlock.Address(False, False), detailRow)
                End If
            ElseIf ranges(i).Name <> "作業手順" And RESERVE_SLOT_ON_MISS Then
                Call WriteLog(oldP, ranges(i).Name, "データ空欄のためスキップ", _
                              wsOldPage.Name & "!" & rngBlock.Address(False, False), 0)
            End If
        End If
    Next i

    '--- NO列とカーソル送り ---
    If wroteAny Then
        mwsOut.Range(NO_COL_NEW & detailRow).value = wsOldPage.Cells(rowFrom, 1).value
        mCurRow = detailRow + g_StepRowPitch
    End If
End Sub

'-----------------------------------------------------
' 明細ブロック配列から「急所」ブロックの開始列を探し、その1つ手前を
' 返す。急所が見つからない場合はfallbackColToをそのまま返す。
' AB分担書式でB担当欄の終端を厳密化するために使う
' (作業手順ブロックのColToをそのまま使うと、急所の本文が
' 見出し列より手前の列から始まる実データを巻き込んでしまうため)
'-----------------------------------------------------
Private Function GetKyushoStartColOrDefault(ByRef ranges() As BlockRange, _
                                            ByVal fallbackColTo As Long) As Long
    Dim i As Long
    For i = LBound(ranges) To UBound(ranges)
        If ranges(i).Name = "急所" And ranges(i).Found Then
            If ranges(i).colFrom - 1 < fallbackColTo Then
                GetKyushoStartColOrDefault = ranges(i).colFrom - 1
            Else
                GetKyushoStartColOrDefault = fallbackColTo
            End If
            Exit Function
        End If
    Next i
    GetKyushoStartColOrDefault = fallbackColTo
End Function

'-----------------------------------------------------
' AB分担書式専用 : 作業手順をA担当/B担当の列に分けて
' 新書式の同じ行(targetRow)に書き込む。
'  - 新書式のC:E結合をこの行だけ解除し、C:D=A担当、E=B担当とする
'  - 役職名(オペレーター/フォークマン等)は、値の先頭に
'    接頭辞として付記する
'  - 重要 : mCurRow(モジュール変数)を直接参照せず、呼び出し元
'    から渡されたtargetRow(=detailRow)を使う。これにより、
'    この関数の実行中にmCurRowが他の要因で変化していても
'    常に正しい行へ書き込まれる(以前mCurRowを直接参照していた
'    ことで、複数明細が同じ行に上書きされる不具合があったため)
'-----------------------------------------------------
Private Sub PlaceWorkStepsAB(ByVal wsOldPage As Worksheet, _
                             ByVal rowFrom As Long, ByVal rowTo As Long, _
                             ByVal colA As Long, ByVal colB As Long, ByVal colTo As Long, _
                             ByVal nameA As String, ByVal nameB As String, _
                             ByVal oldP As Long, ByVal targetRow As Long)
    Dim sValA As String
    Dim sValB As String
    Dim rngUnmerge As Range
    Dim rngDest As Range
    Dim sPrefixA As String, sPrefixB As String

    sValA = JoinCellsText(wsOldPage.Range( _
            wsOldPage.Cells(rowFrom, colA), wsOldPage.Cells(rowTo, colB - 1)))
    sValB = JoinCellsTextStrict(wsOldPage.Range( _
            wsOldPage.Cells(rowFrom, colB), wsOldPage.Cells(rowTo, colTo)))

    If sValA = "" And sValB = "" Then Exit Sub

'    sPrefixA = "【" & left(Trim(nameA), 8) & "】"
'    sPrefixB = "【" & left(Trim(nameB), 8) & "】"
    ' 接頭辞は付けない : A担当欄(C:D列)とB担当欄(E列)という
    ' 列の位置そのものが担当の区別を表しているため、本文中に
    ' 重ねてラベルを書くと冗長で、逆に消す手間がかかる。
    ' 担当名(nameA/nameB)はログにのみ残し、セルには本文だけを書く


    Set rngUnmerge = mwsOut.Range(AB_NEW_COL_A_FROM & targetRow & ":" & AB_NEW_COL_B_TO & targetRow)
    If rngUnmerge.MergeCells Then rngUnmerge.UnMerge

    If sValA <> "" Then
        Set rngDest = mwsOut.Range(AB_NEW_COL_A_FROM & targetRow & ":" & AB_NEW_COL_A_TO & targetRow)
        If Not rngDest.MergeCells Then rngDest.Merge
        rngDest.Cells(1, 1).value = sValA
        Call ApplySourceFont(wsOldPage.Cells(rowFrom, colA), rngDest.Cells(1, 1))
    End If

    If sValB <> "" Then
        Set rngDest = mwsOut.Range(AB_NEW_COL_B_FROM & targetRow)
        rngDest.value = sValB
        Call ApplySourceFont(wsOldPage.Cells(rowFrom, colB), rngDest)
    End If

    Call DebugLog("    [AB分担転記] " & AB_NEW_COL_A_FROM & ":" & AB_NEW_COL_A_TO & targetRow & _
                  "=[" & nameA & "] / " & AB_NEW_COL_B_FROM & targetRow & "=[" & nameB & "] " & _
                  "(A=[" & left(sValA, 20) & "] B=[" & left(sValB, 20) & "])", True)
    Call WriteLog(oldP, "作業手順(AB分担)", "転記成功", _
                  wsOldPage.Name & "!" & rowFrom & "行", targetRow)
End Sub

'-----------------------------------------------------
' 範囲内の空でないセルを改行区切りで連結する。
' 結合セル対応 : 結合セルは、その左上セルが指定範囲(rng)の
' 内側にある場合に採用する(結合範囲全体が完全に収まっている
' 必要はない。複数行にまたがる正当な結合セルが、左上セルの
' ある明細に帰属するのは自然な扱いのため)
'-----------------------------------------------------
Private Function JoinCellsText(ByVal rng As Range) As String
    Dim c As Range
    Dim s As String
    Dim vSeen As Object
    Dim sKey As String
    Dim topLeft As Range

    Set vSeen = CreateObject("Scripting.Dictionary")

    For Each c In rng.Cells
        If c.MergeCells Then
            Set topLeft = c.mergeArea.Cells(1, 1)

            If topLeft.Row >= rng.Row And topLeft.Row <= rng.Row + rng.rows.count - 1 And _
               topLeft.Column >= rng.Column And topLeft.Column <= rng.Column + rng.Columns.count - 1 Then

                sKey = topLeft.Address(True, True)
                If Not vSeen.exists(sKey) Then
                    vSeen.Add sKey, True
                    If Not IsEmpty(topLeft.value) Then
                        If Trim(CStr(topLeft.value)) <> "" Then
                            If s <> "" Then s = s & vbLf
                            s = s & Trim(CStr(topLeft.value))
                        End If
                    End If
                End If
            End If
        Else
            If Not IsEmpty(c.value) Then
                If Trim(CStr(c.value)) <> "" Then
                    If s <> "" Then s = s & vbLf
                    s = s & Trim(CStr(c.value))
                End If
            End If
        End If
    Next c
    JoinCellsText = s
End Function

'-----------------------------------------------------
' B担当欄専用 : 範囲内の空でないセルを改行区切りで連結する。
' 通常のJoinCellsTextより厳格で、結合セルはその結合範囲全体が
' 指定範囲(rng)に完全に収まっている場合のみ採用する。
' D11:E15のような、複数の明細行をまたぐイレギュラーな結合セルは
' B担当欄の対象から除外し、急所など他のブロック側で
' (通常のJoinCellsTextにより)正しく拾わせる。
' これにより「特殊な巨大結合が原因で、本来正しく拾えるはずの
' 急所データまで巻き込んで壊れる」事態を避ける
'-----------------------------------------------------
Private Function JoinCellsTextStrict(ByVal rng As Range) As String
    Dim c As Range
    Dim s As String
    Dim vSeen As Object
    Dim sKey As String
    Dim ma As Range

    Set vSeen = CreateObject("Scripting.Dictionary")

    For Each c In rng.Cells
        If c.MergeCells Then
            Set ma = c.mergeArea

            ' 結合範囲全体が指定範囲(rng)に完全に収まっている場合のみ採用
            If ma.Row >= rng.Row And _
               ma.Row + ma.rows.count - 1 <= rng.Row + rng.rows.count - 1 And _
               ma.Column >= rng.Column And _
               ma.Column + ma.Columns.count - 1 <= rng.Column + rng.Columns.count - 1 Then

                sKey = ma.Cells(1, 1).Address(True, True)
                If Not vSeen.exists(sKey) Then
                    vSeen.Add sKey, True
                    If Not IsEmpty(ma.Cells(1, 1).value) Then
                        If Trim(CStr(ma.Cells(1, 1).value)) <> "" Then
                            If s <> "" Then s = s & vbLf
                            s = s & Trim(CStr(ma.Cells(1, 1).value))
                        End If
                    End If
                End If
            End If
        Else
            If Not IsEmpty(c.value) Then
                If Trim(CStr(c.value)) <> "" Then
                    If s <> "" Then s = s & vbLf
                    s = s & Trim(CStr(c.value))
                End If
            End If
        End If
    Next c
    JoinCellsTextStrict = s
End Function

'-----------------------------------------------------
' 転記先セルに書式を適用する。
'  フォント名 : Meiryo UI 固定
'  太字/文字色 : 転記元セル(旧書式)の設定を引き継ぐ
' 転記元セルが結合セルの場合は左上セルの書式を参照する。
' 文字色は「セル全体の色」を引き継ぐ(セル内で部分的に色が
' 違う場合、Font.Colorが取得できないため既定色のままとする)
'-----------------------------------------------------
Private Sub ApplySourceFont(ByVal rngSrc As Range, ByVal rngDest As Range)
    Dim srcCell As Range

    On Error Resume Next   ' 書式の取得/適用の失敗は転記自体を止めない

    If rngSrc.MergeCells Then
        Set srcCell = rngSrc.mergeArea.Cells(1, 1)
    Else
        Set srcCell = rngSrc
    End If

    rngDest.Font.Name = "Meiryo UI"

    ' 太字 : 元セルがTrueのときだけ反映(Nullや取得失敗は無視)
    If Not IsNull(srcCell.Font.Bold) Then
        rngDest.Font.Bold = srcCell.Font.Bold
    End If

    ' 文字色 : 元セルの色をそのまま引き継ぐ(部分色付きでNullの場合は変更しない)
    If Not IsNull(srcCell.Font.Color) Then
        rngDest.Font.Color = srcCell.Font.Color
    End If

    On Error GoTo 0
End Sub

'-----------------------------------------------------
' 旧書式シート上の図形を、位置とサイズを保持したまま
' 出力シートの対応ページブロックへ丸ごと複製する。
'  - 写真(g_DoPhoto) : msoPicture / msoLinkedPicture
'  - 図  (g_DoShape) : それ以外の可視図形(コメントは除く)
'  - 位置 : 旧シート上のTop/Leftを、出力シートの
'    対応ページブロック先頭からの相対位置として再現する
'  - コピー失敗耐性 : グラフ部品やリンク切れ等、コピー不能な
'    Shapeに当たっても処理を止めず、その図形だけスキップして
'    ログに記録する(1個の異常が全体を止めないようにするため)
'-----------------------------------------------------
Private Sub CopyShapesKeepLayout(ByVal wsOldPage As Worksheet, ByVal oldP As Long)
    Dim shp As Shape
    Dim shpNew As Shape
    Dim bIsPhoto As Boolean
    Dim bTarget As Boolean
    Dim pageTopNew As Double
    Dim cntPhoto As Long, cntShape As Long, cntFail As Long
    Dim shpNameForLog As String
    Dim copyErrNum As Long
    Dim copyErrDesc As String

    Do While mPageCount < oldP
        Call ForceAddPage
    Loop
    pageTopNew = mwsOut.Cells(GetNewPageStartRow(oldP), 1).top

    For Each shp In wsOldPage.Shapes
        If shp.Type = msoComment Then GoTo NextShape

        bIsPhoto = (shp.Type = msoPicture Or shp.Type = msoLinkedPicture)
        bTarget = (bIsPhoto And g_DoPhoto) Or (Not bIsPhoto And g_DoShape)
        If Not bTarget Then GoTo NextShape

        shpNameForLog = shp.Name

        ' コピー失敗耐性 : このShape単体の失敗は握りつぶし、
        ' 次のShapeへ処理を続ける
        On Error Resume Next
        copyErrNum = 0
        shp.Copy
        copyErrNum = Err.Number
        copyErrDesc = Err.Description
        On Error GoTo 0

        If copyErrNum <> 0 Then
            cntFail = cntFail + 1
            Call DebugLog("[図形複製][警告] シート[" & wsOldPage.Name & "] " & shpNameForLog & _
                          " (" & ShapeTypeName(shp.Type) & ") のコピーに失敗のためスキップ : " & _
                          "番号=" & copyErrNum & " 内容=" & copyErrDesc, True)
            Call WriteLog(oldP, IIf(bIsPhoto, "写真", "図"), _
                          "コピー失敗のためスキップ(" & ShapeTypeName(shp.Type) & ")", _
                          wsOldPage.Name & "!" & shpNameForLog, 0)
            GoTo NextShape
        End If

        On Error Resume Next
        mwsOut.Paste
        copyErrNum = Err.Number
        copyErrDesc = Err.Description
        On Error GoTo 0

        If copyErrNum <> 0 Then
            cntFail = cntFail + 1
            Call DebugLog("[図形複製][警告] シート[" & wsOldPage.Name & "] " & shpNameForLog & _
                          " (" & ShapeTypeName(shp.Type) & ") の貼り付けに失敗のためスキップ : " & _
                          "番号=" & copyErrNum & " 内容=" & copyErrDesc, True)
            Call WriteLog(oldP, IIf(bIsPhoto, "写真", "図"), _
                          "貼付失敗のためスキップ(" & ShapeTypeName(shp.Type) & ")", _
                          wsOldPage.Name & "!" & shpNameForLog, 0)
            GoTo NextShape
        End If

        Set shpNew = mwsOut.Shapes(mwsOut.Shapes.count)
        shpNew.top = pageTopNew + shp.top
        shpNew.left = shp.left

        If bIsPhoto Then
            cntPhoto = cntPhoto + 1
        Else
            cntShape = cntShape + 1
        End If

        Call WriteLog(oldP, IIf(bIsPhoto, "写真", "図"), _
                      "位置サイズ保持で複製(" & ShapeTypeName(shp.Type) & ")", _
                      wsOldPage.Name & "!" & shpNameForLog, 0)
NextShape:
    Next shp

    Call DebugLog("[図形複製] シート[" & wsOldPage.Name & "] 写真=" & cntPhoto & _
                  "個 図=" & cntShape & "個 失敗=" & cntFail & "個 " & _
                  "(ページ" & oldP & "ブロックへ位置保持配置)", True)
End Sub

'-----------------------------------------------------
' ページブロックを無条件に1つ追加する(図形専用モードなど、
' 文字列カーソルの進行に依存せずページが必要な場合に使用)
'-----------------------------------------------------
Private Sub ForceAddPage()
    Dim wsTpl As Worksheet
    Dim pageTop As Long

    Set wsTpl = ThisWorkbook.Worksheets(SHEET_TPL)
    pageTop = GetNewPageStartRow(mPageCount + 1)

    wsTpl.rows(TPL_P2_ROW_FROM & ":" & TPL_P2_ROW_TO).Copy _
        Destination:=mwsOut.rows(pageTop)
    mwsOut.HPageBreaks.Add Before:=mwsOut.Cells(pageTop, 1)

    mPageCount = mPageCount + 1
    mCurRow = pageTop + DATA_START_ROW_P2 - 1
    mDataEndRow = pageTop + DATA_END_ROW_P2 - 1

    If CLEAR_TEMPLATE_DATA Then Call ClearDataArea(mCurRow, mDataEndRow)

    Call DebugLog("[ページ追加(図形用)] " & mPageCount & "枚目", True)
End Sub

Private Function ShapeTypeName(ByVal t As Long) As String
    Select Case t
        Case msoPicture, msoLinkedPicture: ShapeTypeName = "画像"
        Case msoAutoShape:                 ShapeTypeName = "オートシェイプ"
        Case msoFreeform:                  ShapeTypeName = "フリーフォーム"
        Case msoGroup:                     ShapeTypeName = "グループ"
        Case msoTextBox:                   ShapeTypeName = "テキストボックス"
        Case msoLine:                      ShapeTypeName = "線"
        Case Else:                         ShapeTypeName = "図形(種別" & t & ")"
    End Select
End Function

'---------------- ログ機能(ログシート) ----------------

Public Sub InitLogSheet()
    Dim wsLog As Worksheet
    msLogSheet = GetUniqueSheetName(SHEET_LOG_BASE)
    Set wsLog = ThisWorkbook.Worksheets.Add( _
        After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
    wsLog.Name = msLogSheet
    wsLog.Range("A1").value = "旧書式ページ"
    wsLog.Range("B1").value = "項目名"
    wsLog.Range("C1").value = "結果"
    wsLog.Range("D1").value = "旧書式の検出位置"
    wsLog.Range("E1").value = "新書式の配置行"
    wsLog.Range("F1").value = "処理日時"
    wsLog.Range("A1:F1").Font.Bold = True
End Sub

Public Sub WriteLog(ByVal P As Long, ByVal sName As String, _
                    ByVal sResult As String, ByVal sPos As String, _
                    ByVal placedRow As Long)
    Dim wsLog As Worksheet
    Dim r As Long
    Set wsLog = ThisWorkbook.Worksheets(msLogSheet)
    r = wsLog.Cells(wsLog.rows.count, 1).End(xlUp).Row + 1
    If P > 0 Then wsLog.Cells(r, 1).value = P & "枚目"
    wsLog.Cells(r, 2).value = sName
    wsLog.Cells(r, 3).value = sResult
    wsLog.Cells(r, 4).value = sPos
    If placedRow > 0 Then wsLog.Cells(r, 5).value = placedRow & "行目"
    wsLog.Cells(r, 6).value = Format(Now, "yyyy/mm/dd hh:nn:ss")
End Sub

'-----------------------------------------------------
' 起動口 : ユーザーフォームを表示する(ボタン等に登録するのはこれ)
'-----------------------------------------------------
Public Sub ShowMenu()
    frmMode.Show
End Sub

'-----------------------------------------------------
' 転記済みシート(転記結果/転記ログで始まる名前)を全削除する。
' 注意 : ブック内の可視シートが1枚も無くなるとExcelがエラーに
' なるため、削除後に可視シートが残らない場合は原紙を一時的に
' 表示してから削除する(処理後に手動で再度非表示にしてよい)
'-----------------------------------------------------
Public Sub DeleteTransferredSheets()
    Dim ws As Worksheet
    Dim colTargets As New Collection
    Dim visibleRemain As Long
    Dim i As Long
    Dim ans As VbMsgBoxResult

    ' 削除対象と、削除後に残る可視シート数を数える
    visibleRemain = 0
    For Each ws In ThisWorkbook.Worksheets
        If left(ws.Name, Len(SHEET_OUTPUT_BASE)) = SHEET_OUTPUT_BASE _
           Or left(ws.Name, Len(SHEET_LOG_BASE)) = SHEET_LOG_BASE Then
            colTargets.Add ws
        ElseIf ws.visible = xlSheetVisible Then
            visibleRemain = visibleRemain + 1
        End If
    Next ws

    If colTargets.count = 0 Then
        MsgBox "削除対象の転記済みシートはありません。", vbInformation
        Exit Sub
    End If

    ans = MsgBox("転記済みシート " & colTargets.count & " 枚を削除します。" & vbCrLf & _
                 "よろしいですか？(この操作は元に戻せません)", vbYesNo + vbExclamation)
    If ans <> vbYes Then Exit Sub

    ' 削除後に可視シートが無くなる場合は原紙を表示してから消す
    If visibleRemain = 0 Then
        ThisWorkbook.Worksheets(SHEET_TPL).visible = xlSheetVisible
        MsgBox "可視シートを確保するため原紙を一時的に表示しました。" & vbCrLf & _
               "必要に応じて再度非表示にしてください。", vbInformation
    End If

    Application.DisplayAlerts = False
    For i = colTargets.count To 1 Step -1
        colTargets(i).Delete
    Next i
    Application.DisplayAlerts = True

    MsgBox "転記済みシートを削除しました。", vbInformation
End Sub

'-----------------------------------------------------
' 操作説明書(HTML)を既定のブラウザで開く。
' ファイルが見つからない場合はメッセージを出す
'-----------------------------------------------------
Public Sub OpenManual()
    If Dir(PATH_説明書) = "" Then
        MsgBox "説明書ファイルが見つかりません。" & vbCrLf & _
               "パス: " & PATH_説明書 & "作業標準転記_説明書.html" & vbCrLf & _
               "ネットワーク接続やファイルの配置場所を確認してください。", vbExclamation
        Exit Sub
    End If

    On Error GoTo ErrHandler
    ThisWorkbook.FollowHyperlink PATH_説明書 & "作業標準転記_説明書.html"
    Exit Sub

ErrHandler:
    MsgBox "説明書を開けませんでした。" & vbCrLf & _
           "番号: " & Err.Number & vbCrLf & _
           "内容: " & Err.Description, vbCritical
End Sub

