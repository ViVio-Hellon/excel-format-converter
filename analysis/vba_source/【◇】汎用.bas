Attribute VB_Name = "【◇】汎用"
'2026.07.20.12:15
Option Explicit
Option Private Module 'マクロメニューから隠す

#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As LongPtr)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Private Const adClipString        As Long = 2    ' adoRecords内 GetString呼び出し
Private Const adOpenForwardOnly   As Long = 0    ' adoRecordset内 デフォルトCursor
Private Const adOpenKeyset        As Long = 1    ' adoSQL内 .CursorType設定
Private Const adOpenStatic        As Long = 3    ' GetAdoArr / AdoArr / adoSQL / GetFieldDic
Private Const adLockReadOnly      As Long = 1    ' adoRecordset / GetAdoArr / AdoArr / adoSQL
Private Const adLockOptimistic    As Long = 3    ' adoSQL内 .LockType設定
Private Const adUseClient         As Long = 3    ' adoConnection内 .CursorLocation設定
Private Const adVarWChar          As Long = 202  ' fldAccdb内 Columns.Append（総合ツール側）

Public Const APPNAME As String = "MyApp"
Public Const SECTION As String = "UFdaily"
Public Const AccessLogTitle As String = "管理ﾌｧｲﾙ使用状況"
Public Const AccessLogFileName As String = "Access.log"


' 資材DB内テーブル名(変更時はここだけ直す)
Public Const TBL_PALLET_MASTER   As String = "PalletMaster"
Public Const TBL_BOARD_MASTER    As String = "BoardMaster"
Public Const TBL_CORNERBOARD_MASTER As String = "CornerboardMaster"
Public Const TBL_PALLET_PATTERN  As String = "PalletPatterns"
Public Const TBL_WAREHOUSE_ORDER As String = "資材パレット注文管理"
Public Const TBL_HOGOZAI         As String = "梱包保護材"
Public Const TBL_MATSUZAI_KAKUZAI As String = "松板角材"

' 状態管理テーブルへのパス設定
' 状態管理テーブルへのパス設定
Public Const TARGET_DB_NAME As String = "梱包資材マスタ.accdb"
Public Const TABLE_NAME_STATE As String = "Form状態管理"

' [新規] 看板テーブル群(看板_大板小板/AIM/HVC/LVC/L1/コイル)専用のDB
' 消失時被害を抑えるため資材マスタ(TARGET_DB_NAME)とは別ファイルに分離
' 汎用モジュールにつき、他プロジェクトでは未使用でも害はない(単なる定数)
Public Const KANBAN_DB_NAME As String = "看板マスタ.accdb"

' ============================================
' AIM関連パス
' ============================================
Public Const PATH_AIM_検査 As String = "\\nlmsrvngy03\各課共有\0130_日軽稲沢\梱包課\AIM\検査\"
Public Const PATH_AIM_点検表 As String = "\\nlmsrvngy03\各課共有\0130_日軽稲沢\梱包課\AIM\【7】_点検表\"
Public Const PATH_AIM_VBA As String = "\\nlmsrvngy03\各課共有\0130_日軽稲沢\梱包課\AIM\【0】_VBA\VBAWAV\"

Public Const PATH_AIM_参照 As String = "\\nlmfangyshrd\各課共有\0130_日軽稲沢\梱包課\AIM\【■】_参照用ファイル\Test環境\" '"\\nlmsrvngy03\各課共有\0130_日軽稲沢\梱包課\AIM\【■】_参照用ファイル\"
' 操作説明書
' ============================================
Public Const PATH_説明書 As String = "\\nlmfangyshrd\各課共有\0130_日軽稲沢\梱包課\AIM\【■】_参照用ファイル\説明書\"
Public Const FILE_説明書_資材パレット As String = "資材パレット注文管理_操作説明書.html"
Public Const PATH_看板説明書 As String = "\\nlmfangyshrd\各課共有\0130_日軽稲沢\梱包課\AIM\【■】_参照用ファイル\説明書\看板システム説明書.html"
Public Const PATH_梱包資材説明書 As String = "\\nlmfangyshrd\各課共有\0130_日軽稲沢\梱包課\AIM\【■】_参照用ファイル\説明書\梱包資材総合ツール_説明書.html"
' ============================================
' 使用フォルダ名
' ============================================nlmfangyshrd
Public Const USE_AIM_WAV As String = "VBAWAV\"

' ============================================
' 梱包課共有パス
' ============================================nlmfangyshrd
Public Const PATH_梱包_仕掛 As String = "\\nlmsrvngy03\各課共有\0130_日軽稲沢\梱包課\梱包課共有\仕掛\"
Public Const PATH_梱包_日報DebugPrint As String = "\\nlmsrvngy03\各課共有\0130_日軽稲沢\梱包課\梱包課共有\日報管理\DebugPrint\"
Public Const PATH_梱包_日報管理 As String = "\\nlmsrvngy03\各課共有\0130_日軽稲沢\梱包課\梱包課共有\日報管理\"

' ============================================
' 仕掛データパス
' ============================================
Public Const PATH_仕掛_台帳 As String = "\\nlmfangyshrd\各課共有\0130_日軽稲沢\梱包課\AIM\【■】_参照用ファイル\Test環境\" '"\\nlmsrvngy03\Read\【New】仕掛\台帳\"

' ============================================
' 検査データパス
' ============================================
Public Const PATH_検査_NS1日報 As String = "\\nlmsrvngy03\工場内共有\検査データ\NS1日報\"
Public Const PATH_検査_機側日報 As String = "\\nlmsrvngy03\工場内共有\検査データ\機側日報\"
Public Const PATH_検査_HVC日報 As String = "\\nlmsrvngy03\工場内共有\検査データ\【梱包】HVC\日報\"
Public Const PATH_検査_LVC日報 As String = "\\nlmsrvngy03\工場内共有\検査データ\【梱包】LVC\日報\"

' DBファイル名 (保存先は既存定数 PATH_梱包_日報管理 を使用)
Public Const NIPPOU_DB_FILE As String = "日報データ.accdb"

'======================================================
' 一括処理中の再入防止フラグ(ツールごとに独立)
' 統合ブックで同じ変数を共有すると、片方の一括処理中に
' もう片方の操作まで止めてしまうため、ツール単位で分離する
'======================================================
Public g_UIBusy_Kanban As Boolean      ' 看板システム用(旧g_UIBusy)
Public g_UIBusy_Sougou As Boolean      ' 総合ツール用(新規: 現状未使用なら将来の一括処理に備えて確保)

'Private RecFlag As Boolean 'ﾚｺｰﾄﾞの有無
'Private Const adClipString As Long = 2
''
'Private Const adOpenForwardOnly As Long = 0     '前方スクロール専用カーソル（既定値）
'Private Const adOpenKeyset As Long = 1          'キーセットカーソル（他ユーザーの追加・削除レコードへのアクセス不可）
'Private Const adOpenDynamic As Long = 2         '動的カーソル（他ユーザーによる追加・更新・削除を反映）
'Private Const adOpenStatic As Long = 3          '静的カーソル（他ユーザーによる追加・更新・削除は反映されない）
'Private Const adOpenUnspecified As Long = -1     'カーソルタイプ非指定
''
'Private Const adLockReadOnly As Long = 1        '読み取り専用
'Private Const adLockPessimistic As Long = 2     'レコード単位の排他的ロック
'Private Const adLockOptimistic As Long = 3      'レコード単位の共有的ロック(Updateメソッドでのみロックする)
'Private Const adLockBatchOptimistic As Long = 4 '共有的バッチ更新
'Private Const adLockUnspecified As Long = -1     'ロックタイプ非指定
''
'Private Const adCmdText As Long = 1             'SQL 文
'Private Const adCmdTable As Long = 2            'テーブル名
'Private Const adCmdStoredProc As Long = 4       'ストアド プロシージャ名
'Private Const adCmdUnknown As Long = 8          '不明（既定値）
'Private Const adCmdFile As Long = 256           '永続的に保存された Recordset のファイル名
'Private Const adCmdTableDirect As Long = 512    '列がすべて返されるテーブル名
'Private Const adCmdUnspecified As Long = -1     'コマンドタイプ引数を指定しません
'
'Private Const adBigInt As Long = 20           '8 バイトの符号付き整数
'Private Const adBinary As Long = 128          'バイナリ値
'Private Const adBoolean As Long = 11          'ブール型 (Boolean) 値
'Private Const adBSTR As Long = 8              '終端が null の文字列 (Unicode)
'Private Const adChar As Long = 129            '文字列型 (String) 値
'Private Const adCurrency As Long = 6          '通貨値 (8 バイトの符号付き整数、桁数 10,000)
'Private Const adDate As Long = 7              '日付型 (Date) 値
'Private Const adDBDate As Long = 133          '日付値 (yyyymmdd)
'Private Const adDBTime As Long = 134          '時刻値 (hhmmss)
'Private Const adDBTimeStamp As Long = 135     '日付時刻スタンプ (yyyymmddhhmmss + 10 億分の 1 桁までの小数)
'Private Const adDecimal As Long = 14          '固定の精度および桁数を持つ正確な数値
'Private Const adDouble As Long = 5            '倍精度浮動小数点値
'Private Const adEmpty As Long = 0             '指定された値なし
'Private Const adError As Long = 10            '32 ビットのエラー コード
'Private Const adGUID As Long = 72             'グローバル一意識別子 (GUID)
'Private Const adIDispatch As Long = 9         'OLE オブジェクトの IDispatch インターフェイスを指すポインタ
'Private Const adInteger As Long = 3           '4 バイトの符号付き整数
'Private Const adIUnknown As Long = 13         'OLE オブジェクトの IUnknown インターフェイスを指すポインタ
'Private Const adLongVarBinary As Long = 205   'ロング バイナリ値 (Parameter オブジェクトのみ)
'Private Const adLongVarChar As Long = 201     '長文字列型 (String) 値 (Parameter オブジェクトのみ)
'Private Const adLongVarWChar As Long = 203    '終端が null の長文字列値 (Parameter オブジェクトのみ)
'Private Const adNumeric As Long = 131         '固定の精度および桁数を持つ正確な数値
'Private Const adSingle As Long = 4            '単精度浮動小数点値
'Private Const adSmallInt As Long = 2          '2 バイトの符号付き整数
'Private Const adTinyInt As Long = 16          '1 バイトの符号付き整数
'Private Const adUnsignedBigInt As Long = 21   '8 バイトの符号なし整数
'Private Const adUnsignedInt As Long = 19      '4 バイトの符号なし整数
'Private Const adUnsignedSmallInt As Long = 18 '2 バイトの符号なし整数
'Private Const adUnsignedTinyInt As Long = 17  '1 バイトの符号なし整数
'Private Const adUserDefined As Long = 132     'ユーザー定義変数
'Private Const adUseClient As Long = 3         'クライアントサイドカーソル
'Private Const adVarBinary As Long = 204       'バイナリ値 (Parameter オブジェクトのみ)
'Private Const adVarChar As Long = 200         '文字列型 (String) 値 (Parameter オブジェクトのみ)
'Private Const adVariant As Long = 12          'OLE オートメーション バリアント型 (Variant)
'Private Const adVarWChar As Long = 202        '終端が null の Unicode 文字列 (Parameter オブジェクトのみ)
'Private Const adWChar As Long = 130           '終端が null の Unicode 文字列


'======================================================
' 汎用: リトライ付きSQL実行(UPDATE/INSERT/DELETE用)
' 戻り値: True=成功 / False=最終失敗
' 2026.07 修正: ハンドラ内 On Error Resume Next 後の Resume が
'               実行時エラー20になりリトライ不能だった問題を
'               ループ構造に変更して解消 (署名・挙動仕様は不変)
' 2026.07 追加: recAffected(Optional ByRef)で影響行数を返す
'               UPDATEのWHERE条件不一致(0件)検知用。既存呼び出しは変更不要
'======================================================
Public Function ExecuteSQLWithRetry(filePath As String, sql As String, Optional callerName As String = "SQL", Optional ByRef recAffected As Long = 0) As Boolean
    Dim retryCount As Long
    Const MAX_RETRY As Long = 3
    Dim savedErrNum As Long
    Dim savedErrDesc As String
    Dim conn As Object
    ExecuteSQLWithRetry = False
    recAffected = 0
    Do
        On Error Resume Next
        Err.Clear
        savedErrNum = 0: savedErrDesc = ""
        recAffected = 0
        Set conn = CreateObject("ADODB.Connection")
        conn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & filePath & ";"
        If Err.Number = 0 Then conn.Execute sql, recAffected
        If Err.Number = 0 Then
            ' 成功
            conn.Close: Set conn = Nothing
            On Error GoTo 0
            Call DebugLog(callerName & ": 実行成功 影響行数=" & recAffected, True)
            ExecuteSQLWithRetry = True
            Exit Function
        End If
        ' 失敗: エラー内容を退避してから後始末
        savedErrNum = Err.Number
        savedErrDesc = Err.Description
        Err.Clear
        If Not conn Is Nothing Then
            If conn.State = 1 Then conn.Close
            Set conn = Nothing
        End If
        On Error GoTo 0
        Call DebugLog(callerName & ": エラー " & savedErrNum & " / " & savedErrDesc & " SQL=" & sql, True)
        If IsLockError(savedErrNum, savedErrDesc) And retryCount < MAX_RETRY Then
            retryCount = retryCount + 1
            Call DebugLog(callerName & ": ロック競合 リトライ " & retryCount & "回目", True)
            Sleep 1000 * retryCount
            DoEvents
        Else
            Exit Do   ' ロック以外のエラー、または規定回数超過
        End If
    Loop
    ' ここに到達 = 最終失敗 (戻り値は初期値False、recAffected=0のまま)
End Function

'======================================================
' リトライ付き読み取り
' 失敗時は Empty を返す(呼び出し側は IsEmpty で判定)
'======================================================
Public Function GetRecordsArrSafe(filePath As String, tableName As String, Optional SQLfilter As String = "", Optional ColLim As Long = 0) As Variant
    GetRecordsArrSafe = ReadArrWithRetry(filePath, tableName, SQLfilter, ColLim, "Records")
End Function

Public Function GetFieldsArrSafe(filePath As String, tableName As String, Optional SQLfilter As String = "", Optional ColLim As Long = 0) As Variant
    GetFieldsArrSafe = ReadArrWithRetry(filePath, tableName, SQLfilter, ColLim, "Fields")
End Function

Private Function ReadArrWithRetry(filePath As String, tableName As String, SQLfilter As String, ColLim As Long, GetType As String) As Variant
    Dim retryCount As Long
    Const MAX_RETRY As Long = 3
    Dim savedErrNum As Long
    Dim savedErrDesc As String

RetryPoint:
    On Error GoTo Catch
    If GetType = "Fields" Then
        ReadArrWithRetry = GetFieldsArr(filePath, tableName, SQLfilter, ColLim)
    Else
        ReadArrWithRetry = GetRecordsArr(filePath, tableName, SQLfilter, ColLim)
    End If
    Exit Function

Catch:
    savedErrNum = Err.Number
    savedErrDesc = Err.Description
    Call DebugLog("ReadArrWithRetry(" & GetType & "): エラー " & savedErrNum & " / " & savedErrDesc & " Table=" & tableName, True)
    If IsLockError(savedErrNum, savedErrDesc) And retryCount < MAX_RETRY Then
        retryCount = retryCount + 1
        Sleep 1000 * retryCount
        Resume RetryPoint
    End If
    ReadArrWithRetry = Empty
    Resume ExitPoint
ExitPoint:
    Exit Function
End Function

'======================================
'ロック競合エラー判定
'  -2147467259 : ファイル共有違反(注意: E_FAILの汎用コードでもあり、
'                ロック以外の原因でも返る場合がある。誤判定時は
'                最大3回・計約6秒リトライしてから失敗するだけで、
'                データ破損等の実害はない)
'  -2147217887 : 書き込み競合（ACE頻出）
'  3260 / 3261 : テーブルロック
'======================================
Public Function IsLockError(errNum As Long, errDesc As String) As Boolean
    Select Case errNum
        Case -2147467259, -2147217887, 3260, 3261, 3045, 3050, 3218
            IsLockError = True
        Case Else
            IsLockError = (InStr(LCase(errDesc), "lock") > 0 Or InStr(errDesc, "ロック") > 0)
    End Select
End Function

' adoSQL関数の修正版（UPDATE処理を有効化）
' 戻り値: True=UPDATE実行成功 / False=失敗または対象レコードなし
Public Function adoSQL(filePath As String, adoTABLENAME As String, mode As String, tgtInput As Variant, keyFieldName As String, Optional skipmsgflag As Boolean = False, Optional keySQLfilter As String = "") As Boolean

    Call DebugLog("===== adoSQL 開始 =====")
    Call DebugLog("FilePath: " & filePath)
    Call DebugLog("TableName: " & adoTABLENAME)
    Call DebugLog("Mode: " & mode)
    Call DebugLog("KeyFieldName: " & keyFieldName)
    Call DebugLog("keySQLfilter: " & keySQLfilter)
    Call DebugLog("tgtInput LBound: " & LBound(tgtInput) & ", UBound: " & UBound(tgtInput))

    Dim i As Long
    For i = LBound(tgtInput) To UBound(tgtInput)
        Call DebugLog("  tgtInput(" & i & ") = " & tgtInput(i))
    Next i

    'リトライ用変数
    Dim retryCount As Long
    Const MAX_RETRY As Long = 3
    Dim savedErrNum As Long
    Dim savedErrDesc As String
    Dim waitMs As Long
    Dim inTrans As Boolean   'トランザクション開始フラグ
    Dim execOK As Boolean    'UPDATE実行成功フラグ

    'ADOオブジェクト宣言（Set は RetryPoint: 以降で行う）
    Dim adoCn As Object
    Dim adoCd As Object
    Dim adoRs As Object
    Dim rsCnt As Object   '存在確認COUNT用

RetryPoint:
    On Error GoTo Catch   '修正①: 接続前に配置（adoConnection/adoRs.Open もカバー）
    Set adoCn = adoConnection(filePath)
    Set adoCd = adoCommand(adoCn)
    Set adoRs = CreateObject("ADODB.Recordset")
    adoRs.Open "SELECT * FROM " & adoTABLENAME & " WHERE 1=0", adoCn, adOpenForwardOnly, adLockReadOnly

    If adoRs Is Nothing Then
        Call DebugLog("Recordset get failed")
        GoTo finally   ' adoCn/adoCd を finally: でクリーンアップしてから抜ける
    End If

    Dim jcnt As Long: jcnt = adoRs.fields.count
    Call DebugLog("フィールド数(jcnt): " & jcnt)

    Dim keyNo As Long: keyNo = adoFieldkeyNo(adoCn, adoRs, keyFieldName, jcnt)
    Call DebugLog("キーフィールド番号(keyNo): " & keyNo)
    
    If keyNo < 0 Then
        Call DebugLog("[Error] キーフィールドが見つかりません: " & keyFieldName)
        GoTo finally   ' execOK=Falseのまま抜ける
    End If

    ' adoSQLは現状 mode="UPDATE" のみ実装。それ以外を渡された場合、
    ' 従来は空トランザクションをコミットして黙って False を返していたため、
    ' ここで明示的に弾く(呼び出し側の実装ミスに早期に気づけるようにする)
    If mode <> "UPDATE" Then
        Call DebugLog("[Error] adoSQL: 未対応のmodeが指定されました mode=" & mode & "(現状UPDATEのみ対応)")
        If Not skipmsgflag Then
            MsgBox "内部エラー: 未対応の更新モードです(mode=" & mode & ")。開発元に連絡してください。", vbCritical
        End If
        GoTo finally   ' execOK=Falseのまま抜ける。DB接続もしない
    End If

    Dim easyFlag As Boolean: easyFlag = (keySQLfilter = "")
    
    Call DebugLog("easyFlag: " & easyFlag)

    '修正②: WHERE句を一元管理（Filter・SQL WHERE 句を同じ変数で統一）
    Dim whereClause As String
    whereClause = IIf(easyFlag, "[" & keyFieldName & "]='" & Replace(CStr(tgtInput(keyNo)), "'", "''") & "'", keySQLfilter)

    ' 存在確認はCOUNTのみ取得(全件クライアント転送とKeyset再Openを廃止)
    Dim recExists As Boolean
    Set rsCnt = CreateObject("ADODB.Recordset")
    rsCnt.Open "SELECT COUNT(*) AS CNT FROM " & adoTABLENAME & " WHERE " & whereClause, _
               adoCn, adOpenForwardOnly, adLockReadOnly
    recExists = (CLng(rsCnt.fields("CNT").value) > 0)
    rsCnt.Close: Set rsCnt = Nothing
    Call DebugLog("対象レコード有無: " & recExists)

    Dim msgStr(1 To 5) As String
    Select Case True
        Case mode = "UPDATE"
            msgStr(1) = "登録がキャンセルされました。"
            msgStr(2) = "上書き登録しますか？"
            msgStr(3) = "対象レコードが見つかりませんでした。"   '修正: 新規登録はしないため文言を実態に合わせる
            msgStr(4) = "更新しました！"
            msgStr(5) = ""
    End Select

    '※ On Error GoTo Catch は RetryPoint: 直後に移動済み。ここでは不要。

    adoCn.BeginTrans   ' 先に実行
    inTrans = True     ' 成功後にフラグ（BeginTrans 自体が失敗した場合は False のまま）
    Call DebugLog("transaction start")

    Dim j As Long
    If mode = "UPDATE" Then
        If Not recExists Then
            Call DebugLog("【警告】レコードが見つかりませんでした")
            If Not skipmsgflag Then MsgBox msgStr(3), vbExclamation
            GoTo skipStep
        End If

        Call DebugLog("UPDATE処理開始")

        Dim sbSQL As String
        sbSQL = "UPDATE " & adoTABLENAME & " SET "

        Dim firstField As Boolean: firstField = True
        Dim cat As String
        For j = 0 To jcnt - 1
            If j <> keyNo Then
               'SQLリテラル用カテゴリに変換
                cat = AdoTypeToCategory(adoRs.fields(j).Type)
                
                If Not firstField Then sbSQL = sbSQL & ", "
                sbSQL = sbSQL & "[" & adoRs.fields(j).Name & "]=" & BuildSQLLiteral(tgtInput(j), cat)
                firstField = False
            End If
        Next j

        sbSQL = sbSQL & " WHERE " & whereClause   '修正②: whereClause を使用（空 keySQLfilter 対応）
        Call DebugLog("実行SQL: " & sbSQL)

        ' 書き込み前に読み取り用Recordsetを閉じる(自己ロック競合防止)
        If Not adoRs Is Nothing Then
            If adoRs.State = 1 Then adoRs.Close
            Set adoRs = Nothing
        End If

        Dim recAffected As Long
        adoCd.CommandText = sbSQL
        adoCd.Execute recAffected
        Call DebugLog("SQL実行完了 影響行数=" & recAffected)

        If recAffected = 0 Then
            ' 存在確認とUPDATEの間に他端末が変更・削除した場合
            execOK = False
            If Not skipmsgflag Then
                MsgBox "更新対象が見つかりませんでした。他端末で変更された可能性があります。" & vbCrLf & _
                       "画面を更新してからやり直してください。", vbExclamation
            End If
        Else
            execOK = True
            If Not skipmsgflag Then MsgBox msgStr(4), vbInformation
        End If
    End If

skipStep:
    adoCn.CommitTrans
    Call DebugLog("トランザクション終了")

finally:
    On Error Resume Next
    Set adoCd = Nothing
    If Not rsCnt Is Nothing Then rsCnt.Close
    Set rsCnt = Nothing
    If Not adoRs Is Nothing Then adoRs.Close
    Set adoRs = Nothing
    
    If Not adoCn Is Nothing Then adoCn.Close
    Set adoCn = Nothing
    On Error GoTo 0
    adoSQL = execOK
    Call DebugLog("===== adoSQL end ===== 結果=" & execOK)
    Exit Function

Catch:
    execOK = False   'CommitTrans失敗等も未反映として扱う
    savedErrNum = Err.Number
    savedErrDesc = Err.Description
    Call DebugLog("[Error] adoSQL: " & savedErrNum & " - " & savedErrDesc)

    'トランザクション開始後のみロールバックする
    If inTrans Then
        On Error Resume Next
        adoCn.RollbackTrans
        inTrans = False
        On Error GoTo 0
        Call DebugLog("トランザクションロールバック")
    End If

    If IsLockError(savedErrNum, savedErrDesc) And retryCount < MAX_RETRY Then
        retryCount = retryCount + 1
        waitMs = 1000 * retryCount
        Call DebugLog("adoSQL: ロック競合 リトライ " & retryCount & "(" & waitMs \ 1000 & "sec)")
        On Error Resume Next
        If Not rsCnt Is Nothing Then rsCnt.Close
        If Not adoRs Is Nothing Then adoRs.Close
        If Not adoCn Is Nothing Then adoCn.Close
        On Error GoTo 0
        Set adoCd = Nothing: Set rsCnt = Nothing: Set adoRs = Nothing: Set adoCn = Nothing
        
        Sleep waitMs
        Resume RetryPoint
    End If

    '最終失敗: 黙って抜けずに必ず通知する(画面とDBの乖離防止)
    MsgBox "データベース更新に失敗しました。画面を更新してからやり直してください。" & vbCrLf & _
           "(" & savedErrNum & ": " & savedErrDesc & ")", vbCritical
    Resume finally

End Function

' 値と型カテゴリから、SQL文に安全に埋め込めるリテラル文字列を作る
Public Function BuildSQLLiteral(rawValue As Variant, fieldTypeCategory As String) As String
    If Len(Trim(CStr(rawValue))) = 0 Then
        If fieldTypeCategory = "NUMBER" Or fieldTypeCategory = "DATE" Then
            BuildSQLLiteral = "NULL"
            Exit Function
        End If
    End If

    Select Case fieldTypeCategory
        Case "NUMBER"
            BuildSQLLiteral = CStr(rawValue)
        Case "DATE"
            BuildSQLLiteral = "#" & Format(CDate(rawValue), "yyyy-mm-dd hh:nn:ss") & "#"
        Case Else ' TEXT
            BuildSQLLiteral = "'" & Replace(CStr(rawValue), "'", "''") & "'"
    End Select
End Function

'ADOConnection:参照設定(Microsoft ActiveX Data Objects x.x Library)**************************************************************************
'Microsoft Excel の接続をﾃﾞｰﾀ ﾌﾟﾛﾊﾞｲﾀﾞｰに公開して､Excel が使用するのと同じｾｯｼｮﾝのｺﾝﾃｷｽﾄ内でﾕｰｻﾞｰがｺｰﾄﾞを記述
Public Function adoConnection(filePath As String) As Object

If Not PathCheck(filePath) Then
'  Msg.Box "ファイルが参照できません。", vbExclamation
  Exit Function
End If

Dim ext As String: ext = FileExtensionType(filePath)
Dim ConProv As String
Dim ExtProp As String

Select Case ext
  Case "csv", "accdb", "xlsx", "xlsm", "xlsb"
    ConProv = "Microsoft.ACE.OLEDB.12.0" 'Excel2007以降で作成したブック
  Case "mdb", "xls"
    ConProv = "Microsoft.Jet.OLEDB.4.0" 'Excel2002/2003で作成したブック
  Case "" 'MySql
  Case "" 'SQLServer
  Case "" 'Oracle
  Case "" 'ODBC
End Select

'Excelの接続文字列におけるIMEXについて******************************************
'IMEX(ImportMixedType) 列の中に数字と文字など違うデータ型が混在している場合、
'テキストとして解釈するか。省略すると自動的に判断。
'Imex=1 テキスト　Imex=2 リンクモード IMEX=0はExport
'組合せによる表示状態 (※テキストボックスに表示した場合)
'*******************************************************************************

Select Case ext
  Case "csv"
    ExtProp = "Text;FMT=Delimited;HDR=NO" 'HDR=YES:先頭行を列名とみなす
  Case "accdb", "mdb"
    ExtProp = ""
  Case "xls"
    ExtProp = "Excel 8.0;IMEX=1;Readonly=False" 'ACE 12.0でもExcel 8.0指定でxls読込可
  Case "xlsx"
    ExtProp = "Excel 12.0 Xml"
  Case "xlsm"
    ExtProp = "Excel 12.0 Macro"
  Case "xlsb"
    ExtProp = "Excel 12.0"
  Case "" 'MySql
  Case "" 'SQLServer
  Case "" 'Oracle
  Case "" 'ODBC
End Select

Dim tempConnection As Object: Set tempConnection = CreateObject("ADODB.Connection")

With tempConnection
  .ConnectionTimeout = 10   '接続確立の最大待機を10秒に制限(無応答フリーズ防止)
  .CommandTimeout = 15      'SQL実行の最大待機を15秒に制限
  .Provider = ConProv
  .Properties("Extended Properties") = ExtProp
  .Open filePath 'ファイルに接続
  .CursorLocation = adUseClient 'adUseClient=3'クライアントサイドカーソルに変更して、RecordCountを取得
End With

'サーバーサイドカーソルとは取得したデータをサーバーにもつ。
'クライアントサイドカーソルとは取得したデータをクライアント側にもつ｡
'サーバーサイドにすれば、サーバーで処理してデータだけクライアントに返すのでデータ通信量が少なくなるが、
'サーバー側に負荷がかかるし、クライアント側のRecordCountが設定されず-1なんてこともある
'クライアントサイドにすれば、結果セット全体をサーバーからもらって以降の処理はクライアント側で行うので、
'サーバーの負荷が減らせるし、クライアント側の処理能力に比例して、以降の処理速度が速くなるメリットがあるかわりに、
'結果セット全体をダウンロードするのにネットワークが重くなる。

Set adoConnection = tempConnection

End Function


' 注意: SQLfilter は ADO Recordset.Filter 構文であり、SQLのWHERE句とは書式が異なる
'       (例: LIKE演算子は % ではなく * を使う)。SQLのWHERE句を渡したい場合は
'       このFilterではなく、SELECT文自体にWHEREを組み込むこと
Public Function adoRecordset(tableName As String, adoCn As Object, Optional SQLfilter As String = "", Optional CursorType As Long = 99, Optional LockType As Long = 99) As Object

Call DebugLog("adoRecordset: 呼出開始 Table=[" & tableName & "]", True)
Dim tempRecordset As Object: Set tempRecordset = CreateObject("ADODB.Recordset")

If CursorType = 99 Then CursorType = adOpenForwardOnly
If LockType = 99 Then LockType = adLockReadOnly

If adoCn Is Nothing Then
  Call DebugLog("adoRecordset: 接続が確立できませんでした Table=" & tableName, True)
  Set adoRecordset = Nothing
  Exit Function
End If

On Error Resume Next
With tempRecordset
  .ActiveConnection = adoCn
  .Source = "SELECT * FROM " & tableName
  .CursorType = CursorType
  .LockType = LockType
  .Filter = SQLfilter
  .Open
End With
If Err.Number <> 0 Then
  Call DebugLog("adoRecordset: Open失敗 Table=" & tableName & " Err=" & Err.Number & " / " & Err.Description, True)
  Err.Clear
End If
On Error GoTo 0
'Sheet1のセルA1からZ50までの範囲を指定する場合
'SELECT * FROM [Sheet1$A1:Z50] WHERE [F1]=1;
'Sheet1でセル範囲は１行目から表全体を指定する場合
'SELECT * FROM [Sheet1$] WHERE [F1]=1;

Set adoRecordset = tempRecordset

End Function

'ﾌｫﾙﾀﾞ・ﾌｧｲﾙの存在確認'※ﾈｯﾄﾜｰｸ上のﾌｧｲﾙ･ﾌｫﾙﾀﾞをﾁｪｯｸする際、Dir関数では存在しない場合ｴﾗｰが発生する。
Public Function PathCheck(path As String) As Boolean
'Dim fso As New FileSystemObject '(参照設定)Microsoft Scripting Runtime
Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
Select Case GetFileSystemType(path) 'ﾁｪｯｸｶﾃｺﾞﾘ(1:ﾌｧｲﾙ, 2:ﾌｫﾙﾀﾞ)
  Case 1: If FileLen(path) >= 0 Then PathCheck = True 'ある(ﾌｧｲﾙｻｲｽﾞ追加)
  Case 2: PathCheck = True 'ある
  Case 3: PathCheck = False 'ない
End Select
Set fso = Nothing
End Function

'ﾌｫﾙﾀﾞ・ﾌｧｲﾙを見分ける
Public Function GetFileSystemType(path As String) As Long
'Dim fso As New FileSystemObject '(参照設定)Microsoft Scripting Runtime
Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
Select Case True
  Case fso.FileExists(path):   GetFileSystemType = 1
  Case fso.FolderExists(path): GetFileSystemType = 2
  Case Else: GetFileSystemType = 3
End Select
Set fso = Nothing
End Function

'ﾌｨｰﾙﾄﾞﾃﾞｰﾀのみを配列にして取得する
Public Function adoFields(adoRs As Object, Optional jcnt As Long = 0) As Variant
If adoRs Is Nothing Then Exit Function
Dim j As Long
Dim tempFields() As Variant
jcnt = IIf(jcnt = 0, adoRs.fields.count, jcnt)
ReDim tempFields(1 To 1, 1 To jcnt) As Variant
For j = 1 To jcnt
  tempFields(1, j) = adoRs.fields(j - 1).Name
Next j
adoFields = tempFields
End Function

'ﾚｺｰﾄﾞﾃﾞｰﾀのみを配列にして取得する
Public Function adoRecords(adoRs As Object, Optional jcnt As Long = 0, Optional PageCnt As Long = 0, Optional PageNo As Long = 1) As Variant
If adoRs Is Nothing Then Exit Function
Dim icnt As Long: icnt = adoRs.recordCount
If icnt = -1 Then Exit Function
jcnt = IIf(jcnt = 0, adoRs.fields.count, jcnt)
adoRs.PageSize = IIf(PageCnt = 0, icnt, PageCnt) 'Recordset ｵﾌﾞｼﾞｪｸﾄの1ページあたりのﾚｺｰﾄﾞ数
adoRs.AbsolutePage = PageNo
'レコードの内容を文字列で取得
Dim oneD As Variant
oneD = Split(adoRs.GetString(adClipString, adoRs.PageSize, vbTab, "<#(仮)改行#>"), "<#(仮)改行#>")
Dim tempRecord() As Variant 'WorksheetFunction.Transpose(adoRs.GetRows)'一括配列化
ReDim tempRecord(1 To icnt, 1 To jcnt) As Variant
Dim colArr As Variant
Dim i As Long
Dim j As Long
For i = 1 To icnt
  If oneD(i - 1) = "" Then GoTo NextRow   '全列空の行のみスキップ(以前は残り全行を破棄していた)
  colArr = Split(oneD(i - 1), vbTab)
  For j = 1 To jcnt
    tempRecord(i, j) = colArr(j - 1)
  Next j
NextRow:
Next i
adoRecords = tempRecord
End Function

Public Function adoFieldkeyNo(adoCn As Object, adoRs As Object, keyFieldName As String, jcnt As Long) As Long
adoFieldkeyNo = -1 '見つからない場合は-1
Dim j As Long
Dim tgtFieldStr As Variant
ReDim tgtFieldStr(0 To jcnt - 1) As String
For j = 1 To jcnt
  tgtFieldStr(j - 1) = adoRs.fields(j - 1).Name 'フィールド名取得（Source　&　ActiveConnectionの後）
  If keyFieldName = adoRs.fields(j - 1).Name Then
    adoFieldkeyNo = j - 1
    Exit Function
  End If
Next j
End Function


'ADOで対象ﾌｧｲﾙを2次元配列に変換しDictionaryｵﾌﾞｼﾞｪｸﾄに変換する
Public Function AdoArr(filePath As String, tableName As String, Optional SQLfilter As String = "", Optional ColLim As Long = 0) As Object

'Debug.Print filepath
Dim adoCn As Object: Set adoCn = adoConnection(filePath)
Dim adoRs As Object: Set adoRs = adoRecordset(tableName, adoCn, SQLfilter, adOpenStatic, adLockReadOnly)

If adoRs Is Nothing Then
  If Not adoCn Is Nothing Then adoCn.Close: Set adoCn = Nothing
  Exit Function
End If

'レコードセットの内容を変数に格納
Dim jcnt As Long: jcnt = IIf(ColLim = 0, adoRs.fields.count, ColLim)

Dim adoCheckBool As Boolean: adoCheckBool = adoRs.EOF 'ﾚｺｰﾄﾞ無し

Dim tempFields() As Variant: tempFields = adoFields(adoRs)
Dim tempRecord() As Variant

If Not adoCheckBool Then
  tempRecord = adoRecords(adoRs, jcnt)
End If

adoRs.Close: Set adoRs = Nothing
adoCn.Close: Set adoCn = Nothing

Dim TempArr As Object: Set TempArr = adoDic
TempArr("fields") = tempFields
TempArr("record") = tempRecord

Set AdoArr = TempArr
Set TempArr = Nothing

End Function

'指定accdbファイルのfield名を配列に取得
Public Function GetFieldsArr(filePath As String, tableName As String, Optional SQLfilter As String = "", Optional ColLim As Long = 0) As Variant
GetFieldsArr = GetAdoArr(filePath, tableName, SQLfilter, ColLim, "Fields")
End Function

'指定accdbファイルのRecordを配列に取得
Public Function GetRecordsArr(filePath As String, tableName As String, Optional SQLfilter As String = "", Optional ColLim As Long = 0) As Variant
GetRecordsArr = GetAdoArr(filePath, tableName, SQLfilter, ColLim, "Records")
End Function

Private Function GetAdoArr(filePath As String, tableName As String, Optional SQLfilter As String = "", Optional ColLim As Long = 0, Optional GetType As String = "Fields") As Variant
Dim adoCn As Object: Set adoCn = adoConnection(filePath)
Dim adoRs As Object: Set adoRs = adoRecordset(tableName, adoCn, SQLfilter, adOpenStatic, adLockReadOnly)
If adoRs Is Nothing Then
  Call DebugLog("GetAdoArr: 失敗 Table=" & tableName & " adoCn=" & IIf(adoCn Is Nothing, "Nothing", "接続済み"), True)
  If Not adoCn Is Nothing Then adoCn.Close: Set adoCn = Nothing
  Exit Function
End If
If adoRs.EOF And GetType = "Records" Then
  adoRs.Close: Set adoRs = Nothing
  adoCn.Close: Set adoCn = Nothing
  Exit Function
End If
Dim jcnt As Long: jcnt = IIf(ColLim = 0, adoRs.fields.count, ColLim)
Select Case GetType
  Case "Fields": GetAdoArr = adoFields(adoRs)
  Case "Records": GetAdoArr = adoRecords(adoRs, jcnt)
End Select
adoRs.Close: Set adoRs = Nothing
adoCn.Close: Set adoCn = Nothing
End Function

'ADOCommand:参照設定(Microsoft ActiveX Data Objects x.x Library)******************************************************************************
'Recordsetｵﾌﾞｼﾞｪｸﾄのﾚｺｰﾄﾞを取得したり､一括操作を実行したり､ﾃﾞｰﾀﾍﾞｰｽの構造を操作したりできる
Private Function adoCommand(adoCn As Object) As Object
Dim tempCommand As Object: Set tempCommand = CreateObject("ADODB.Command")
tempCommand.ActiveConnection = adoCn
Set adoCommand = tempCommand
End Function

'Dictionary:参照設定(Microsoft Scripting Runtime)**********************************************************************************************
Private Function adoDic() As Object
Dim tempDic As Object: Set tempDic = CreateObject("Scripting.Dictionary")
Set adoDic = tempDic
End Function

Private Function FileExtensionType(tgtPath As String) As String
Dim cnt As Long: cnt = InStrRev(tgtPath, ".")
FileExtensionType = LCase(Mid(tgtPath, cnt + 1))
End Function

'指定の名前のワークシートを追加
Public Sub AddWS(ByRef wsName As String)
Application.DisplayAlerts = False
Dim ws As Worksheet 'ﾜｰｸｼｰﾄ
For Each ws In ThisWorkbook.Worksheets
  If ws.Name = wsName Then
    ThisWorkbook.Worksheets(wsName).Delete
    Exit For
  End If
Next ws
ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1)).Name = wsName '左端に追加
Set ws = Nothing 'ｵﾌﾞｼﾞｪｸﾄの解放
Application.DisplayAlerts = True
End Sub

'任意のﾜｰｸｼｰﾄの存在ﾁｪｯｸ
Public Function WsCheck(ByRef wsName As String) As Boolean
On Error GoTo ErrorHandler0
Dim ws As Worksheet 'ﾜｰｸｼｰﾄ
WsCheck = False
For Each ws In ThisWorkbook.Worksheets
    If ws.Name = wsName Then
        WsCheck = True
        Exit For
    End If
Next ws
Set ws = Nothing
Exit Function

ErrorHandler0:
WsCheck = False
End Function

' ================================================================
' ShowFormSingle: 起動済みなら前面に出すだけ、未起動なら Show する
' 使い方: Call ShowFormSingle(frmLayout)
'         Call ShowFormSingle(frmSendConfirm, True)  ' Modal の場合
' ================================================================
Public Sub ShowFormSingle(ByVal frm As Object, _
                          Optional ByVal isModal As Boolean = False)
    On Error Resume Next
    Dim v As Boolean: v = frm.visible
    On Error GoTo 0

    If v Then
        On Error Resume Next
        frm.SetFocus
        On Error GoTo 0
    Else
        If isModal Then
            frm.Show vbModal
        Else
            frm.Show vbModeless
        End If
    End If
End Sub

' テーブルのカラム名からインデックスを返す（0始まり、見つからない場合は-1）
Public Function GetColIdxByName(ByVal filePath As String, _
                                 ByVal tableName As String, _
                                 ByVal colName As String) As Long
    GetColIdxByName = -1
    On Error GoTo EH
    Dim cn As Object: Set cn = adoConnection(filePath)
    Dim rs As Object: Set rs = CreateObject("ADODB.Recordset")
    rs.Open "SELECT * FROM " & tableName & " WHERE 1=0", cn, adOpenForwardOnly, adLockReadOnly
    If rs Is Nothing Then GoTo CL
    Dim i As Long
    For i = 0 To rs.fields.count - 1
        If rs.fields(i).Name = colName Then
            GetColIdxByName = i
            Exit For
        End If
    Next i
CL:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    If Not cn Is Nothing Then cn.Close: Set cn = Nothing
    On Error GoTo 0
    Exit Function
EH:
    Call DebugLog("GetColIdxByName エラー: " & Err.Description & " col=" & colName, True)
    Resume CL
End Function

' 資材DBのフルパスを一箇所で生成する(読みと書きでパスが食い違う事故を防止)
Public Function MaterialDBFullPath() As String
    MaterialDBFullPath = PATH_AIM_参照 & TARGET_DB_NAME
End Function

' DB登録用の日時文字列を一箇所で生成する(ゼロ埋め書式を全端末で統一)
' 登録日時はTEXT列を文字列比較でソート・フィルタしているため、この書式以外を書き込まないこと
Public Function NowDBString() As String
    NowDBString = Format(Now, "yyyy/mm/dd hh:nn:ss")
End Function

' DBに書き込むテキスト値のサニタイズ
' adoRecordsのGetStringがタブ区切り・独自改行区切りのため、
' タブ・改行が混入すると読み取り時に列崩壊を起こす。INSERT/UPDATE前に必ず通すこと
Public Function SanitizeForDB(ByVal s As String) As String
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    SanitizeForDB = Trim(s)
End Function

' ADO型番号をSQLリテラル用カテゴリに変換する(判定基準はここ1箇所のみ)
Public Function AdoTypeToCategory(ByVal adoType As Long) As String
    Select Case adoType
        Case 2, 3, 4, 5, 6, 14, 16, 17, 18, 19, 20, 21, 131
            AdoTypeToCategory = "NUMBER"
        Case 7, 133, 134, 135
            AdoTypeToCategory = "DATE"
        Case Else
            AdoTypeToCategory = "TEXT"
    End Select
End Function


' 指定列の実際のデータ型を取得する(NUMBER/DATE/TEXT)
' ※テーブル構造を見て判定するので、値の見た目には依存しない
Public Function GetFieldTypeCategory(filePath As String, tableName As String, fieldName As String) As String
    Static cache As Object
    If cache Is Nothing Then Set cache = CreateObject("Scripting.Dictionary")

    Dim cacheKey As String: cacheKey = filePath & "|" & tableName & "|" & fieldName
    If cache.exists(cacheKey) Then
        GetFieldTypeCategory = cache(cacheKey)
        Exit Function
    End If

    Dim tStart As Single: tStart = Timer

    On Error GoTo ErrorHandler
    Dim conn As Object: Set conn = CreateObject("ADODB.Connection")
    conn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & filePath & ";"

    Dim rs As Object: Set rs = CreateObject("ADODB.Recordset")
    rs.Open "SELECT TOP 1 [" & fieldName & "] FROM [" & tableName & "]", conn

    Dim adoType As Long: adoType = rs.fields(0).Type
    rs.Close: Set rs = Nothing
    conn.Close: Set conn = Nothing
    
    'ADO型番号をSQLリテラル用カテゴリに変換
    Dim category As String
    category = AdoTypeToCategory(adoType)

    cache.Add cacheKey, category
    GetFieldTypeCategory = category
    Call DebugLog("GetFieldTypeCategory: 型取得(DB問い合わせ) Field=" & fieldName & " 型=" & category & " 経過時間=" & Format(Timer - tStart, "0.000") & "秒", True)
    Exit Function

ErrorHandler:
    Call DebugLog("GetFieldTypeCategory: 型取得失敗 Table=" & tableName & " Field=" & fieldName & " 経過時間=" & Format(Timer - tStart, "0.000") & "秒 / " & Err.Description, True)
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not conn Is Nothing Then conn.Close
    On Error GoTo 0
    GetFieldTypeCategory = "TEXT"
End Function


'--- 復元処理 ---
Public Sub LoadSelected(frm As Object)
Dim optName As String

' ライン名復元
optName = GetSetting(APPNAME, SECTION, "LineOption", "")
If Len(optName) > 0 Then
  On Error Resume Next
  If frm.Controls(optName).tag = "Line" Then
      frm.Controls(optName).value = True
  End If
  On Error GoTo 0
End If

' ライン番号復元（MARUのときだけ）
If GetSelectedLineName(frm) = "MARU" Then
  optName = GetSetting(APPNAME, SECTION, "LineNoOption", "")
  If Len(optName) > 0 Then
      On Error Resume Next
      If frm.Controls(optName).tag = "LineNo" Then
          frm.Controls(optName).value = True
      End If
      On Error GoTo 0
  End If
Else
  ' MARU以外ならクリア
  ClearLineNo frm
End If
End Sub

'--- 選択されているライン名の Name を返す ---
Public Function GetSelectedLineName(frm As Object) As String
Dim c As Control
For Each c In frm.Controls
  If TypeOf c Is MSForms.OptionButton Then
      If c.tag = "Line" And c.value = True Then
          GetSelectedLineName = c.Name
          Exit Function
      End If
  End If
Next
End Function

'フォームを閉じるときに
'--- 保存処理（Line / LineNo 両方）---
Public Sub SaveSelected(frm As Object)
Dim c As Control
' ライン名
For Each c In frm.Controls
  If TypeOf c Is MSForms.OptionButton Then
      If c.tag = "Line" And c.value = True Then
          SaveSetting APPNAME, SECTION, "LineOption", c.Name
          Exit For
      End If
  End If
Next

' ライン番号（MARUのときだけ保存）
If GetSelectedLineName(frm) = "MARU" Then
  For Each c In frm.Controls
      If TypeOf c Is MSForms.OptionButton Then
          If c.tag = "LineNo" And c.value = True Then
              SaveSetting APPNAME, SECTION, "LineNoOption", c.Name
              Exit For
          End If
      End If
  Next
End If
End Sub

' レジストリをクリア
Public Sub Test_ClearRegistry()
On Error Resume Next
DeleteSetting APPNAME, SECTION
On Error GoTo 0
MsgBox "UFdaily 用のレジストリ情報を削除しました。"
End Sub


'--- ライン番号をクリア（全てFalse）---
Public Sub ClearLineNo(frm As Object)
Dim c As Control
For Each c In frm.Controls
  If TypeOf c Is MSForms.OptionButton Then
      If c.tag = "LineNo" Then c.value = False
  End If
Next
End Sub

