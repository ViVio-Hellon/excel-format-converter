Attribute VB_Name = "ExportSheet"
'作業標準転記用
Option Explicit

Sub ShowAllSheets()
    Dim ws As Worksheet
    
    ' 画面更新を一時的に停止して処理を高速化
    Application.ScreenUpdating = False
    
    ' ブック内のすべてのシートをループ処理
    For Each ws In ThisWorkbook.Worksheets
        ' シートを表示状態にする
        ws.visible = xlSheetVisible
    Next ws
    
    ' 画面更新を再開
    Application.ScreenUpdating = True
    
    MsgBox "すべてのシートを再表示しました！", vbInformation, "完了"
End Sub

Sub HideOtherSheets()
    Dim ws As Worksheet
    
    Application.ScreenUpdating = False
    
    For Each ws In ThisWorkbook.Worksheets
        ' "Main" という名前のシート以外を非表示にする
        If ws.Name <> "Main" Then
            ' 手動で解除できないレベルで非表示にする場合
            ws.visible = xlSheetVeryHidden
        End If
    Next ws
    
    Application.ScreenUpdating = True
End Sub

Sub ExportDetailedSheetStructure()
    Dim srcWs As Worksheet
    Dim resWs As Worksheet
    Dim targetRange As Range
    Dim r As Long, c As Long
    Dim currentCell As Range
    Dim ma As Range
    Dim outRow As Long
    Dim borderInfo As String
    Dim shp As Shape
    Dim shapeText As String
    
    ' 処理を高速化するために画面更新と自動計算を停止
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    ' 解析対象のシート
    Set srcWs = ActiveSheet
    Set targetRange = srcWs.UsedRange
    
    ' 結果を書き出すための新しいシートを作成
    Set resWs = Worksheets.Add
    resWs.Name = "詳細構造解析_" & Format(Now, "yyyymmdd_hhmmss")
    
    ' 新しいシートのヘッダー（見出し）を細かく設定
    resWs.Range("A1:I1").value = Array( _
        "セルタイプ", _
        "配置アドレス", _
        "開始行 (Y1)", _
        "開始列 (X1)", _
        "終了行 (Y2)", _
        "終了列 (X2)", _
        "結合マス数", _
        "入力文字列 / 図形内テキスト", _
        "罫線情報 / オブジェクト名" _
    )
    outRow = 2
    
    '--------------------------------------------------
    ' 1. セル（通常・結合）の解析
    '--------------------------------------------------
    For r = targetRange.Row To targetRange.Row + targetRange.rows.count - 1
        For c = targetRange.Column To targetRange.Column + targetRange.Columns.count - 1
            Set currentCell = srcWs.Cells(r, c)
            
            ' --- 結合セルの処理 ---
            If currentCell.MergeCells Then
                If currentCell.Address = currentCell.mergeArea.Cells(1, 1).Address Then
                    Set ma = currentCell.mergeArea
                    
                    resWs.Cells(outRow, 1).value = "結合セル"
                    resWs.Cells(outRow, 2).value = ma.Address(False, False)
                    resWs.Cells(outRow, 3).value = ma.Row
                    resWs.Cells(outRow, 4).value = ma.Column
                    resWs.Cells(outRow, 5).value = ma.Row + ma.rows.count - 1
                    resWs.Cells(outRow, 6).value = ma.Column + ma.Columns.count - 1
                    resWs.Cells(outRow, 7).value = ma.count
                    resWs.Cells(outRow, 8).value = currentCell.value
                    
                    borderInfo = ""
                    If currentCell.Borders(xlEdgeTop).LineStyle <> xlNone Then borderInfo = borderInfo & "【上】"
                    If currentCell.Borders(xlEdgeLeft).LineStyle <> xlNone Then borderInfo = borderInfo & "【左】"
                    Dim brCell As Range
                    Set brCell = srcWs.Cells(ma.Row + ma.rows.count - 1, ma.Column + ma.Columns.count - 1)
                    If brCell.Borders(xlEdgeBottom).LineStyle <> xlNone Then borderInfo = borderInfo & "【下】"
                    If brCell.Borders(xlEdgeRight).LineStyle <> xlNone Then borderInfo = borderInfo & "【右】"
                    
                    If borderInfo = "" Then borderInfo = "なし"
                    resWs.Cells(outRow, 9).value = borderInfo
                    
                    outRow = outRow + 1
                End If
                
            ' --- 通常セルの処理 ---
            Else
                Dim hasLine As Boolean
                hasLine = (currentCell.Borders(xlEdgeTop).LineStyle <> xlNone) Or _
                          (currentCell.Borders(xlEdgeBottom).LineStyle <> xlNone) Or _
                          (currentCell.Borders(xlEdgeLeft).LineStyle <> xlNone) Or _
                          (currentCell.Borders(xlEdgeRight).LineStyle <> xlNone)
                          
                If currentCell.value <> "" Or hasLine Then
                    resWs.Cells(outRow, 1).value = "通常セル"
                    resWs.Cells(outRow, 2).value = currentCell.Address(False, False)
                    resWs.Cells(outRow, 3).value = r
                    resWs.Cells(outRow, 4).value = c
                    resWs.Cells(outRow, 5).value = r
                    resWs.Cells(outRow, 6).value = c
                    resWs.Cells(outRow, 7).value = 1
                    resWs.Cells(outRow, 8).value = currentCell.value
                    
                    borderInfo = ""
                    If currentCell.Borders(xlEdgeTop).LineStyle <> xlNone Then borderInfo = borderInfo & "【上】"
                    If currentCell.Borders(xlEdgeBottom).LineStyle <> xlNone Then borderInfo = borderInfo & "【下】"
                    If currentCell.Borders(xlEdgeLeft).LineStyle <> xlNone Then borderInfo = borderInfo & "【左】"
                    If currentCell.Borders(xlEdgeRight).LineStyle <> xlNone Then borderInfo = borderInfo & "【右】"
                    
                    If borderInfo = "" Then borderInfo = "なし"
                    resWs.Cells(outRow, 9).value = borderInfo
                    
                    outRow = outRow + 1
                End If
            End If
        Next c
    Next r

    '--------------------------------------------------
    ' 2. オートシェイプ（図形・画像など）の解析
    '--------------------------------------------------
    For Each shp In srcWs.Shapes
        shapeText = ""
        
        ' 図形の中にテキストがあるかチェック（エラー回避処理）
        On Error Resume Next
        If shp.TextFrame2.HasText Then
            shapeText = shp.TextFrame2.TextRange.text
            ' 改行コードが含まれていると表が崩れるので、スペースに置換
            shapeText = Replace(shapeText, vbCrLf, " ")
            shapeText = Replace(shapeText, vbLf, " ")
        End If
        On Error GoTo 0
        
        ' 書き出し
        resWs.Cells(outRow, 1).value = "図形 (シェイプ)"
        resWs.Cells(outRow, 2).value = shp.TopLeftCell.Address(False, False) & ":" & shp.BottomRightCell.Address(False, False)
        resWs.Cells(outRow, 3).value = shp.TopLeftCell.Row
        resWs.Cells(outRow, 4).value = shp.TopLeftCell.Column
        resWs.Cells(outRow, 5).value = shp.BottomRightCell.Row
        resWs.Cells(outRow, 6).value = shp.BottomRightCell.Column
        resWs.Cells(outRow, 7).value = "（浮動）"
        resWs.Cells(outRow, 8).value = shapeText
        resWs.Cells(outRow, 9).value = "名前: " & shp.Name
        
        outRow = outRow + 1
    Next shp

    ' 表の見た目を整える
    resWs.Columns("A:I").AutoFit
    resWs.Range("A1:I1").Interior.Color = RGB(230, 240, 250)
    If outRow > 2 Then
        resWs.Range("A1:I" & outRow - 1).Borders.LineStyle = xlContinuous
    End If
    
    ' 停止していた設定を元に戻す
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    
    MsgBox "セル構造とオートシェイプの解剖が完了しました！", vbInformation, "完了"
End Sub
