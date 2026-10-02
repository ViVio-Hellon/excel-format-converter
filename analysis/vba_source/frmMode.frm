VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmMode 
   ClientHeight    =   5340
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6615
   OleObjectBlob   =   "frmMode.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "frmMode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'作業標準転記用

'フォームを開くための操作
'ShowMenu というプロシージャがフォームを開く入口
Option Explicit

Private Sub UserForm_Initialize()
    chkText.value = True
    chkPhoto.value = False
    chkShape.value = False

    ' 行間隔の選択肢(表示名と実際のSTEP_ROW_PITCH値の対応)
    cmbPitch.Clear
    cmbPitch.AddItem "空けなし"      ' STEP_ROW_PITCH = 1
    cmbPitch.AddItem "1行空け"       ' STEP_ROW_PITCH = 2
    cmbPitch.AddItem "2行空け"       ' STEP_ROW_PITCH = 3
    cmbPitch.AddItem "3行空け"       ' STEP_ROW_PITCH = 4
    cmbPitch.AddItem "4行空け"       ' STEP_ROW_PITCH = 5
    cmbPitch.AddItem "5行空け"       ' STEP_ROW_PITCH = 6
    cmbPitch.AddItem "6行空け"       ' STEP_ROW_PITCH = 7
    cmbPitch.ListIndex = 1           ' 既定は「1行空け」
End Sub

Private Sub btnRun_Click()
    If Not chkText.value And Not chkPhoto.value And Not chkShape.value Then
        MsgBox "転記対象を1つ以上選択してください。", vbExclamation
        Exit Sub
    End If

    g_DoText = chkText.value
    g_DoPhoto = chkPhoto.value
    g_DoShape = chkShape.value
    g_ModeSet = True

    ' コンボボックスの選択位置(0始まり)をSTEP_ROW_PITCHの値に変換
    ' 0=空けなし->1、1=1行空け->2、2=2行空け->3 ...
    g_StepRowPitch = cmbPitch.ListIndex + 1
    If g_StepRowPitch < 1 Then g_StepRowPitch = 2   ' 未選択時の保険

    Me.Hide
    Call Main_Transfer
    Me.Show
End Sub

Private Sub btnDelete_Click()
    Call DeleteTransferredSheets
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub btnManual_Click()
    Call OpenManual
End Sub
