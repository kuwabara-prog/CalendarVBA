VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormEvent 
   Caption         =   "EventForm"
   ClientHeight    =   2580
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4125
   OleObjectBlob   =   "UserFormEvent.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "UserFormEvent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public selectedDate As Date
Private Sub UserForm_Initialize()

    '--- フォーム全体 ---
    Me.Caption = "イベント入力"
    Me.Width = 300
    Me.Height = 330   ' ← 高さを少し増やす（開始/終了日追加のため）

    '===========================
    ' ① 日付ラベル（見出し）
    '===========================
    With Me.lblDate
        .Left = 20
        .Top = 20
        .Width = 200
        .Height = 20
        .Font.Size = 12
        .Font.Bold = True
        .Caption = "選択日："   ' ← Activate で実日付を入れる
    End With

    '===========================
    ' ② 開始日
    '===========================
    With Me.lblStartDate
        .Caption = "開始日"
        .Left = 20
        .Top = 55
        .Width = 80
    End With

    With Me.txtStartDate
        .Left = 100
        .Top = 50
        .Width = 160
        .Height = 22
    End With

    '===========================
    ' ③ 終了日
    '===========================
    With Me.lblEndDate
        .Caption = "終了日"
        .Left = 20
        .Top = 85
        .Width = 80
    End With

    With Me.txtEndDate
        .Left = 100
        .Top = 80
        .Width = 160
        .Height = 22
    End With

    '===========================
    ' ④ タイトル
    '===========================
    With Me.lblTitle
        .Caption = "タイトル"
        .Left = 20
        .Top = 120
        .Width = 80
    End With

    With Me.txtTitle
        .Left = 100
        .Top = 115
        .Width = 160
        .Height = 22
        .text = ""
    End With

    '===========================
    ' ⑤ カテゴリ
    '===========================
    With Me.lblCategory
        .Caption = "カテゴリ"
        .Left = 20
        .Top = 155
        .Width = 80
    End With

    With Me.cmbCategory
        .Left = 100
        .Top = 150
        .Width = 160
        .Height = 22
        .ColumnCount = 2          ' ← 2列持たせる
        .ColumnWidths = "80 pt;0 pt"  ' ← 2列目は非表示（色コード）
        .Clear

        ' 表示名, 色コード
        .AddItem "[会議]"
        .List(.ListCount - 1, 1) = RGB(0, 0, 0)        ' 黒
        .AddItem "[出張]"
        .List(.ListCount - 1, 1) = RGB(0, 112, 192)    ' 青
        .AddItem "[休暇]"
        .List(.ListCount - 1, 1) = RGB(0, 176, 80)     ' 緑
        .AddItem "[調整]"
        .List(.ListCount - 1, 1) = RGB(255, 0, 0)      ' 赤
        .AddItem "[その他]"
        .List(.ListCount - 1, 1) = RGB(112, 48, 160)   ' 紫

        .ListIndex = 0
    End With

    '===========================
    ' ⑥ メモ
    '===========================
    With Me.lblMemo
        .Caption = "メモ"
        .Left = 20
        .Top = 190
        .Width = 80
    End With

    With Me.txtMemo
        .Left = 100
        .Top = 185
        .Width = 160
        .Height = 60
        .MultiLine = True
        .ScrollBars = fmScrollBarsVertical
        .text = ""
    End With

    '===========================
    ' ⑦ 保存ボタン
    '===========================
    With Me.btnSave
        .Caption = "保存"
        .Left = 140
        .Top = 260
        .Width = 60
        .Height = 28
    End With

    '===========================
    ' ⑧ キャンセルボタン
    '===========================
    With Me.btnCancel
        .Caption = "キャンセル"
        .Left = 210
        .Top = 260
        .Width = 60
        .Height = 28
    End With

End Sub

Private Sub UserForm_Activate()

    ' 選択された日付を開始日・終了日にセット
    Me.lblDate.Caption = "選択日：" & Format(Me.selectedDate, "yyyy/mm/dd")

    Me.txtStartDate.Value = Format(Me.selectedDate, "yyyy/mm/dd")
    Me.txtEndDate.Value = Format(Me.selectedDate, "yyyy/mm/dd")

End Sub

Private Sub btnSave_Click()
    On Error GoTo ErrHandler

    '===========================
    ' ① 入力内容の検証
    '===========================
    Dim startDate As Date
    Dim endDate As Date
    Dim title As String
    Dim category As String
    Dim memo As String

    If Not IsDate(Me.txtStartDate.Value) Then
        MsgBox "開始日に有効な日付を入力してください。", vbExclamation
        Exit Sub
    End If

    If Not IsDate(Me.txtEndDate.Value) Then
        MsgBox "終了日に有効な日付を入力してください。", vbExclamation
        Exit Sub
    End If

    startDate = DateValue(Me.txtStartDate.Value)
    endDate = DateValue(Me.txtEndDate.Value)

    If startDate > endDate Then
        MsgBox "開始日は終了日より前または同日である必要があります。", vbExclamation
        Exit Sub
    End If

    title = Trim(Me.txtTitle.text)
    category = Trim(Me.cmbCategory.text)
    memo = Trim(Me.txtMemo.text)

    If title = "" Then
        MsgBox "タイトルを入力してください。", vbExclamation
        Exit Sub
    End If

    '===========================
    ' ② Events シートに保存
    '===========================
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Events")

    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).row + 1

    ws.Cells(nextRow, 1).Value = startDate
    ws.Cells(nextRow, 1).NumberFormat = "yyyy/mm/dd"

    ws.Cells(nextRow, 2).Value = endDate
    ws.Cells(nextRow, 2).NumberFormat = "yyyy/mm/dd"

    ws.Cells(nextRow, 3).Value = title
    ws.Cells(nextRow, 4).Value = category
    ws.Cells(nextRow, 5).Value = memo

    '===========================
    ' ③ カレンダーを再描画
    '===========================
    Call UserFormMain.LoadOneEventSheet(ThisWorkbook.Sheets("Calendar"), ws)

    '===========================
    ' ④ フォームを閉じる
    '===========================
    Unload Me
    Exit Sub

ErrHandler:
    MsgBox "エラーが発生しました: " & Err.Description, vbCritical
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
