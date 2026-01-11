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
        .AddItem "会議"
        .List(.ListCount - 1, 1) = RGB(0, 0, 0)        ' 黒
        .AddItem "出張"
        .List(.ListCount - 1, 1) = RGB(0, 112, 192)    ' 青
        .AddItem "休暇"
        .List(.ListCount - 1, 1) = RGB(0, 176, 80)     ' 緑
        .AddItem "調整"
        .List(.ListCount - 1, 1) = RGB(255, 0, 0)      ' 赤
        .AddItem "その他"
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

    ' 入力検証付きでイベントを保存し、カレンダーへ反映します
    Dim prevCalc As XlCalculation
    Dim prevScreen As Boolean
    prevCalc = Application.Calculation
    prevScreen = Application.ScreenUpdating

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    '===========================
    ' ① 入力内容を取得
    '===========================
    Dim startDate As Date
    Dim endDate As Date
    Dim title As String
    Dim category As String
    Dim memo As String

    If Not IsDate(Me.txtStartDate.Value) Then
        MsgBox "開始日に有効な日付を入力してください。", vbExclamation
        GoTo CleanExit
    End If
    If Not IsDate(Me.txtEndDate.Value) Then
        MsgBox "終了日に有効な日付を入力してください。", vbExclamation
        GoTo CleanExit
    End If

    startDate = DateValue(Me.txtStartDate.Value)
    endDate = DateValue(Me.txtEndDate.Value)

    If startDate > endDate Then
        MsgBox "開始日は終了日より前または同日である必要があります。", vbExclamation
        GoTo CleanExit
    End If

    title = Trim(Me.txtTitle.text)
    category = Trim(Me.cmbCategory.text)
    memo = Trim(Me.txtMemo.text)

    If title = "" Then
        MsgBox "タイトルを入力してください。", vbExclamation
        GoTo CleanExit
    End If

    '===========================
    ' ② イベント一覧シートに保存
    '===========================
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Events")
    On Error GoTo ErrHandler

    If ws Is Nothing Then
        MsgBox "Events シートが見つかりません。", vbCritical
        GoTo CleanExit
    End If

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
    ' ③ カレンダーに書き込む（期間ループ）
    '===========================
    Dim cal As Worksheet
    Set cal = ThisWorkbook.Sheets("Calendar")

    If cal Is Nothing Then
        MsgBox "Calendar シートが見つかりません。", vbCritical
        GoTo CleanExit
    End If

    Dim d As Date
    For d = startDate To endDate

        Dim targetCell As Range
        Set targetCell = FindDateCell(cal, d)

        If Not targetCell Is Nothing Then

            Dim text As String
            text = title

            If category <> "" Then
                text = text & vbCrLf & "[" & category & "]"
            End If

            If memo <> "" Then
                text = text & vbCrLf & memo
            End If

            ' 既存の内容があれば追記する
            If Trim(CStr(targetCell.Value)) <> "" Then
                targetCell.Value = CStr(targetCell.Value) & vbCrLf & text
            Else
                targetCell.Value = text
            End If

            targetCell.WrapText = True

            ' カテゴリの色があれば背景色に反映
            On Error Resume Next
            If Me.cmbCategory.ListIndex >= 0 Then
                Dim clr As Long
                clr = Me.cmbCategory.List(Me.cmbCategory.ListIndex, 1)
                If clr <> 0 Then targetCell.Interior.Color = clr
            End If
            On Error GoTo ErrHandler

        End If

    Next d

    '===========================
    ' ④ フォームを閉じる
    '===========================
    Unload Me

CleanExit:
    On Error Resume Next
    Application.ScreenUpdating = prevScreen
    Application.Calculation = prevCalc
    Exit Sub

ErrHandler:
    MsgBox "エラーが発生しました: " & Err.Description, vbCritical
    Resume CleanExit

End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub



