VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)

    On Error GoTo ErrHandler

    '===========================
    ' ★ A1 をダブルクリックした場合
    '===========================
    If Target.Address = "$A$1" Then
        Cancel = True
        UserFormMain.Show vbModeless
        Exit Sub
    End If

    '===========================
    ' ★ カレンダー日付セルの場合
    '===========================
    If Intersect(Target, Me.Range("A2:G7")) Is Nothing Then Exit Sub

    ' 単一セル以外は無視
    If Target.Cells.CountLarge <> 1 Then Exit Sub

    ' 空セルは無視
    If Trim(CStr(Target.Value)) = "" Then Exit Sub

    Cancel = True

    Dim baseDate As Date
    If IsError(Me.Range("A1").Value) Or Not IsDate(Me.Range("A1").Value) Then
        MsgBox "A1 にその月の基準日が設定されていません。", vbExclamation
        Exit Sub
    End If
    baseDate = DateValue(Me.Range("A1").Value)

    '===========================
    ' ★ 先頭行を取り出す（改行があってもOK）
    '===========================
    Dim firstLine As String
    If InStr(CStr(Target.Value), vbCrLf) > 0 Then
        firstLine = Split(CStr(Target.Value), vbCrLf)(0)
    Else
        firstLine = CStr(Target.Value)
    End If
    firstLine = Trim(firstLine)

    '===========================
    ' ★ 先頭行をスペースで分割し、右から数字を探す
    '===========================
    Dim parts() As String
    parts = Split(firstLine, " ")

    Dim idx As Long
    Dim numText As String
    numText = ""

    For idx = UBound(parts) To LBound(parts) Step -1
        If Trim(parts(idx)) <> "" Then
            If IsNumeric(parts(idx)) Then
                numText = Trim(parts(idx))
                Exit For
            End If
        End If
    Next idx

    ' 数字が見つからなければ終了
    If numText = "" Then Exit Sub

    Dim dayNum As Long
    dayNum = CLng(numText)

    '===========================
    ' ★ 日付を作成
    '===========================
    Dim selectedDate As Date
    selectedDate = DateSerial(Year(baseDate), Month(baseDate), dayNum)

    '===========================
    ' ★ フォームを開く
    '===========================

    UserFormEvent.selectedDate = selectedDate
    UserFormEvent.Show
    Exit Sub

ErrHandler:
    MsgBox "エラー: " & Err.Description, vbCritical
    Exit Sub

End Sub


