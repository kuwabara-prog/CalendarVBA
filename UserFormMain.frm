VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserFormMain 
   Caption         =   "MyCalendar"
   ClientHeight    =   2235
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4230
   OleObjectBlob   =   "UserFormMain.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "UserFormMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()

    '--- フォームの基本設定 ---
    Me.Caption = "カレンダー作成"
    Me.Width = 300
    Me.Height = 200

    '--- 年選択ラベル ---
    With lblYear
        .Caption = "年:"
        .Left = 20
        .Top = 10
        .Width = 30
    End With

    '--- 年選択コンボ ---
    With cmbYear
        .Left = 60
        .Top = 6
        .Width = 80

        '今年?5年後まで
        Dim y As Long
        For y = Year(Date) - 1 To Year(Date) + 5
            .AddItem y
        Next y

        .Value = Year(Date)
    End With

    '--- 月選択ラベル ---
    With lblMonth
        .Caption = "月:"
        .Left = 20
        .Top = 40
        .Width = 30
    End With

    '--- 月選択コンボ ---
    With cmbMonth
        .Left = 60
        .Top = 36
        .Width = 80

        Dim m As Long
        For m = 1 To 12
            .AddItem m
        Next m

        .Value = Month(Date)
    End With

    With ChkGoogle
        .Caption = "Google予定表"
        .Left = 160
        .Top = 30
        .Width = 150
        .Height = 30
    End With

    With btnGenerate
        .Caption = "カレンダー作成"
        .Left = 70
        .Top = 70
        .Width = 150
        .Height = 30
    End With

    With btnGoogleRead
        .Caption = "Google読み込み"
        .Left = 70
        .Top = 110
        .Width = 150
        .Height = 30
    End With

End Sub

Private Sub btnGenerate_Click()

    Dim y As Long
    Dim m As Long
    Dim husei As Boolean

    '--- 年月の取得 ---
    If Me.Controls("cmbYear").Value = "" Then
        husei = True
    Else
        y = CLng(Me.Controls("cmbYear").Value)
        If y < 1900 Or y > 2100 Then
            husei = True
        End If
    End If
    
    If Me.Controls("cmbMonth").Value = "" Then
        husei = True
    Else
        m = CLng(Me.Controls("cmbMonth").Value)
        If m < 1 Or m > 12 Then
            husei = True
        End If
    End If

    '--- カレンダー描画処理を呼び出す ---
    If husei Then
        MsgBox "月日の値が不正です", vbExclamation
    Else
        Call DrawCalendar(y, m)
    End If
End Sub

Public Sub DrawCalendar(ByVal y As Long, ByVal m As Long)

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Calendar")
    On Error GoTo 0

    If ws Is Nothing Then
        MsgBox "Calendar シートが見つかりません。", vbCritical
        Exit Sub
    End If

    '--- ① シート初期化 ---
    ws.Cells.Clear
    ws.PageSetup.Orientation = xlLandscape
    ws.PageSetup.Zoom = False
    ws.PageSetup.FitToPagesWide = 1
    ws.PageSetup.FitToPagesTall = 1

    '--- ② タイトル ---
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Value = y & "年 " & m & "月"
    ws.Range("A1").HorizontalAlignment = xlLeft

    '--- ③ 曜日行 ---
    Dim days As Variant
    days = Array("日", "月", "火", "水", "木", "金", "土")

    Dim c As Long
    For c = 0 To 6
        ws.Cells(2, c + 1).Value = days(c)
        ws.Cells(2, c + 1).Font.Bold = True
        ws.Cells(2, c + 1).HorizontalAlignment = xlCenter
        ws.Cells(2, c + 1).Interior.Color = RGB(240, 240, 240)
    Next c

    '--- ④ セルサイズ ---
    Dim scaleRate As Double: scaleRate = 1.2

    For c = 1 To 7
        ws.Columns(c).ColumnWidth = 15 * scaleRate
    Next c

    Dim r As Long
    For r = 3 To 8
        ws.Rows(r).RowHeight = 70 * scaleRate
    Next r

    '--- ⑤ 日付枠だけ配置（中身は書かない） ---
    Dim firstDay As Date: firstDay = DateSerial(y, m, 1)
    Dim startCol As Long: startCol = Weekday(firstDay, vbSunday)
    Dim lastDay As Long: lastDay = Day(DateSerial(y, m + 1, 0))

    Dim curRow As Long: curRow = 3
    Dim curCol As Long: curCol = startCol

    Dim d As Long
    For d = 1 To lastDay

        Dim dt As Date: dt = DateSerial(y, m, d)

        '--- 枠線だけ ---
        ws.Cells(curRow, curCol).Borders.LineStyle = xlContinuous

        '--- 背景色だけ（祝日・土日） ---
        Dim hName As String
        hName = IsHoliday(dt)

        If hName <> "" Then
            ws.Cells(curRow, curCol).Interior.Color = RGB(255, 230, 230)
        Else
            If curCol = 1 Then
                ws.Cells(curRow, curCol).Interior.Color = RGB(255, 230, 230)
            ElseIf curCol = 7 Then
                ws.Cells(curRow, curCol).Interior.Color = RGB(220, 230, 255)
            End If
        End If

        '次へ
        curCol = curCol + 1
        If curCol > 7 Then
            curCol = 1
            curRow = curRow + 1
        End If

    Next d

    '--- ⑥ 中身はイベント側で描く ---
    Call LoadEventsToCalendar

End Sub

Public Function IsHoliday(ByVal targetDate As Date) As String
    Dim y As Long, m As Long, d As Long
    y = Year(targetDate)
    m = Month(targetDate)
    d = Day(targetDate)

    '--- 固定祝日 ---
    Select Case m & "/" & d
        Case "1/1":   IsHoliday = "元日"
        Case "2/11":  IsHoliday = "建国記念の日"
        Case "4/29":  IsHoliday = "昭和の日"
        Case "5/3":   IsHoliday = "憲法記念日"
        Case "5/4":   IsHoliday = "みどりの日"
        Case "5/5":   IsHoliday = "こどもの日"
        Case "11/3":  IsHoliday = "文化の日"
        Case "11/23": IsHoliday = "勤労感謝の日"
    End Select

    '--- 天皇誕生日 ---
    If m = 2 And d = 23 Then IsHoliday = "天皇誕生日"

    '--- ハッピーマンデー ---
    If m = 1 And Weekday(targetDate) = vbMonday And d >= 8 And d <= 14 Then
        IsHoliday = "成人の日"
    End If

    If m = 7 And Weekday(targetDate) = vbMonday And d >= 15 And d <= 21 Then
        IsHoliday = "海の日"
    End If

    If m = 9 And Weekday(targetDate) = vbMonday And d >= 15 And d <= 21 Then
        IsHoliday = "敬老の日"
    End If

    If m = 10 And Weekday(targetDate) = vbMonday And d >= 8 And d <= 14 Then
        IsHoliday = "スポーツの日"
    End If

    '--- 振替休日 ---
    If Weekday(targetDate) = vbMonday Then
        Dim prevName As String
        prevName = IsHoliday(DateAdd("d", -1, targetDate))
        If prevName <> "" Then
            IsHoliday = "振替休日"
        End If
    End If
End Function

Sub LoadEventsToCalendar()

    Dim wsCal As Worksheet
    On Error Resume Next
    Set wsCal = ThisWorkbook.Sheets("Calendar")
    On Error GoTo 0

    If wsCal Is Nothing Then
        MsgBox "Calendar シートが見つかりません。", vbCritical
        Exit Sub
    End If

    '=== 読み込むイベントシートを決定 ===
    Dim eventSheets As Collection
    Set eventSheets = New Collection

    On Error Resume Next
    eventSheets.Add ThisWorkbook.Sheets("Events")   '常に読み込む
    If Err.Number <> 0 Then
        MsgBox "Events シートが見つかりません。", vbCritical
        Exit Sub
    End If
    Err.Clear

    If ChkGoogle.Value = True Then
        On Error Resume Next
        eventSheets.Add ThisWorkbook.Sheets("GoogleEvents") 'Googleも追加
        If Err.Number <> 0 Then
            Err.Clear
            ' 存在しない場合はスキップ
        End If
        On Error GoTo 0
    End If
    On Error GoTo 0

    '=== すべてのイベントシートを順番に読み込む ===
    Dim wsEvents As Worksheet
    For Each wsEvents In eventSheets
        LoadOneEventSheet wsCal, wsEvents
    Next wsEvents

End Sub

Public Sub LoadOneEventSheet(wsCal As Worksheet, wsEvents As Worksheet)
    '=== 高速化スイッチ OFF ===
    Dim prevCalc As XlCalculation
    prevCalc = Application.Calculation

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False

    On Error GoTo FINALLY
    
    Dim monthBase As Date
    Dim monthStart As Date, monthEnd As Date
    Dim daysInMonth As Long

    Dim events() As String
    Dim lastRow As Long
    Dim i As Long
    Dim d As Date, dStart As Date, dEnd As Date

    Dim startDate As Date, endDate As Date
    Dim title As String, category As String, memo As String
    Dim eventText As String

    Dim row As Long, col As Long
    Dim baseWeekday As Long
    Dim offset As Long

    '=== このシートの月情報 ===
    If Not IsDate(wsCal.Range("A1").Value) Then Exit Sub
    monthBase = DateValue(wsCal.Range("A1").Value)

    monthStart = DateSerial(Year(monthBase), Month(monthBase), 1)
    monthEnd = DateSerial(Year(monthBase), Month(monthBase) + 1, 0)
    daysInMonth = Day(monthEnd)

    '=== ① 日付配列を確保（空からスタート） ===
    ReDim events(1 To daysInMonth)

    '=== ② 既存セルの中身を読み込む（必ず events(i) にセット） ===
    baseWeekday = Weekday(monthStart, vbSunday)
    
    For i = 1 To daysInMonth
    
        offset = (i - 1) + (baseWeekday - 1)
        row = Int(offset / 7) + 3
        col = (offset Mod 7) + 1
    
        Dim cellText As String
        cellText = CStr(wsCal.Cells(row, col).Value)
    
        If Trim(cellText) = "" Then
            '=== 初期値（日付＋祝日）を events(i) に入れる ===
            Dim initText As String
            initText = CStr(i)
    
            Dim hName As String
            hName = IsHoliday(DateSerial(Year(monthBase), Month(monthBase), i))
            If hName <> "" Then
                initText = initText & vbCrLf & hName
            End If
    
            events(i) = initText
    
        Else
            '=== セルに何かある → そのまま events(i) に入れる ===
            events(i) = cellText
        End If
    
    Next i
    
    '=== ③ イベント一覧の最終行 ===
    lastRow = wsEvents.Cells(wsEvents.Rows.Count, "A").End(xlUp).row

    '=== ④ イベント総数ループ（Gotoなし） ===
    For i = 2 To lastRow

        If IsDate(wsEvents.Cells(i, 1).Value) Then
            startDate = DateValue(wsEvents.Cells(i, 1).Value)

            If IsDate(wsEvents.Cells(i, 2).Value) Then
                endDate = DateValue(wsEvents.Cells(i, 2).Value)
            Else
                endDate = startDate
            End If

            If Not (endDate < monthStart Or startDate > monthEnd) Then

                If startDate < monthStart Then dStart = monthStart Else dStart = startDate
                If endDate > monthEnd Then dEnd = monthEnd Else dEnd = endDate

                title = CStr(wsEvents.Cells(i, 3).Value)
                category = CStr(wsEvents.Cells(i, 4).Value)
                If wsEvents.Cells(i, 5).Value = "" Then
                    memo = CStr(wsEvents.Cells(i, 5).Value)
                Else
                    memo = ":" & CStr(wsEvents.Cells(i, 5).Value)
                End If
                
                If Trim(category) = "" Then category = "[Google]"

                eventText = category & title & memo
                
                '=== 期間分ループして日付配列に追加（後ろに積むだけ） ===
                For d = dStart To dEnd
                    Dim idx As Long: idx = Day(d)
                    events(idx) = events(idx) & vbCrLf & eventText
                Next d
            End If
        End If

    Next i

    '=== ⑤ 日付ループ → カレンダーへ書き込み ===
    For i = 1 To daysInMonth
    
        offset = (i - 1) + (baseWeekday - 1)
        row = Int(offset / 7) + 3
        col = (offset Mod 7) + 1
    
        If events(i) <> "" Then
            wsCal.Cells(row, col).Value = events(i)
        End If
    
        With wsCal.Cells(row, col)
            .WrapText = True
            .VerticalAlignment = xlTop
            .HorizontalAlignment = xlLeft
            .Font.name = "Meiryo UI"
            .Font.Size = 9
        End With
    
        '=== ★ カラーリング処理 ===
        Dim txt As String
        Dim lines() As String
        Dim v As Variant
        Dim oneLine As String
        Dim startPos As Long
        Dim bg As Long
        Dim work_category As String
        
        txt = CStr(wsCal.Cells(row, col).Value)
        lines = Split(txt, vbCrLf)
        startPos = 1
        hName = IsHoliday(DateSerial(Year(monthBase), Month(monthBase), i))

        '=== 背景色取得 ===
        bg = wsCal.Cells(row, col).Interior.Color

        Dim lineIndex As Long
        lineIndex = 0

        For Each v In lines
            oneLine = CStr(v)
            If InStr(oneLine, "[") > 0 Then
                work_category = Mid(oneLine, InStr(oneLine, "["), InStr(oneLine, "]") - InStr(oneLine, "[") + 1)
            Else
                work_category = ""
            End If
            
            '=== 1行目（日付数字）のカラーリング ===
            If lineIndex = 0 Then
                ' 日曜背景（例：薄赤系）
                If bg = RGB(255, 230, 230) Then
                    wsCal.Cells(row, col).Characters(startPos, Len(oneLine)).Font.Color = RGB(255, 0, 0)

                ' 土曜背景（例：薄青系）
                ElseIf bg = RGB(220, 230, 255) Then
                    wsCal.Cells(row, col).Characters(startPos, Len(oneLine)).Font.Color = RGB(0, 0, 255)

                ' それ以外 → 黒
                Else
                    wsCal.Cells(row, col).Characters(startPos, Len(oneLine)).Font.Color = RGB(0, 0, 0)
                End If
'
            '=== 祝日（赤） ===
            ElseIf oneLine = hName Then
                wsCal.Cells(row, col).Characters(startPos, Len(oneLine)).Font.Color = RGB(255, 0, 0)

            '=== カテゴリーカラー ===
            ElseIf work_category <> "" Then
                wsCal.Cells(row, col).Characters(startPos, Len(oneLine)).Font.Color = GetCategoryColor(work_category)
            End If

            startPos = startPos + Len(oneLine) + Len(vbCrLf)
            lineIndex = lineIndex + 1
        Next v
    
    Next i

FINALLY:
    '=== 高速化スイッチ ON（必ず戻す） ===
    Application.ScreenUpdating = True
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    
End Sub

Private Sub btnGoogleRead_Click()
    Dim f As Variant
    Dim lines As Variant
    Dim ws As Worksheet
    Dim i As Long
    Dim row As Long: row = 2

    Dim inEvent As Boolean
    Dim startDate As String, endDate As String
    Dim summary As String, desc As String
    Dim isAllDay As Boolean

    Dim line As String

    '=== ファイル選択 ===
    f = Application.GetOpenFilename("ICSファイル (*.ics), *.ics")
    If f = False Then
        MsgBox "キャンセルされました"
        Exit Sub
    End If

    lines = ReadAllLines(CStr(f))   ' UTF-8 + folding 復元済み

    Set ws = ThisWorkbook.Sheets("GoogleEvents")
    ws.Cells.ClearContents
    ws.Range("A1:D1").Value = Array("開始日", "終了日", "タイトル", "メモ")

    For i = LBound(lines) To UBound(lines)
        line = lines(i)
        ' 行末の CR/LF を除去（folding は壊さない）
        line = Replace(line, vbCr, "")
        line = Replace(line, vbLf, "")

        If line = "BEGIN:VEVENT" Then
            inEvent = True
            startDate = ""
            endDate = ""
            summary = ""
            desc = ""
            isAllDay = False

        ElseIf line = "END:VEVENT" Then
            '=== 終日イベントの書き込み ===
            If isAllDay Then
                ws.Cells(row, 1).Value = DateValue(IcsToDate(startDate))
                ws.Cells(row, 2).Value = DateValue(IcsToDate(endDate) - 1)
            Else
                ws.Cells(row, 1).Value = IcsToDate(startDate)
                ws.Cells(row, 2).Value = IcsToDate(endDate)
            End If

            ws.Cells(row, 3).Value = summary
            'ws.Cells(row, 4).Value = desc

            row = row + 1
            inEvent = False

        ElseIf inEvent Then
            '=== 終日イベント（VALUE=DATE） ===
            If Left(line, 19) = "DTSTART;VALUE=DATE:" Then
                startDate = Mid(line, 20)
                isAllDay = True
            ElseIf Left(line, 17) = "DTEND;VALUE=DATE:" Then
                endDate = Mid(line, 18)
            ElseIf Left(line, 8) = "DTSTART:" Then
                startDate = Mid(line, 9)
            ElseIf Left(line, 6) = "DTEND:" Then
                endDate = Mid(line, 7)
            ElseIf Left(line, 8) = "SUMMARY:" Then
                summary = Mid(line, 9)
            ElseIf Left(line, 12) = "DESCRIPTION:" Then
                desc = Mid(line, 13)
            End If
        End If
    Next

    '=== 開始日でソート ===
    With ws.Sort
        .SortFields.Clear
        .SortFields.Add key:=ws.Range("A2"), SortOn:=xlSortOnValues, Order:=xlAscending
        .SetRange ws.Range("A1").CurrentRegion
        .Header = xlYes
        .Apply
    End With

End Sub

Function ReadAllLines(path As String) As Variant
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")

    '=== UTF-8 で読み込む ===
    stm.Type = 1 'binary
    stm.Open
    stm.LoadFromFile path

    '=== UTF-8 → Unicode 変換 ===
    stm.Position = 0
    stm.Type = 2 'text
    stm.Charset = "UTF-8"

    Dim txt As String
    txt = stm.ReadText
    stm.Close

    '=== 行分割 ===
    Dim rawLines As Variant
    rawLines = Split(txt, vbCrLf)

    '=== 行継続（folding）復元 ===
    Dim fixed() As String
    ReDim fixed(0 To UBound(rawLines))

    Dim i As Long, idx As Long
    idx = 0

    For i = LBound(rawLines) To UBound(rawLines)
        Dim line As String
        line = rawLines(i)

        If Len(line) > 0 And Left$(line, 1) = " " Then
            fixed(idx - 1) = fixed(idx - 1) & Mid$(line, 2)
        Else
            fixed(idx) = line
            idx = idx + 1
        End If
    Next i

    ReDim Preserve fixed(0 To idx - 1)
    ReadAllLines = fixed
End Function

Function IcsToDate(s As String) As Date
    Dim y As Integer, m As Integer, d As Integer
    Dim hh As Integer, mm As Integer, ss As Integer
    Dim dt As Date

    '=== 終日イベント（VALUE=DATE） ===
    If Len(s) = 8 Then
        y = CInt(Left$(s, 4))
        m = CInt(Mid$(s, 5, 2))
        d = CInt(Mid$(s, 7, 2))
        IcsToDate = DateSerial(y, m, d)
        Exit Function
    End If

    '=== 時間付き ===
    y = CInt(Left$(s, 4))
    m = CInt(Mid$(s, 5, 2))
    d = CInt(Mid$(s, 7, 2))

    hh = CInt(Mid$(s, 10, 2))
    mm = CInt(Mid$(s, 12, 2))
    ss = CInt(Mid$(s, 14, 2))

    dt = DateSerial(y, m, d) + TimeSerial(hh, mm, ss)

    '=== UTC → JST ===
    If Right$(s, 1) = "Z" Then
        dt = dt + TimeSerial(9, 0, 0)
    End If

    IcsToDate = dt
End Function

Private Function GetCategoryColor(cat As String) As Long

    ' Google は固定色
    If cat = "[Google]" Then
        GetCategoryColor = RGB(100, 100, 100)
        Exit Function
    End If

    ' 仕事カテゴリは cmbCategory の 2列目に色が入っている
    Dim i As Long
    For i = 0 To UserFormEvent.cmbCategory.ListCount - 1
        If UserFormEvent.cmbCategory.List(i, 0) = cat Then
            GetCategoryColor = UserFormEvent.cmbCategory.List(i, 1)
            Exit Function
        End If
    Next i

    ' 見つからなければ黒
    GetCategoryColor = RGB(0, 0, 0)

End Function

