Attribute VB_Name = "Calender"

Option Explicit

Function FindDateCell(ws As Worksheet, targetDate As Date) As Range

    Dim baseDate As Date
    Dim cellDate As Date
    Dim c As Range
    Dim dayNum As Long
    Dim s As String
    Dim i As Long


    Set FindDateCell = Nothing

    ' A1 が有効な日付であることを確認
    If IsError(ws.Range("A1").Value) Then Exit Function
    If Not IsDate(ws.Range("A1").Value) Then Exit Function

    baseDate = DateValue(ws.Range("A1").Value) ' その月の1日

    For Each c In ws.Range("A2:G7").Cells
        s = Trim(CStr(c.Value))
        If s = "" Then
            dayNum = 0
        Else
            ' 先頭から数字を取り出す（例: "12 会議" → 12）
            dayNum = 0
            For i = 1 To Len(s)
                If Mid$(s, i, 1) >= "0" And Mid$(s, i, 1) <= "9" Then
                    dayNum = dayNum * 10 + CLng(Mid$(s, i, 1))
                Else
                    Exit For
                End If
            Next i
        End If

        If dayNum > 0 Then
            cellDate = DateSerial(Year(baseDate), Month(baseDate), dayNum)
            If cellDate = targetDate Then
                Set FindDateCell = c
                Exit Function
            End If
        End If
    Next c

End Function
