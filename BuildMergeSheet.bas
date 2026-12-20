Option Explicit

' Builds a formatted "Merge" sheet from "Sales Sheet" for the Word mail merge.
' Needs Excel 365 / 2021 (dynamic arrays).
'
' Reads from Sales Sheet:
'   B3:D...  Notional / Maturity Date / Client Rate (one row per deal)
'   S2       Value Date
'   S15      Client Name
'   S16      Client RIM
'   S17      Client EGP account no.
'   S18      Client USD account no.

Sub BuildMergeSheet()
    Const SRC As String = "'Sales Sheet'!"
    Dim wb As Workbook, ws As Worksheet
    Dim hdr As Variant, i As Long, n As Long

    Set wb = ActiveWorkbook

    ' Holidays sheet (Egypt + US holiday dates go in column A)
    Dim hs As Worksheet
    On Error Resume Next
    Set hs = wb.Worksheets("Holidays")
    On Error GoTo 0
    If hs Is Nothing Then
        Set hs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        hs.Name = "Holidays"
        hs.Range("A1").Value = "Holiday date (Egypt + US)"
        hs.Range("A1").Font.Bold = True
        hs.Columns("A").ColumnWidth = 26
        hs.Range("A2:A300").NumberFormat = "dd-mmm-yyyy"
    End If

    On Error Resume Next
    Set ws = wb.Worksheets("Merge")
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets("Sales Sheet"))
        ws.Name = "Merge"
    Else
        ws.Cells.Clear
    End If

    ' ---- headers ----
    hdr = Array("Notional", "MaturityDate", "ClientRate", "SettlementDate", _
                "ClientName", "RIM", "RefNo", "ValueDate", "EGPAcc", "USDAcc")
    For i = 0 To UBound(hdr)
        ws.Cells(1, i + 1).Value = hdr(i)
    Next i

    ' ---- formulas (row 2 only, they spill down by themselves) ----
    ws.Range("A2").Formula2 = "=FILTER(" & SRC & "B3:D200," & SRC & "B3:B200<>"""")"
    ws.Range("D2").Formula2 = "=WORKDAY.INTL(INDEX(A2#,,2)+0,-2,""0000111"",Holidays!$A$2:$A$300)"
    ws.Range("E2").Formula2 = "=EXPAND(" & SRC & "S15,ROWS(A2#),1," & SRC & "S15)"
    ws.Range("F2").Formula2 = "=EXPAND(" & SRC & "S16,ROWS(A2#),1," & SRC & "S16)"
    ws.Range("G2").Formula2 = "=F2#&""-""&TEXT(SEQUENCE(ROWS(A2#)),""00"")"
    ws.Range("H2").Formula2 = "=EXPAND(" & SRC & "S2,ROWS(A2#),1," & SRC & "S2)"
    ws.Range("I2").Formula2 = "=EXPAND(" & SRC & "S17,ROWS(A2#),1," & SRC & "S17)"
    ws.Range("J2").Formula2 = "=EXPAND(" & SRC & "S18,ROWS(A2#),1," & SRC & "S18)"

    ' ---- number formats ----
    ws.Range("A2:A200").NumberFormat = "#,##0"
    ws.Range("B2:B200").NumberFormat = "dd-mmm-yyyy"
    ws.Range("C2:C200").NumberFormat = "0.0000"
    ws.Range("D2:D200").NumberFormat = "dd-mmm-yyyy"
    ws.Range("F2:F200").NumberFormat = "0"
    ws.Range("H2:H200").NumberFormat = "dd-mmm-yyyy"
    ws.Range("I2:J200").NumberFormat = "0"

    ' ---- look ----
    With ws.Range("A1:J1")
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = RGB(31, 56, 100)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .RowHeight = 24
    End With

    ws.Range("A2:J200").HorizontalAlignment = xlCenter
    ws.Columns("A:J").ColumnWidth = 18
    ws.Columns("E").ColumnWidth = 36
    ws.Columns("I:J").ColumnWidth = 20
    ws.Tab.Color = RGB(31, 56, 100)

    ' borders only around the filled deal rows
    On Error Resume Next
    n = ws.Range("A2").SpillingToRange.Rows.Count
    On Error GoTo 0
    If n > 0 Then
        With ws.Range("A1:J" & n + 1).Borders
            .LineStyle = xlContinuous
            .Color = RGB(191, 191, 191)
        End With
        ' light banding on every other deal row
        For i = 3 To n + 1 Step 2
            ws.Range("A" & i & ":J" & i).Interior.Color = RGB(242, 246, 252)
        Next i
    End If

    ' freeze the header row
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    ActiveWindow.DisplayGridlines = False

    MsgBox "Merge sheet built: " & n & " deal(s)." & vbCrLf & _
           "Save the workbook, then run the mail merge in Word.", vbInformation
End Sub
