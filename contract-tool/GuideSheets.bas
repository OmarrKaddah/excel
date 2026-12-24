Option Explicit

' Run MakeGuideSheets with the tool workbook open.
' It (re)builds two sheets styled like the Sales Sheet "Steps" box.

Public Sub MakeGuideSheets()
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    MakeBox wb, "How to - Setup", "Setup Steps (one time only)", Array( _
        "Right-click the file > Properties > tick Unblock, open it and click Enable Content", _
        "View > Macros > Record Macro > store in Personal Macro Workbook > OK, then Stop Recording", _
        "Press Alt+F11", _
        "Drag ContractTool and frmContractTool onto VBAProject (PERSONAL.XLSB)", _
        "Press Ctrl+S and close the editor", _
        "File > Options > Quick Access Toolbar > Choose commands from: Macros", _
        "Select PERSONAL.XLSB!RunContractTool > Add > OK")

    MakeBox wb, "How to - Use", "Steps", Array( _
        "Put all client files in one folder and close them", _
        "Make sure each Client Rate shows a number and the file is saved", _
        "Click the tool button at the top of Excel", _
        "Choose the client folder and the two Word templates", _
        "Add Egypt holidays using Edit holidays", _
        "Click Create letters", _
        "Review the letters and log.txt in the new FX Letters folder")

    wb.Worksheets("How to - Setup").Activate
    MsgBox "Done. Two guide sheets were added.", vbInformation, "FX Offer Letters"
End Sub

Private Sub MakeBox(ByVal wb As Workbook, ByVal nm As String, ByVal head As String, ByVal steps As Variant)
    Dim ws As Worksheet, i As Long, r As Long

    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets(nm).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nm
    ActiveWindow.DisplayGridlines = False
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 12
    ws.Columns(1).ColumnWidth = 3
    ws.Columns(2).ColumnWidth = 85

    With ws.Range("B2")
        .Value = head
        .Font.Bold = True
        .Font.Size = 14
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(192, 0, 0)
        .HorizontalAlignment = xlCenter
    End With
    ws.Rows(2).RowHeight = 24

    r = 3
    For i = LBound(steps) To UBound(steps)
        With ws.Cells(r, 2)
            .Value = (i - LBound(steps) + 1) & ") " & steps(i)
            .Font.Bold = True
            .Font.Italic = True
        End With
        ws.Rows(r).RowHeight = 20
        r = r + 1
    Next i

    ws.Range(ws.Cells(2, 2), ws.Cells(r - 1, 2)).BorderAround LineStyle:=1, Weight:=2
    ws.Range("A1").Select
End Sub
