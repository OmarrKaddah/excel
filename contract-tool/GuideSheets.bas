Option Explicit

' Run MakeGuideSheets with the tool workbook open.
' It (re)builds two sheets styled like the Sales Sheet "Steps" box.

Public Sub MakeGuideSheets()
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    ' remove the sheet made by the older version
    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets("How to - Setup").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    MakeBox wb, "How to - Add Button", "Add to Quick Access (one time only)", Array( _
        "Unzip and save this file in a folder where it will stay, e.g. Documents", _
        "Right-click it > Properties > tick Unblock, then open it and click Enable Content", _
        "File > Options > Quick Access Toolbar", _
        "Choose commands from: Macros", _
        "Select RunContractTool > Add > OK")

    MakeBox wb, "How to - Use", "Using the FX Offer Letters window", Array( _
        "Make one copy of the sales sheet per client and put the copies in one folder", _
        "Keep this tool file outside that folder, then save and close the client files", _
        "Click the new button at the top of Excel to open the window", _
        "Client files folder > Browse: pick the folder with the client files", _
        "Offer to Purchase > Browse: pick that Word template (ADIB sells)", _
        "Offer to Sell > Browse: pick that Word template (ADIB buys)", _
        "Click Create letters and wait for the bar to finish", _
        "Open the new FX Letters folder: Word, PDF, master sheet and log.txt", _
        "Egypt holidays: click Edit holidays... in the window and add the dates")

    wb.Worksheets("How to - Add Button").Activate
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
