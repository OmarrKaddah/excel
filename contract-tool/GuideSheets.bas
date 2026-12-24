Option Explicit

' Run MakeGuideSheets once in the workbook that carries the tool.
' It creates two sheets: "How to - Setup" and "How to - Use".
' Running it again rebuilds them.

Private mStep As Long

Public Sub MakeGuideSheets()
    Dim wb As Workbook
    Set wb = ActiveWorkbook
    Application.DisplayAlerts = False
    DropSheet wb, "How to - Setup"
    DropSheet wb, "How to - Use"
    Application.DisplayAlerts = True
    BuildSetup wb
    BuildUse wb
    wb.Worksheets("How to - Setup").Activate
    MsgBox "Done. Two guide sheets were added.", vbInformation, "FX Offer Letters"
End Sub

Private Sub DropSheet(ByVal wb As Workbook, ByVal nm As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(nm)
    On Error GoTo 0
    If Not ws Is Nothing Then
        If wb.Worksheets.Count > 1 Then ws.Delete
    End If
End Sub

Private Function NewSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nm
    ws.Cells.Font.Name = "Arial"
    ws.Cells.Font.Size = 11
    ws.Columns(1).ColumnWidth = 5
    ws.Columns(2).ColumnWidth = 105
    ws.Columns(2).WrapText = True
    ws.Cells.VerticalAlignment = xlTop
    ActiveWindow.DisplayGridlines = False
    mStep = 0
    Set NewSheet = ws
End Function

' kind: T = title, H = section heading, S = numbered step, N = note, B = bullet
Private Sub GPut(ByVal ws As Worksheet, ByRef r As Long, ByVal kind As String, ByVal txt As String)
    Select Case kind
        Case "T"
            ws.Cells(r, 1).Value = txt
            ws.Cells(r, 1).Font.Size = 18
            ws.Cells(r, 1).Font.Bold = True
            ws.Rows(r).RowHeight = 30
            r = r + 1
        Case "H"
            r = r + 1
            mStep = 0
            ws.Cells(r, 1).Value = txt
            With ws.Range(ws.Cells(r, 1), ws.Cells(r, 2))
                .Interior.Color = RGB(31, 56, 100)
                .Font.Color = RGB(255, 255, 255)
                .Font.Bold = True
            End With
            ws.Rows(r).RowHeight = 22
            r = r + 1
        Case "S"
            mStep = mStep + 1
            ws.Cells(r, 1).Value = mStep
            ws.Cells(r, 1).HorizontalAlignment = xlCenter
            ws.Cells(r, 1).Font.Bold = True
            ws.Cells(r, 2).Value = txt
            ws.Rows(r).AutoFit
            r = r + 1
        Case "B"
            ws.Cells(r, 1).Value = "-"
            ws.Cells(r, 1).HorizontalAlignment = xlCenter
            ws.Cells(r, 2).Value = txt
            ws.Rows(r).AutoFit
            r = r + 1
        Case "N"
            ws.Cells(r, 2).Value = txt
            ws.Cells(r, 2).Font.Italic = True
            ws.Cells(r, 2).Font.Color = RGB(89, 89, 89)
            ws.Cells(r, 2).Interior.Color = RGB(242, 242, 242)
            ws.Rows(r).AutoFit
            r = r + 1
    End Select
End Sub

Private Sub BuildSetup(ByVal wb As Workbook)
    Dim ws As Worksheet, r As Long
    Set ws = NewSheet(wb, "How to - Setup")
    r = 1
    GPut ws, r, "T", "FX Offer Letters tool - one-time setup"
    GPut ws, r, "N", "Do this once on each PC. Afterwards the button stays in Excel and you only follow the 'How to - Use' sheet."

    GPut ws, r, "H", "Part A - Allow the macros"
    GPut ws, r, "S", "Save this file as an Excel Macro-Enabled Workbook (.xlsm). A normal .xlsx cannot keep the tool."
    GPut ws, r, "S", "If the file came by email: close it, right-click the file in File Explorer > Properties > tick Unblock > OK. Then open it again."
    GPut ws, r, "S", "If Excel shows a yellow bar saying macros are disabled, click Enable Content."
    GPut ws, r, "N", "If your bank PC blocks macros completely, ask IT to allow this file or to add its folder as a Trusted Location."

    GPut ws, r, "H", "Part B - Copy the tool into your Personal Macro Workbook (so it works in every Excel window)"
    GPut ws, r, "S", "If you have never used macros: View > Macros > Record Macro. Under Store macro in choose Personal Macro Workbook, click OK, then View > Macros > Stop Recording. This creates PERSONAL.XLSB."
    GPut ws, r, "S", "Press Alt+F11 to open the Visual Basic editor. Press Ctrl+R if the left panel is hidden."
    GPut ws, r, "S", "In the left panel, open this file's project (named VBAProject followed by this file's name) and open its Modules and Forms folders."
    GPut ws, r, "S", "Drag the module named ContractTool onto VBAProject (PERSONAL.XLSB). Dragging makes a copy; the original stays here."
    GPut ws, r, "S", "Drag the form named frmContractTool (under Forms) onto VBAProject (PERSONAL.XLSB) the same way."
    GPut ws, r, "N", "If dragging does not work: right-click the item > Export File, save it, then right-click VBAProject (PERSONAL.XLSB) > Import File and pick it. Do this for both items."
    GPut ws, r, "S", "Click VBAProject (PERSONAL.XLSB), then Debug > Compile VBAProject. If the menu item is greyed out afterwards, it compiled with no errors."
    GPut ws, r, "S", "Press Ctrl+S, close the editor. When you close Excel later, click Save if it asks about the Personal Macro Workbook."

    GPut ws, r, "H", "Part C - Add the button to the Quick Access Toolbar (one time, per PC)"
    GPut ws, r, "S", "Click File > Options > Quick Access Toolbar."
    GPut ws, r, "S", "Under Choose commands from, select Macros."
    GPut ws, r, "S", "Select PERSONAL.XLSB!RunContractTool in the list and click Add >>."
    GPut ws, r, "S", "Optional: select it in the right-hand list, click Modify..., pick an icon and type the name FX Letters. Click OK."
    GPut ws, r, "S", "Click OK. The button now sits at the top-left of every Excel window."
    GPut ws, r, "N", "Why this is manual: the Quick Access Toolbar is a setting of Excel on each PC, not part of a workbook, so it cannot travel inside this file."

    GPut ws, r, "H", "Check that it worked"
    GPut ws, r, "S", "Close every client Excel file, then click the new button. A window titled FX Offer Letters should open."
    GPut ws, r, "S", "If you get 'cannot run the macro' or nothing happens, repeat Part A and Part B. Part B must show ContractTool and frmContractTool under PERSONAL.XLSB."
    ws.Range("A1").Select
End Sub

Private Sub BuildUse(ByVal wb As Workbook)
    Dim ws As Worksheet, r As Long
    Set ws = NewSheet(wb, "How to - Use")
    r = 1
    GPut ws, r, "T", "FX Offer Letters tool - how to use it"
    GPut ws, r, "N", "Makes one Word letter and one PDF per deal, from the client Excel files, plus a master workbook of all deals."

    GPut ws, r, "H", "Before each run"
    GPut ws, r, "S", "Put all the client workbooks in one folder. Each must have a sheet named exactly Sales Sheet."
    GPut ws, r, "S", "In each Sales Sheet fill: Value date, FX Spot, Way / Side for ADIB (Buy or Sell), Client Name, Client RIM, Client EGP acc number, Client USD Acc number, and the deal rows (Notional Amount, Maturity Date, Client Rate)."
    GPut ws, r, "S", "Make sure Client Rate shows a number. If it comes from a formula linked to Reuters or the Calc sheet, open the file, wait until the rate shows, save, then close."
    GPut ws, r, "S", "Save and close every client file. Files left open in Excel can be skipped."
    GPut ws, r, "S", "Holidays: each client file gets a sheet named Holidays with US bank holidays the first time. Paste the Egypt holiday dates into column A (from A2, one date per row). Fridays and Saturdays are skipped automatically."

    GPut ws, r, "H", "Run it"
    GPut ws, r, "S", "Click the FX Letters button at the top-left of Excel."
    GPut ws, r, "S", "Click Browse... three times: the client files folder, the Offer to Purchase Word template, and the Offer to Sell Word template. The tool remembers them next time."
    GPut ws, r, "S", "Optional: click Edit holidays... to review the dates."
    GPut ws, r, "S", "Click Create letters and wait for the progress bar to finish. Do not touch Word or Excel while it runs."

    GPut ws, r, "H", "What you get"
    GPut ws, r, "S", "A new folder inside the client folder named FX Letters followed by the date and time."
    GPut ws, r, "B", "Word folder: one .docx per deal, named Client Name - maturity date."
    GPut ws, r, "B", "PDF folder: the same letters as PDF."
    GPut ws, r, "B", "Master workbook: every deal from every client in one table."
    GPut ws, r, "B", "log.txt: what was read, and any warnings."

    GPut ws, r, "H", "Rules the tool applies"
    GPut ws, r, "B", "ADIB Buy uses the Offer to Sell template. ADIB Sell uses the Offer to Purchase template."
    GPut ws, r, "B", "Settlement date = maturity date minus 2 business days. Business days are Monday to Thursday, minus the Holidays sheet."
    GPut ws, r, "B", "A deal is never skipped. If a value is blank, its placeholder stays highlighted in the letter. A blank Client Rate stays blank."
    GPut ws, r, "B", "USD/EGP only for now."

    GPut ws, r, "H", "If something looks wrong"
    GPut ws, r, "S", "Open log.txt in the output folder and read the lines for that client."
    GPut ws, r, "S", "A line saying Client Rate not readable means the saved cell was blank or text. Open that client file, check the rate shows, save, close and run again."
    GPut ws, r, "S", "No deals read: check the sheet is named Sales Sheet, the Way / Side cell says Buy or Sell, and the file name does not start with Master."
    GPut ws, r, "S", "Button missing or macro will not run: follow the 'How to - Setup' sheet again."
    ws.Range("A1").Select
End Sub
