Option Explicit

' ====================================================================
'  FX OFFER LETTERS  -  Excel VBA version
'
'  What it does (one click):
'    1) you pick the folder that holds the client Excel files
'    2) you pick BUY (Offer to Purchase) or SELL (Offer to Sell)
'    3) it reads every client file (finds cells by their LABELS),
'       builds a Master workbook, works out the settlement date (T-2),
'       and creates ONE Word file per deal from your template.
'
'  Setup: new workbook > Alt+F11 > Insert > Module > paste this file
'         > save as "Contract Tool.xlsm".  Run:  Alt+F8 > RunContractTool
'  Needs: Excel + Word installed (Windows).
' ====================================================================

' ---- settings you may change ---------------------------------------
Private Const SETTLE_DAYS_BACK As Long = 2         ' T-2
' ADIB buys USD  -> client sells -> 'Offer to Sell' template (True).  Set False to flip.
Private Const ADIB_BUY_USES_SELL_TEMPLATE As Boolean = True
Private Const MAKE_PDF As Boolean = True          ' also save a PDF of each letter
Private Const NUM_FORMAT As String = "#,##0"       ' Notional
Private Const RATE_FORMAT As String = "0.0000"     ' Client Rate / price

Private Type Deal
    ClientName As String
    RIM As String
    DealNo As Long
    Notional As Double
    MaturityDate As Date
    ClientRate As Double
    ValueDate As Date
    EGPAcc As String
    USDAcc As String
    SettlementDate As Date
    RefNo As String
    SourceFile As String
    HasRate As Boolean
    HasMat As Boolean
    Side As String          ' what ADIB does, from the sheet: BUY / SELL
    UseBuyTpl As Boolean    ' True = Offer to Purchase template, False = Offer to Sell
End Type

Private mDeals() As Deal
Private mCount As Long
Private mHolidays As Object       ' dates in use for the deal being calculated
Private mGlobalHol As Object      ' fallback list (Holidays.xlsx)
Private mHolMap As Object         ' client file name -> its own Holidays sheet dates
Private mLog As String
Private mOldSec As Long

' ====================================================================
'  MAIN
' ====================================================================
Public Sub RunContractTool()
    frmContractTool.Show
End Sub

Public Sub Prog(ByVal msg As String, ByVal pct As Double)
    On Error Resume Next
    frmContractTool.SetProgress msg, pct
End Sub

Public Sub RunBatch(ByVal clientFolder As String, ByVal tplBuy As String, ByVal tplSell As String)
    Dim outFolder As String, tplPath As String
    Dim masterPath As String, made As Long, i As Long
    Dim outPath As String, problem As String, kind As String
    Dim wordFolder As String, pdfFolder As String, pdfPath As String, baseName As String
    Dim wd As Object

    mOldSec = Application.AutomationSecurity
    On Error GoTo fatal

    LoadHolidays
    Set mGlobalHol = mHolidays
    Set mHolMap = CreateObject("Scripting.Dictionary")

    ' Output layout:
    '   FX Letters 2026-12-21 11-46\
    '       Master 2026-12-21.xlsx
    '       log.txt
    '       Word\  (the .docx letters)
    '       PDF\   (the same letters as PDF)
    outFolder = clientFolder & "\FX Letters " & Format$(Now, "yyyy-mm-dd hh-nn-ss")
    wordFolder = outFolder & "\Word"
    pdfFolder = outFolder & "\PDF"
    MkDir outFolder
    MkDir wordFolder
    If MAKE_PDF Then MkDir pdfFolder

    mLog = "": mCount = 0: Erase mDeals
    AddLog "Client folder: " & clientFolder
    AddLog "Buy template: " & tplBuy
    AddLog "Sell template: " & tplSell

    Prog "Reading client files ...", 5
    ReadAllClients clientFolder

    If mCount = 0 Then
        WriteLog outFolder
        MsgBox "No deals were found. See log.txt in:" & vbCrLf & outFolder, vbExclamation
        GoTo cleanup
    End If

    If NoHolidaysAnywhere() Then
        If MsgBox("No holiday dates were found - neither a 'Holidays' sheet in the client files nor the general list." & vbCrLf & _
                  "Settlement dates will only skip Friday, Saturday and Sunday." & vbCrLf & vbCrLf & _
                  "Continue anyway?", vbYesNo + vbExclamation, "Holidays") = vbNo Then
            WriteLog outFolder
            GoTo cleanup
        End If
    End If

    ComputeSettlementAndRef
    Prog "Writing the master workbook ...", 30
    masterPath = WriteMaster(outFolder)
    AddLog "Master workbook: " & masterPath

    Set wd = CreateObject("Word.Application")
    wd.Visible = False
    wd.DisplayAlerts = 0

    For i = 1 To mCount
        Prog "Creating letter " & i & " of " & mCount & " ...", 30 + 70 * (i - 1) / mCount
        If mDeals(i).UseBuyTpl Then
            kind = "Offer to Purchase": tplPath = tplBuy
        Else
            kind = "Offer to Sell": tplPath = tplSell
        End If
        baseName = LetterName(mDeals(i), kind)
        outPath = UniquePath(wordFolder, baseName, ".docx")
        pdfPath = pdfFolder & "\" & Left$(Mid$(outPath, InStrRev(outPath, "\") + 1), _
                  Len(Mid$(outPath, InStrRev(outPath, "\") + 1)) - 5) & ".pdf"
        problem = MakeOneLetter(wd, tplPath, mDeals(i), outPath, pdfPath)
        If problem = "" Then
            made = made + 1
            AddLog "Created: " & Mid$(outPath, InStrRev(outPath, "\") + 1)
        Else
            AddLog "FAILED " & mDeals(i).RefNo & ": " & problem
        End If
        DoEvents
    Next i

    WriteLog outFolder
    Prog "Done - " & made & " of " & mCount & " letter(s) created.", 100
    MsgBox made & " of " & mCount & " letter(s) created." & vbCrLf & vbCrLf & _
           "Folder:" & vbCrLf & outFolder & vbCrLf & vbCrLf & _
           "Master workbook + log.txt are in that folder; letters are in Word and PDF subfolders.", vbInformation, "Done"

    On Error Resume Next
    Shell "explorer.exe """ & outFolder & """", vbNormalFocus
    On Error GoTo fatal

cleanup:
    On Error Resume Next
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    If mOldSec <> 0 Then Application.AutomationSecurity = mOldSec
    If Not wd Is Nothing Then wd.Quit 0
    Exit Sub

fatal:
    MsgBox "Something went wrong:" & vbCrLf & Err.Description, vbCritical, "Contract tool"
    Resume cleanup
End Sub

' ====================================================================
'  DIALOG HELPERS
' ====================================================================
Public Function PickFolder(ByVal title As String) As String
    Dim p As String
    With Application.FileDialog(4)          ' msoFileDialogFolderPicker
        .Title = title
        .AllowMultiSelect = False
        If .Show = -1 Then p = .SelectedItems(1)
    End With
    If Len(p) > 0 Then
        If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    End If
    PickFolder = p
End Function

Public Function PickTemplate(ByVal title As String) As String
    With Application.FileDialog(3)          ' msoFileDialogFilePicker
        .Title = title
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Word documents", "*.docx;*.doc;*.dotx"
        If .Show = -1 Then PickTemplate = .SelectedItems(1)
    End With
End Function

' ====================================================================
'  HOLIDAYS  (sheet "Holidays" of this workbook, dates in column A)
' ====================================================================
' US (Federal Reserve) bank holidays that fall on a working day. Source: federalreserve.gov K.8
Private Function DefaultHolidays() As Variant
    DefaultHolidays = Split("2026-12-25,2026-11-26,2026-11-11,2026-10-12,2026-09-07,2026-06-19,2026-05-25,2026-02-16,2026-01-19," & _
        "2027-01-01,2027-01-18,2027-02-15,2027-05-31,2027-07-05,2027-09-06,2027-10-11,2027-11-11,2027-11-25," & _
        "2028-01-17,2028-02-21,2028-05-29,2028-06-19,2028-07-04,2028-09-04,2028-10-09,2028-11-23,2028-12-25", ",")
End Function

Private Sub FillDefaultHolidays(ByVal ws As Worksheet)
    Dim a As Variant, i As Long, p As Variant
    a = DefaultHolidays()
    ws.Range("A1").Value = "Holiday date - default: US bank holidays. Add Egypt holidays below. Fri/Sat/Sun are skipped automatically."
    ws.Range("A1").Font.Bold = True
    ws.Columns(1).ColumnWidth = 18
    ws.Range("A2:A500").NumberFormat = "dd-mmm-yyyy"
    For i = 0 To UBound(a)
        p = Split(a(i), "-")
        ws.Cells(i + 2, 1).Value2 = CDbl(DateSerial(CInt(p(0)), CInt(p(1)), CInt(p(2))))
    Next i
End Sub

Public Function HolidaysPath() As String
    Dim d As String
    d = Environ$("APPDATA") & "\FXContractTool"
    On Error Resume Next
    MkDir d
    On Error GoTo 0
    HolidaysPath = d & "\Holidays.xlsx"
End Function

' Makes the holidays file if it does not exist yet
Private Sub EnsureHolidaysFile()
    Dim p As String, wb As Workbook
    p = HolidaysPath()
    If Dir(p) <> "" Then Exit Sub
    Application.DisplayAlerts = False
    Set wb = Workbooks.Add
    With wb.Worksheets(1)
        .Name = "Holidays"
        FillDefaultHolidays wb.Worksheets(1)
    End With
    wb.SaveAs Filename:=p, FileFormat:=51
    wb.Close SaveChanges:=False
    Application.DisplayAlerts = True
End Sub

Public Sub OpenHolidays()
    EnsureHolidaysFile
    Workbooks.Open HolidaysPath()
    MsgBox "Type the holiday dates (Egypt and US) in column A, then save and close the file.", vbInformation, "Holidays"
End Sub

Private Sub LoadHolidays()
    Dim wb As Workbook, ws As Worksheet, r As Long, lastR As Long, v As Variant
    Dim w As Workbook, wasOpen As Boolean, p As String
    Set mHolidays = CreateObject("Scripting.Dictionary")

    EnsureHolidaysFile
    p = HolidaysPath()
    For Each w In Workbooks
        If StrComp(w.FullName, p, vbTextCompare) = 0 Then Set wb = w: wasOpen = True: Exit For
    Next w
    If wb Is Nothing Then Set wb = Workbooks.Open(Filename:=p, ReadOnly:=True)
    Set ws = wb.Worksheets(1)

    lastR = ws.Cells(ws.Rows.Count, 1).End(-4162).Row     ' xlUp
    For r = 2 To lastR
        v = ws.Cells(r, 1).Value2
        If VarType(v) = vbDouble Then mHolidays(CLng(Int(v))) = True
    Next r
    If Not wasOpen Then wb.Close SaveChanges:=False
    AddLog "Holidays loaded: " & mHolidays.Count & "  (" & p & ")"
End Sub

Private Function IsBusinessDay(ByVal d As Date) As Boolean
    ' Working days = Mon-Thu (Egypt weekend Fri/Sat + US weekend Sat/Sun)
    If Weekday(d, vbMonday) > 4 Then Exit Function
    If mHolidays.Exists(CLng(Int(d))) Then Exit Function
    IsBusinessDay = True
End Function

Private Function BackBusinessDays(ByVal d As Date, ByVal n As Long) As Date
    Dim x As Date, k As Long
    x = d
    Do While k < n
        x = x - 1
        If IsBusinessDay(x) Then k = k + 1
    Loop
    BackBusinessDays = x
End Function

' ====================================================================
'  READ CLIENT FILES
' ====================================================================
Private Sub ReadAllClients(ByVal folder As String)
    Dim files As New Collection, f As String, i As Long
    Dim oldCalc As Long

    f = Dir(folder & "\*.xls*")
    Do While f <> ""
        If Left$(f, 2) <> "~$" And LCase$(Left$(f, 6)) <> "master" Then
            files.Add f
        End If
        f = Dir
    Loop
    AddLog "Excel files found: " & files.Count

    Application.AutomationSecurity = 3          ' disable macros in client files
    oldCalc = Application.Calculation
    Application.Calculation = -4135             ' manual: keep the saved values, no recalculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    For i = 1 To files.Count
        Prog "Reading " & files(i) & " ...", 5 + 25 * (i - 1) / files.Count
        ReadOneClient folder & "\" & files(i), CStr(files(i))
        DoEvents
    Next i

    Application.AutomationSecurity = mOldSec
    Application.Calculation = oldCalc
    Application.ScreenUpdating = True
End Sub

Private Function FindCell(ByVal area As Range, ByVal pattern As String) As Range
    Set FindCell = area.Find(What:=pattern, LookIn:=-4163, LookAt:=1, MatchCase:=False)
    ' LookIn xlValues = -4163, LookAt xlWhole = 1 (the * wildcard still works)
End Function

Private Function RightOf(ByVal ws As Worksheet, ByVal pattern As String) As Variant
    Dim c As Range, k As Long, v As Variant
    RightOf = Empty
    Set c = FindCell(ws.UsedRange, pattern)
    If c Is Nothing Then Exit Function
    For k = 1 To 3
        v = c.Offset(0, k).Value2
        If Not IsError(v) And Not IsEmpty(v) Then
            If VarType(v) = vbDouble Then
                RightOf = v: Exit Function
            ElseIf Len(Trim$(CStr(v))) > 0 Then
                RightOf = v: Exit Function
            End If
        End If
    Next k
End Function

Private Function AsText(ByVal v As Variant) As String
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDouble Then
        AsText = Format$(v, "0")
    Else
        AsText = Trim$(CStr(v))
    End If
End Function

Private Function AsDate(ByVal v As Variant) As Date
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDouble Then
        AsDate = CDate(v)
    ElseIf IsDate(v) Then
        AsDate = CDate(v)
    End If
End Function

' The sheet named Sales Sheet (ignoring extra spaces), else the first visible
' sheet that has a 'Notional Amount' header.
Private Function FindSalesSheet(ByVal wb As Workbook, ByVal fileName As String) As Worksheet
    Dim sh As Worksheet, nm As String
    For Each sh In wb.Worksheets
        nm = LCase$(Replace(Replace(sh.Name, Chr$(160), ""), " ", ""))
        If nm = "salessheet" Then Set FindSalesSheet = sh: Exit Function
    Next sh
    For Each sh In wb.Worksheets
        If sh.Visible = -1 Then
            If Not FindCell(sh.UsedRange, "Notional Amount*") Is Nothing Then
                AddLog fileName & ": no sheet called 'Sales Sheet', using '" & sh.Name & "'"
                Set FindSalesSheet = sh: Exit Function
            End If
        End If
    Next sh
End Function

Private Function SheetList(ByVal wb As Workbook) As String
    Dim sh As Object, t As String
    For Each sh In wb.Sheets
        t = t & "[" & sh.Name & "] "
    Next sh
    SheetList = t
End Function

Private Sub ReadOneClient(ByVal path As String, ByVal fileName As String)
    Dim wb As Workbook, w As Workbook, ws As Worksheet
    Dim wasOpen As Boolean, clash As Boolean, tmp As String
    Dim hdr As Range, cM As Range, cR As Range
    Dim cName As String, rim As String, egp As String, usd As String
    Dim vDate As Date
    Dim r As Long, lastRow As Long, n As Long
    Dim vN As Variant, vM As Variant, vR As Variant, dM As Double, nVal As Double, tx As String
    Dim side As String, useBuyTpl As Boolean
    Dim d As Deal

    On Error GoTo fail

    For Each w In Workbooks
        If StrComp(w.FullName, path, vbTextCompare) = 0 Then
            Set wb = w: wasOpen = True: Exit For
        End If
    Next w
    If wb Is Nothing Then
        ' Excel cannot open two files with the same name, so read a renamed temp copy then
        clash = False
        For Each w In Workbooks
            If StrComp(w.Name, fileName, vbTextCompare) = 0 Then clash = True
        Next w
        If Not clash Then
            On Error Resume Next
            Set wb = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=False, IgnoreReadOnlyRecommended:=True)
            If wb Is Nothing Then Set wb = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True)
            On Error GoTo fail
        End If
        If wb Is Nothing Then
            tmp = Environ$("TEMP") & "\fxread_" & Format(Now, "hhnnss") & "_" & fileName
            CreateObject("Scripting.FileSystemObject").CopyFile path, tmp, True
            Set wb = Workbooks.Open(Filename:=tmp, UpdateLinks:=0, ReadOnly:=False, IgnoreReadOnlyRecommended:=True)
            AddLog fileName & ": read from a temporary copy (same name already open, or the file would not open directly)"
        End If
        If wb Is Nothing Then
            AddLog fileName & ": could not be opened - close it in Excel, give it a different name and run again"
            GoTo done
        End If
    End If

    Set ws = FindSalesSheet(wb, fileName)
    If ws Is Nothing Then
        AddLog fileName & ": no 'Sales Sheet' found - skipped. Opened: " & wb.FullName & " | sheets: " & SheetList(wb)
        GoTo done
    End If

    ReadClientHolidays wb, fileName

    Set hdr = FindCell(ws.UsedRange, "Notional Amount*")
    If hdr Is Nothing Then
        AddLog fileName & ": header 'Notional Amount' not found - skipped"
        GoTo done
    End If
    Set cM = FindCell(ws.Rows(hdr.Row), "Maturity Date*")
    Set cR = FindCell(ws.Rows(hdr.Row), "Client Rate*")
    If cM Is Nothing Or cR Is Nothing Then
        AddLog fileName & ": 'Maturity Date' / 'Client Rate' header not found - skipped"
        GoTo done
    End If

    cName = AsText(RightOf(ws, "Client Name*"))
    side = UCase$(AsText(RightOf(ws, "Way*")))
    If InStr(side, "BUY") > 0 And InStr(side, "SELL") = 0 Then
        side = "BUY"
    ElseIf InStr(side, "SELL") > 0 And InStr(side, "BUY") = 0 Then
        side = "SELL"
    Else
        AddLog fileName & ": WARNING Way/Side not readable - its deals are skipped (cannot choose a template)"
        GoTo done
    End If
    useBuyTpl = ((side = "BUY") <> ADIB_BUY_USES_SELL_TEMPLATE)
    rim = AsText(RightOf(ws, "Client RIM*"))
    egp = AsText(RightOf(ws, "Client EGP acc*"))
    usd = AsText(RightOf(ws, "Client USD acc*"))
    vDate = AsDate(RightOf(ws, "Value date*"))

    If cName = "" Then AddLog fileName & ": WARNING client name not found"
    If rim = "" Then AddLog fileName & ": WARNING RIM not found"
    If egp = "" Then AddLog fileName & ": WARNING EGP account not found"
    If usd = "" Then AddLog fileName & ": WARNING USD account not found"
    If vDate = 0 Then AddLog fileName & ": WARNING value date not found"

    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    For r = hdr.Row + 1 To lastRow
        vN = ws.Cells(r, hdr.Column).Value2
        If Not ToNum(vN, nVal) Then Exit For
        n = n + 1
        vM = ws.Cells(r, cM.Column).Value2
        vR = ws.Cells(r, cR.Column).Value2
        ' reset per row: d and dM are reused, so nothing may carry over from the row above
        d.HasRate = False: d.ClientRate = 0
        d.HasMat = False: d.MaturityDate = 0: dM = 0
        d.ClientName = cName
        d.RIM = rim
        d.DealNo = n
        d.Notional = nVal
        d.ValueDate = vDate
        d.EGPAcc = egp
        d.USDAcc = usd
        d.SourceFile = fileName
        d.Side = side
        d.UseBuyTpl = useBuyTpl
        d.HasRate = ToNum(vR, d.ClientRate)
        If Not d.HasRate Then
            ' second try: the text exactly as shown on screen (handles feed/text-formatted cells)
            tx = ""
            On Error Resume Next
            tx = ws.Cells(r, cR.Column).Text
            On Error GoTo fail
            If Left$(tx, 1) <> "#" Then d.HasRate = ToNum(tx, d.ClientRate)
        End If
        If VarType(vM) = vbString Then
            If IsDate(vM) Then dM = CDbl(CDate(vM)): d.HasMat = True
        End If
        If Not d.HasMat Then d.HasMat = ToNum(vM, dM)
        If Not d.HasMat Then
            tx = ""
            On Error Resume Next
            tx = ws.Cells(r, cM.Column).Text
            On Error GoTo fail
            If Left$(tx, 1) <> "#" Then d.HasMat = ToNum(AsDateText(tx), dM)
        End If
        If d.HasMat Then
            If dM < 36526 Or dM > 73050 Then d.HasMat = False ' not a plausible date (2000-2099)
        End If
        If d.HasMat Then d.MaturityDate = CDate(dM) Else d.MaturityDate = 0
        If Not d.HasRate Then AddLog fileName & " deal " & n & " (row " & r & "): Client Rate not readable - " & Describe(vR, ws.Cells(r, cR.Column)) & " - placeholder kept"
        If Not d.HasMat Then AddLog fileName & " deal " & n & " (row " & r & "): Maturity Date not readable - " & Describe(vM, ws.Cells(r, cM.Column)) & " - placeholder kept"
        AddDeal d
    Next r
    AddLog fileName & ": " & n & " deal row(s) read"

done:
    On Error Resume Next
    If Not wb Is Nothing And Not wasOpen Then wb.Close SaveChanges:=False
    If tmp <> "" Then Kill tmp
    Exit Sub

fail:
    AddLog fileName & ": error - " & Err.Description
    Resume done
End Sub

' Reads a number from a cell value: a real number, or text such as "55.69",
' "55,69", "1,234.56", "EGP 55.69", with spaces / non-breaking spaces,
' or Arabic-Indic digits (as some data feeds deliver them).
Private Function ToNum(ByVal v As Variant, ByRef out As Double) As Boolean
    Dim t As String, i As Long, ch As String, o As String, c As Long
    Dim lastDot As Long, lastCom As Long, nCom As Long
    out = 0
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbDate Or VarType(v) = vbSingle Or VarType(v) = vbLong Or VarType(v) = vbInteger Then
        out = CDbl(v): ToNum = (out <> 0): Exit Function
    End If
    t = CStr(v)
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        c = AscW(ch): If c < 0 Then c = c + 65536
        Select Case c
            Case 48 To 57, 46, 44, 45: o = o & ch
            Case 1632 To 1641: o = o & Chr$(48 + c - 1632)      ' Arabic-Indic digits
            Case 1776 To 1785: o = o & Chr$(48 + c - 1776)      ' Persian digits
            Case 1643: o = o & "."                               ' Arabic decimal separator
            Case 1644: o = o & ","                               ' Arabic thousands separator
        End Select
    Next i
    If Len(o) = 0 Then Exit Function
    lastDot = InStrRev(o, "."): lastCom = InStrRev(o, ",")
    nCom = Len(o) - Len(Replace(o, ",", ""))
    If lastDot > 0 And lastCom > 0 Then
        If lastCom > lastDot Then
            o = Replace(Replace(o, ".", ""), ",", ".")     ' 1.234,56
        Else
            o = Replace(o, ",", "")                         ' 1,234.56
        End If
    ElseIf lastCom > 0 Then
        If nCom = 1 And Len(o) - lastCom <> 3 Then
            o = Replace(o, ",", ".")                        ' 55,69
        Else
            o = Replace(o, ",", "")                         ' 1,234
        End If
    End If
    If IsNumeric(o) Then out = Val(o): ToNum = (out <> 0)
End Function

' Turns text such as "28-Dec-26" into a date serial so ToNum can accept it.
Private Function AsDateText(ByVal t As String) As Variant
    On Error Resume Next
    t = Trim$(t)
    If IsDate(t) Then AsDateText = CDbl(CDate(t)) Else AsDateText = t
End Function

' Short description of a cell for log.txt when it cannot be read.
Private Function Describe(ByVal v As Variant, ByVal cel As Object) As String
    Dim s As String, i As Long, codes As String, shown As String
    On Error Resume Next
    If IsError(v) Then
        Describe = "cell shows an Excel error": Exit Function
    End If
    s = CStr(v)
    shown = cel.Text
    For i = 1 To Len(s)
        If i > 8 Then Exit For
        codes = codes & AscW(Mid$(s, i, 1)) & " "
    Next i
    Describe = "type " & TypeName(v) & ", value '" & Left$(s, 25) & "' (length " & Len(s) & ", first char codes: " & Trim$(codes) & "), shown on screen '" & Left$(shown, 25) & "'"
    If cel.HasFormula Then
        If Len(s) = 0 Then
            Describe = Describe & ", formula returns blank (its inputs, e.g. the Calc sheet / feed data, were empty when the file was opened - open the file, make sure the rate shows, save, close, run again)"
        Else
            Describe = Describe & ", cell contains a formula"
        End If
    End If
End Function

Private Sub ReadClientHolidays(ByVal wb As Workbook, ByVal fileName As String)
    Dim wh As Worksheet, dh As Object, r As Long, lastR As Long, v As Variant
    On Error Resume Next
    Set wh = wb.Worksheets("Holidays")
    On Error GoTo 0
    If wh Is Nothing Then Exit Sub      ' the general list (Holidays.xlsx) is used instead
    Set dh = CreateObject("Scripting.Dictionary")
    lastR = wh.Cells(wh.Rows.Count, 1).End(-4162).Row
    For r = 1 To lastR
        v = wh.Cells(r, 1).Value2
        If VarType(v) = vbDouble Then dh(CLng(Int(v))) = True
    Next r
    Set mHolMap(fileName) = dh
    AddLog fileName & ": Holidays sheet read (" & dh.Count & " dates)"
End Sub

Private Sub AddDeal(ByRef d As Deal)
    mCount = mCount + 1
    If mCount = 1 Then
        ReDim mDeals(1 To 1)
    Else
        ReDim Preserve mDeals(1 To mCount)
    End If
    mDeals(mCount) = d
End Sub

Private Function NoHolidaysAnywhere() As Boolean
    Dim k As Variant
    If mGlobalHol.Count > 0 Then Exit Function
    For Each k In mHolMap.Keys
        If mHolMap(k).Count > 0 Then Exit Function
    Next k
    NoHolidaysAnywhere = True
End Function

Private Sub ComputeSettlementAndRef()
    Dim i As Long
    For i = 1 To mCount
        If mHolMap.Exists(mDeals(i).SourceFile) Then
            Set mHolidays = mHolMap(mDeals(i).SourceFile)
        Else
            Set mHolidays = mGlobalHol
        End If
        If mDeals(i).HasMat Then mDeals(i).SettlementDate = BackBusinessDays(mDeals(i).MaturityDate, SETTLE_DAYS_BACK)
        mDeals(i).RefNo = Format$(mDeals(i).DealNo, "00")
    Next i
End Sub

' ====================================================================
'  MASTER WORKBOOK
' ====================================================================
Private Function WriteMaster(ByVal outFolder As String) As String
    Dim wb As Workbook, ws As Worksheet, heads As Variant
    Dim arr() As Variant, i As Long, c As Variant, p As String

    Set wb = Workbooks.Add
    Set ws = wb.Worksheets(1)
    ws.Name = "Deals"

    heads = Array("ClientName", "RIM", "DealNo", "Notional", "MaturityDate", "ClientRate", _
                  "ValueDate", "EGPAcc", "USDAcc", "SettlementDate", "RefNo", "SourceFile", "WaySide")
    For i = 0 To UBound(heads)
        ws.Cells(1, i + 1).Value = heads(i)
    Next i
    ws.Range("A1:M1").Font.Bold = True
    ws.Range("A1:M1").Interior.Color = RGB(31, 56, 100)
    ws.Range("A1:M1").Font.Color = vbWhite

    ' text columns first, so long numbers stay as text
    For Each c In Array("A", "B", "H", "I", "K", "L")
        ws.Range(c & ":" & c).NumberFormat = "@"
    Next c

    ReDim arr(1 To mCount, 1 To 13)
    For i = 1 To mCount
        arr(i, 1) = mDeals(i).ClientName
        arr(i, 2) = mDeals(i).RIM
        arr(i, 3) = mDeals(i).DealNo
        arr(i, 4) = mDeals(i).Notional
        If mDeals(i).HasMat Then arr(i, 5) = CDbl(mDeals(i).MaturityDate)
        If mDeals(i).HasRate Then arr(i, 6) = mDeals(i).ClientRate
        arr(i, 7) = CDbl(mDeals(i).ValueDate)
        arr(i, 8) = mDeals(i).EGPAcc
        arr(i, 9) = mDeals(i).USDAcc
        If mDeals(i).HasMat Then arr(i, 10) = CDbl(mDeals(i).SettlementDate)
        arr(i, 11) = mDeals(i).RefNo
        arr(i, 12) = mDeals(i).SourceFile
        arr(i, 13) = mDeals(i).Side
    Next i
    ws.Range(ws.Cells(2, 1), ws.Cells(mCount + 1, 13)).Value2 = arr

    ws.Range("D:D").NumberFormat = "#,##0"
    ws.Range("F:F").NumberFormat = "0.0000"
    ws.Range("E:E").NumberFormat = "dd-mmm-yyyy"
    ws.Range("G:G").NumberFormat = "dd-mmm-yyyy"
    ws.Range("J:J").NumberFormat = "dd-mmm-yyyy"
    ws.Columns("A:M").AutoFit

    p = outFolder & "\Master " & Format$(Now, "yyyy-mm-dd") & ".xlsx"
    Application.DisplayAlerts = False
    wb.SaveAs Filename:=p, FileFormat:=51
    wb.Close SaveChanges:=False
    WriteMaster = p
End Function

' ====================================================================
'  WORD LETTERS
' ====================================================================
Private Function MakeOneLetter(ByVal wd As Object, ByVal tplPath As String, _
                               ByRef d As Deal, ByVal outPath As String, ByVal pdfPath As String) As String
    Dim doc As Object
    On Error GoTo fail

    Set doc = wd.Documents.Add(Template:=tplPath)
    FillHighlighted doc, d
    RemoveRedBrackets doc
    TrimBracket doc, d.ClientName, "(", ")", True
    TrimBracket doc, FmtDate(d.ValueDate), ")", "(", False
    If d.HasMat Then
        TrimBracket doc, FmtDate(d.MaturityDate), ")", "(", False
        TrimBracket doc, FmtDate(d.SettlementDate), ")", "(", False
    End If
    FixAccountLabel doc, d.EGPAcc
    FixAccountLabel doc, d.USDAcc

    doc.SaveAs2 FileName:=outPath, FileFormat:=16
    If MAKE_PDF Then
        doc.ExportAsFixedFormat OutputFileName:=pdfPath, ExportFormat:=17
    End If
    doc.Close 0
    Exit Function

fail:
    MakeOneLetter = Err.Description
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close 0
End Function

' Finds every highlighted run in the template and replaces it by what its
' wording says (Cell S15 -> client name, Column D -> rate, ...).
Private Sub FillHighlighted(ByVal doc As Object, ByRef d As Deal)
    Dim rng As Object, t As String, u As String, v As String, p As Long
    Dim isAcc As Boolean, guard As Long, st0 As Long, vs As Long, vEnd As Long

    Set rng = doc.Content
    With rng.Find
        .ClearFormatting
        .Text = ""
        .Highlight = True
        .Format = True
        .Forward = True
        .Wrap = 0
    End With

    Do While rng.Find.Execute
        guard = guard + 1
        If guard > 500 Then Exit Do
        t = rng.Text
        u = UCase$(t)
        v = "": isAcc = False

        If InStr(u, "USE MATURITY") > 0 Then
            If Not d.HasMat Then GoTo nxt
            v = FmtDate(d.SettlementDate)
        ElseIf InStr(u, "S15") > 0 Or InStr(u, "CLIENT NAME") > 0 Then
            v = d.ClientName
        ElseIf InStr(u, "S16") > 0 Then
            v = d.RIM
        ElseIf InStr(u, "TAKE ORDER") > 0 Then
            v = d.RefNo
        ElseIf InStr(u, "S17") > 0 Then
            v = d.EGPAcc: isAcc = True
        ElseIf InStr(u, "S18") > 0 Then
            v = d.USDAcc: isAcc = True
        ElseIf InStr(u, "VALUE DATE") > 0 Then
            v = FmtDate(d.ValueDate)
        ElseIf InStr(u, "COLUMN D") > 0 Then
            If Not d.HasRate Then GoTo nxt
            v = Format$(d.ClientRate, RATE_FORMAT)
        ElseIf InStr(u, "NOTIONAL") > 0 Or InStr(u, "COLUMN B") > 0 Then
            v = Format$(d.Notional, NUM_FORMAT)
        ElseIf InStr(u, "MATURITY") > 0 Or InStr(u, "COLUMN C") > 0 Then
            If Not d.HasMat Then GoTo nxt
            v = FmtDate(d.MaturityDate)
        ElseIf InStr(u, "SETTLEMENT DATE") > 0 Then
            v = ""                          ' leftover label: remove
            rng.Text = ""
            GoTo nxt
        Else
            rng.HighlightColorIndex = 0     ' plain label (From:, To:, Date:) - just un-highlight
            GoTo nxt
        End If

        st0 = rng.Start
        vs = rng.Start
        If isAcc Then
            p = InStr(u, "X IN CELL")
            If p > 0 Then
                rng.SetRange rng.Start + p - 1, rng.End
                vs = rng.Start
            End If
        End If
        rng.Text = v
        vEnd = rng.End
        rng.SetRange st0, vEnd              ' whole placeholder incl. the label
        rng.HighlightColorIndex = 0
        rng.Font.Color = -16777216
        rng.Font.Bold = False
        rng.SetRange vs, vEnd               ' the filled-in value in bold
        rng.Font.Bold = True
nxt:
        rng.Collapse 0
        With rng.Find
            .ClearFormatting
            .Text = ""
            .Highlight = True
            .Format = True
            .Forward = True
            .Wrap = 0
        End With
    Loop

    If InStr(doc.Content.Text, "cell S1") > 0 Or InStr(doc.Content.Text, "Column ") > 0 Then
        AddLog "WARNING " & d.RefNo & ": a placeholder may still be in the letter - please check it"
    End If
End Sub

' Deletes the red ( and ) left around placeholders in the templates.
' Black brackets in the wording are kept.
Private Sub RemoveRedBrackets(ByVal doc As Object)
    Dim ch As Variant, rng As Object, c As Long, guard As Long
    For Each ch In Array("(", ")")
        Set rng = doc.Content
        rng.Find.ClearFormatting
        guard = 0
        Do While rng.Find.Execute(FindText:=CStr(ch), Forward:=True, Wrap:=0, Format:=False)
            guard = guard + 1
            If guard > 500 Then Exit Do
            c = rng.Font.TextColor.RGB
            If c >= 0 Then
                If (c And 255) >= 150 And ((c \ 256) And 255) < 90 And ((c \ 65536) And 255) < 90 Then rng.Text = ""
            End If
            rng.Collapse 0
        Loop
    Next ch
End Sub

' Deletes a lone bracket next to a filled-in value, whatever its colour.
' atStart = True looks before the value, False looks after it.
' A matching pair such as (value) is left alone.
Private Sub TrimBracket(ByVal doc As Object, ByVal v As String, ByVal ch As String, _
                        ByVal partner As String, ByVal atStart As Boolean)
    Dim rng As Object, pos As Long, other As Long, guard As Long
    If Len(v) = 0 Then Exit Sub
    Set rng = doc.Content
    rng.Find.ClearFormatting
    Do While rng.Find.Execute(FindText:=v, Forward:=True, Wrap:=0, Format:=False)
        guard = guard + 1
        If guard > 100 Then Exit Do
        If atStart Then
            pos = NextMark(doc, rng.Start - 1, -1)
            other = NextMark(doc, rng.End, 1)
        Else
            pos = NextMark(doc, rng.End, 1)
            other = NextMark(doc, rng.Start - 1, -1)
        End If
        If CharAt(doc, pos) = ch And CharAt(doc, other) <> partner Then doc.Range(pos, pos + 1).Delete
        rng.Collapse 0
    Loop
End Sub

' First position from pos (going by stp) that is not a space.
Private Function NextMark(ByVal doc As Object, ByVal pos As Long, ByVal stp As Long) As Long
    Dim c As String, i As Long
    For i = 1 To 5
        c = CharAt(doc, pos)
        If c <> " " And c <> Chr$(160) And c <> vbTab Then Exit For
        pos = pos + stp
    Next i
    NextMark = pos
End Function

Private Function CharAt(ByVal doc As Object, ByVal pos As Long) As String
    If pos < 0 Or pos >= doc.Content.End Then Exit Function
    CharAt = doc.Range(pos, pos + 1).Text
End Function

' Makes every account line read  "A/C No. <number>".
Private Sub FixAccountLabel(ByVal doc As Object, ByVal acc As String)
    Dim rng As Object, pre As Object, gap As Object, t As String, rest As String
    Dim p As Long, st As Long, guard As Long, gapStart As Long
    If Len(acc) = 0 Then Exit Sub
    Set rng = doc.Content
    rng.Find.ClearFormatting
    Do While rng.Find.Execute(FindText:=acc, Forward:=True, Wrap:=0, Format:=False)
        guard = guard + 1
        If guard > 100 Then Exit Do
        st = rng.Start - 15
        If st < 0 Then st = 0
        Set pre = doc.Range(st, rng.Start)
        t = pre.Text
        p = InStrRev(UCase$(t), "A/C")
        If p > 0 Then
            rest = Mid$(t, p + 3)
            ' only touch the gap if it holds nothing but spaces and "No."
            If Len(Replace(Replace(Replace(Replace(Replace(UCase$(rest), "NO", ""), ".", ""), " ", ""), Chr$(160), ""), vbTab, "")) = 0 Then
                gapStart = rng.Start - Len(rest)
                Set gap = doc.Range(gapStart, rng.Start)
                If gap.Text <> " No. " Then
                    gap.Text = " No. "
                    gap.Font.Bold = False
                End If
            End If
        End If
        rng.Collapse 0
    Loop
End Sub

Private Function FmtDate(ByVal d As Date) As String
    Dim m As Variant
    If d = 0 Then Exit Function
    m = Array("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
    FmtDate = Right$("0" & Day(d), 2) & "-" & m(Month(d) - 1) & "-" & Year(d)
End Function

' Letter file name: client name + maturity date, e.g.  Acme Trading - 01-Feb-2027
Private Function LetterName(ByRef d As Deal, ByVal kind As String) As String
    Dim s As String
    s = Trim$(d.ClientName)
    If s = "" Then s = "Client " & d.RIM
    If d.HasMat Then
        s = s & " - " & FmtDate(d.MaturityDate)
    Else
        s = s & " - Ref " & d.RefNo
    End If
    LetterName = SafeName(s)
End Function

' Adds (2), (3) ... when a file with that name already exists.
Private Function UniquePath(ByVal folder As String, ByVal baseName As String, ByVal ext As String) As String
    Dim p As String, n As Long
    p = folder & "\" & baseName & ext
    n = 1
    Do While Dir$(p) <> ""
        n = n + 1
        p = folder & "\" & baseName & " (" & n & ")" & ext
    Loop
    UniquePath = p
End Function

Private Function SafeName(ByVal s As String) As String
    Dim i As Long, ch As String, o As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Za-z0-9 ._-]" Or AscW(ch) > 127 Or AscW(ch) < 0 Then
            o = o & ch
        Else
            o = o & "_"
        End If
    Next i
    SafeName = Left$(Trim$(o), 150)
End Function

' ====================================================================
'  LOG
' ====================================================================
Private Sub AddLog(ByVal s As String)
    mLog = mLog & Format$(Now, "hh:nn:ss") & "  " & s & vbCrLf
End Sub

Private Sub WriteLog(ByVal folder As String)
    Dim f As Integer
    On Error Resume Next
    f = FreeFile
    Open folder & "\log.txt" For Output As #f
    Print #f, mLog
    Close #f
End Sub
