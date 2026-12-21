VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmContractTool 
   Caption         =   "FX Offer Letters"
   ClientHeight    =   4200
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7500
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmContractTool"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents btnRun As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private WithEvents btnB1 As MSForms.CommandButton
Private WithEvents btnB2 As MSForms.CommandButton
Private WithEvents btnB3 As MSForms.CommandButton
Private WithEvents btnHol As MSForms.CommandButton
Private txtFolder As MSForms.TextBox
Private txtBuy As MSForms.TextBox
Private txtSell As MSForms.TextBox
Private lblStatus As MSForms.Label
Private lblBar As MSForms.Label
Private lblBarBg As MSForms.Label

Private Sub UserForm_Initialize()
    Me.Caption = "FX Offer Letters"
    Me.Width = 500
    Me.Height = 290

    AddLabel "Client files folder (all client Excel files)", 12, 10
    Set txtFolder = AddText("txtFolder", 12, 26, 370)
    Set btnB1 = AddBtn("btnB1", "Browse...", 392, 25, 80)

    AddLabel "Word template - Offer to Purchase (ADIB sells)", 12, 58
    Set txtBuy = AddText("txtBuy", 12, 74, 370)
    Set btnB2 = AddBtn("btnB2", "Browse...", 392, 73, 80)

    AddLabel "Word template - Offer to Sell (ADIB buys)", 12, 106
    Set txtSell = AddText("txtSell", 12, 122, 370)
    Set btnB3 = AddBtn("btnB3", "Browse...", 392, 121, 80)

    Set btnRun = AddBtn("btnRun", "Create letters", 12, 160, 140)
    btnRun.Font.Bold = True
    btnRun.Height = 28
    Set btnHol = AddBtn("btnHol", "Edit holidays...", 160, 160, 120)
    btnHol.Height = 28
    Set btnClose = AddBtn("btnClose", "Close", 392, 160, 80)
    btnClose.Height = 28

    Set lblBarBg = Me.Controls.Add("Forms.Label.1", "lblBarBg", True)
    With lblBarBg
        .Left = 12: .Top = 204: .Width = 460: .Height = 16
        .BackColor = &HE0E0E0: .BorderStyle = fmBorderStyleSingle
    End With
    Set lblBar = Me.Controls.Add("Forms.Label.1", "lblBar", True)
    With lblBar
        .Left = 13: .Top = 205: .Width = 0: .Height = 14
        .BackColor = &H50B000
    End With
    Set lblStatus = Me.Controls.Add("Forms.Label.1", "lblStatus", True)
    With lblStatus
        .Left = 12: .Top = 226: .Width = 460: .Height = 18
        .Caption = "Ready."
    End With

    txtFolder.Text = GetSetting("FXContractTool", "Paths", "Folder", "")
    txtBuy.Text = GetSetting("FXContractTool", "Paths", "BuyTemplate", "")
    txtSell.Text = GetSetting("FXContractTool", "Paths", "SellTemplate", "")
End Sub

Private Sub AddLabel(ByVal cap As String, ByVal l As Single, ByVal t As Single)
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1", , True)
    c.Caption = cap: c.Left = l: c.Top = t: c.Width = 460: c.Height = 14
End Sub

Private Function AddText(ByVal nm As String, ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.TextBox
    Dim c As MSForms.TextBox
    Set c = Me.Controls.Add("Forms.TextBox.1", nm, True)
    c.Left = l: c.Top = t: c.Width = w: c.Height = 20
    Set AddText = c
End Function

Private Function AddBtn(ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, ByVal w As Single) As MSForms.CommandButton
    Dim c As MSForms.CommandButton
    Set c = Me.Controls.Add("Forms.CommandButton.1", nm, True)
    c.Caption = cap: c.Left = l: c.Top = t: c.Width = w: c.Height = 22
    Set AddBtn = c
End Function

Public Sub SetProgress(ByVal msg As String, ByVal pct As Double)
    lblStatus.Caption = msg
    lblBar.Width = 458 * pct / 100
    Me.Repaint
    DoEvents
End Sub

Private Sub btnB1_Click()
    Dim p As String
    p = PickFolder("Select the folder that contains the client Excel files")
    If p <> "" Then txtFolder.Text = p
End Sub

Private Sub btnB2_Click()
    Dim p As String
    p = PickTemplate("Select the Offer to Purchase Word template")
    If p <> "" Then txtBuy.Text = p
End Sub

Private Sub btnB3_Click()
    Dim p As String
    p = PickTemplate("Select the Offer to Sell Word template")
    If p <> "" Then txtSell.Text = p
End Sub

Private Sub btnHol_Click()
    OpenHolidays
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub btnRun_Click()
    Dim f As String
    f = txtFolder.Text
    If Right$(f, 1) = "\" Then f = Left$(f, Len(f) - 1)

    If Dir(f, vbDirectory) = "" Or f = "" Then
        MsgBox "Please choose the client files folder.", vbExclamation: Exit Sub
    End If
    If Dir(txtBuy.Text) = "" Or txtBuy.Text = "" Then
        MsgBox "Please choose the Offer to Purchase template.", vbExclamation: Exit Sub
    End If
    If Dir(txtSell.Text) = "" Or txtSell.Text = "" Then
        MsgBox "Please choose the Offer to Sell template.", vbExclamation: Exit Sub
    End If

    SaveSetting "FXContractTool", "Paths", "Folder", f
    SaveSetting "FXContractTool", "Paths", "BuyTemplate", txtBuy.Text
    SaveSetting "FXContractTool", "Paths", "SellTemplate", txtSell.Text

    btnRun.Enabled = False: btnClose.Enabled = False
    btnB1.Enabled = False: btnB2.Enabled = False: btnB3.Enabled = False
    RunBatch f, txtBuy.Text, txtSell.Text
    btnRun.Enabled = True: btnClose.Enabled = True
    btnB1.Enabled = True: btnB2.Enabled = True: btnB3.Enabled = True
End Sub
