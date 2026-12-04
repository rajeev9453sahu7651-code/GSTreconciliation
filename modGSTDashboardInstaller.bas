Attribute VB_Name = "modGSTDashboardInstaller"
Option Explicit

Public Sub GSTAddinInstallDashboard()
    'Run once. Requires Excel Trust Center > Trust access to the VBA project object model.
    Dim vbProj As Object, comp As Object, designer As Object, cm As Object
    Dim stage As String, created As Boolean
    On Error GoTo InstallError
    stage = "Access VBA project"
    Set vbProj = ThisWorkbook.VBProject
    'Create the blank UserForm manually first (Insert > UserForm).
    'This bypasses Error 75 raised by VBComponents.Add(3).
    stage = "Find manually created UserForm"
    On Error Resume Next
    Set comp = vbProj.VBComponents("frmGSTDashboard")
    On Error GoTo InstallError
    If comp Is Nothing Then
        MsgBox "First create a blank UserForm using Insert > UserForm, then rename its (Name) to frmGSTDashboard.", vbInformation
        Exit Sub
    End If
    If comp.Type <> 3 Then
        MsgBox "frmGSTDashboard exists but is not a UserForm.", vbExclamation
        Exit Sub
    End If
    If comp.CodeModule.CountOfLines > 3 Or comp.designer.Controls.Count > 0 Then
        MsgBox "frmGSTDashboard is not blank. Create a blank UserForm before installing to avoid overwriting existing controls or code.", vbExclamation
        Exit Sub
    End If
    stage = "Set UserForm appearance"
    Set designer = comp.designer
    'Form-level properties are set through VBComponent.Properties; the Designer object
    'does not reliably expose Width/Height/etc. (Error 438).
    comp.Properties("Caption") = "GST Reconciliation Pro"
    comp.Properties("Width") = 940
    comp.Properties("Height") = 560
    comp.Properties("BackColor") = RGB(15, 23, 42)
    'StartUpPosition omitted: some Excel/MSForms builds do not expose it through designer automation.
    stage = "Create page background"
    'ONE background label, created first so it sits at the bottom of the z-order.
    'Frames were removed: they were drawn on top of the page controls and hid them.
    AddPanel designer, "lblPanel", 250, 66, 652, 402
    AddPanel designer, "pnlTotal", 264, 88, 146, 106
    AddPanel designer, "pnlMatched", 421, 88, 146, 106
    AddPanel designer, "pnlBooks", 578, 88, 146, 106
    AddPanel designer, "pnlPortal", 735, 88, 146, 106
    stage = "Create sidebar controls"
    'Left sidebar
    AddLabel designer, "lblBrand", "GST  RECONCILIATION", 18, 16, 220, 25, 15, True
    AddLabel designer, "lblTagline", "GST reconciliation workspace", 19, 42, 222, 17, 9, False
    AddButton designer, "cmdHome", "Dashboard", 18, 96, 198, 34
    AddButton designer, "cmdImport", "Data Import", 18, 136, 198, 34
    AddButton designer, "cmdReconcile", "Run Reconciliation", 18, 176, 198, 34
    AddButton designer, "cmdResults", "Results", 18, 216, 198, 34
    AddButton designer, "cmdReports", "Reports", 18, 256, 198, 34
    AddButton designer, "cmdLicense", "Feature License", 18, 296, 198, 34
    AddButton designer, "cmdClose", "Exit dashboard", 18, 464, 198, 30
    AddLabel designer, "lblCurrent", "Dashboard", 252, 24, 610, 30, 19, True
    AddLabel designer, "lblStatus", "Ready", 255, 487, 590, 22, 10, False
    stage = "Create page controls"
    AddLabel designer, "lblTotalCaption", "Total records", 274, 102, 124, 18, 10, False
    AddLabel designer, "lblTotalValue", "--", 274, 126, 128, 36, 24, True
    AddLabel designer, "lblMatchCaption", "Matched", 431, 102, 120, 18, 10, False
    AddLabel designer, "lblMatchValue", "--", 431, 126, 120, 36, 24, True
    AddLabel designer, "lblMissingBooksCaption", "Missing in Books", 588, 102, 130, 18, 10, False
    AddLabel designer, "lblMissingBooksValue", "--", 588, 126, 120, 36, 24, True
    AddLabel designer, "lblMissingPortalCaption", "Missing in Portal", 745, 102, 130, 18, 10, False
    AddLabel designer, "lblMissingPortalValue", "--", 745, 126, 120, 36, 24, True
    AddButton designer, "cmdRefresh", "Refresh dashboard", 274, 230, 190, 38
    AddLabel designer, "lblIntro", "Keep this panel open while you review or update sheets in your data workbook.", 274, 290, 565, 34, 11, False
    AddLabel designer, "lblImportInfo", "Choose an import. Actions run in the active GST data workbook.", 274, 98, 585, 58, 12, False
    AddButton designer, "cmdImportRun", "Import SAP invoices", 274, 176, 190, 38
    AddButton designer, "cmdSAPNotes", "Import SAP CN / DN", 480, 176, 190, 38
    AddButton designer, "cmdGSTR2A", "Import GSTR-2A", 686, 176, 190, 38
    AddButton designer, "cmdGSTR2B", "Import GSTR-2B", 274, 230, 190, 38
    AddButton designer, "cmdReceivables", "Import receivables", 480, 230, 190, 38
    AddLabel designer, "lblRunInfo", "Run the standard sequence in your active GST data workbook. Worksheets remain available while this panel is open.", 274, 98, 585, 80, 12, False
    AddButton designer, "cmdReconcileRun", "Run reconciliation workflow", 274, 190, 248, 40
    AddButton designer, "cmdValidateRun", "Validate SAP CN / DN", 274, 248, 220, 38
    AddLabel designer, "lblResultsText", "No data yet", 274, 98, 575, 110, 12, False
    AddLabel designer, "lblReportInfo", "Reports are feature-locked in the demo configuration.", 274, 98, 540, 70, 12, False
    AddButton designer, "cmdReportRun", "Run configured report", 274, 188, 205, 38
    AddLabel designer, "lblLicenseInfo", "No license connected", 274, 98, 585, 240, 12, False
    stage = "Generate UserForm VBA events"
    Set cm = comp.CodeModule
    'Only add Option Explicit if the blank form module is empty (avoids duplicate when
    'Require Variable Declaration is enabled in the VBE).
    If cm.CountOfLines = 0 Then cm.InsertLines 1, "Option Explicit"
    cm.InsertLines cm.CountOfLines + 1, "Private currentPage As String"
    cm.InsertLines cm.CountOfLines + 1, ""
    cm.InsertLines cm.CountOfLines + 1, "Private Sub UserForm_Initialize()"
    cm.InsertLines cm.CountOfLines + 1, "    Me.BackColor = RGB(15, 23, 42)"
    cm.InsertLines cm.CountOfLines + 1, "    Me.StartUpPosition = 2"
    cm.InsertLines cm.CountOfLines + 1, "    ShowPage ""DASHBOARD"""
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, ""
    cm.InsertLines cm.CountOfLines + 1, "Private Sub ShowPage(ByVal pageName As String)"
    cm.InsertLines cm.CountOfLines + 1, "    currentPage = pageName"
    cm.InsertLines cm.CountOfLines + 1, "    lblStatus.Caption = ""Ready"""
    cm.InsertLines cm.CountOfLines + 1, "    lblTotalCaption.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblTotalValue.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblMatchCaption.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblMatchValue.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblMissingBooksCaption.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblMissingBooksValue.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblMissingPortalCaption.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblMissingPortalValue.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblIntro.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    cmdRefresh.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    pnlTotal.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    pnlMatched.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    pnlBooks.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    pnlPortal.Visible = (pageName = ""DASHBOARD"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblImportInfo.Visible = (pageName = ""IMPORT"")"
    cm.InsertLines cm.CountOfLines + 1, "    cmdImportRun.Visible = (pageName = ""IMPORT"")"
    cm.InsertLines cm.CountOfLines + 1, "    cmdSAPNotes.Visible = (pageName = ""IMPORT"")"
    cm.InsertLines cm.CountOfLines + 1, "    cmdGSTR2A.Visible = (pageName = ""IMPORT"")"
    cm.InsertLines cm.CountOfLines + 1, "    cmdGSTR2B.Visible = (pageName = ""IMPORT"")"
    cm.InsertLines cm.CountOfLines + 1, "    cmdReceivables.Visible = (pageName = ""IMPORT"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblRunInfo.Visible = (pageName = ""RECONCILE"")"
    cm.InsertLines cm.CountOfLines + 1, "    cmdReconcileRun.Visible = (pageName = ""RECONCILE"")"
    cm.InsertLines cm.CountOfLines + 1, "    cmdValidateRun.Visible = (pageName = ""RECONCILE"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblResultsText.Visible = (pageName = ""RESULTS"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblReportInfo.Visible = (pageName = ""REPORTS"")"
    cm.InsertLines cm.CountOfLines + 1, "    cmdReportRun.Visible = (pageName = ""REPORTS"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblLicenseInfo.Visible = (pageName = ""LICENSE"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblCurrent.Caption = StrConv(LCase$(pageName), vbProperCase)"
    cm.InsertLines cm.CountOfLines + 1, "    If pageName = ""DASHBOARD"" Or pageName = ""RESULTS"" Then RefreshStats"
    cm.InsertLines cm.CountOfLines + 1, "    If pageName = ""LICENSE"" Then RefreshLicense"
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, ""
    cm.InsertLines cm.CountOfLines + 1, "Private Sub RefreshStats()"
    cm.InsertLines cm.CountOfLines + 1, "    Dim wb As Workbook, ws As Worksheet, n As Long, lastRow As Long"
    cm.InsertLines cm.CountOfLines + 1, "    Dim matched As Long, mb As Long, mp As Long"
    cm.InsertLines cm.CountOfLines + 1, "    Dim errorText As String"
    cm.InsertLines cm.CountOfLines + 1, "    On Error GoTo RefreshFailed"
    cm.InsertLines cm.CountOfLines + 1, "    Set wb = GSTAddinGetDataWorkbook()"
    cm.InsertLines cm.CountOfLines + 1, "    Set ws = wb.Worksheets(""Reconciliation"")"
    cm.InsertLines cm.CountOfLines + 1, "    lastRow = ws.Cells(ws.Rows.Count, ""D"").End(xlUp).Row"
    cm.InsertLines cm.CountOfLines + 1, "    If lastRow < 2 Then"
    cm.InsertLines cm.CountOfLines + 1, "        n = 0"
    cm.InsertLines cm.CountOfLines + 1, "    Else"
    cm.InsertLines cm.CountOfLines + 1, "        n = lastRow - 1"
    cm.InsertLines cm.CountOfLines + 1, "    End If"
    cm.InsertLines cm.CountOfLines + 1, "    matched = Application.CountIf(ws.Range(""D2:D"" & Application.Max(2, lastRow)), ""Matched"")"
    cm.InsertLines cm.CountOfLines + 1, "    mb = Application.CountIf(ws.Range(""D2:D"" & Application.Max(2, lastRow)), ""Missing in Books"")"
    cm.InsertLines cm.CountOfLines + 1, "    mp = Application.CountIf(ws.Range(""D2:D"" & Application.Max(2, lastRow)), ""Missing in Portal"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblTotalValue.Caption = Format$(n, ""#,##0"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblMatchValue.Caption = Format$(matched, ""#,##0"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblMissingBooksValue.Caption = Format$(mb, ""#,##0"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblMissingPortalValue.Caption = Format$(mp, ""#,##0"")"
    cm.InsertLines cm.CountOfLines + 1, "    lblResultsText.Caption = ""Total "" & n & "" | Matched "" & matched & "" | Missing in Books "" & mb & "" | Missing in Portal "" & mp"
    cm.InsertLines cm.CountOfLines + 1, "    lblStatus.Caption = ""Connected: "" & wb.Name"
    cm.InsertLines cm.CountOfLines + 1, "    Exit Sub"
    cm.InsertLines cm.CountOfLines + 1, "RefreshFailed:"
    cm.InsertLines cm.CountOfLines + 1, "    errorText = Err.Description"
    cm.InsertLines cm.CountOfLines + 1, "    lblTotalValue.Caption = ""--"": lblMatchValue.Caption = ""--"""
    cm.InsertLines cm.CountOfLines + 1, "    lblMissingBooksValue.Caption = ""--"": lblMissingPortalValue.Caption = ""--"""
    cm.InsertLines cm.CountOfLines + 1, "    lblResultsText.Caption = ""Unable to refresh dashboard: "" & errorText"
    cm.InsertLines cm.CountOfLines + 1, "    lblStatus.Caption = ""Data workbook unavailable"""
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, ""
    cm.InsertLines cm.CountOfLines + 1, "Private Sub RefreshLicense()"
    cm.InsertLines cm.CountOfLines + 1, "    lblLicenseInfo.Caption = ""DEMO CONFIGURATION - no remote license connected."" & vbCrLf & _"
    cm.InsertLines cm.CountOfLines + 1, "        ""Allowed: Dashboard, Import, Reconcile, Results"" & vbCrLf & _"
    cm.InsertLines cm.CountOfLines + 1, "        ""Locked: Reports, advanced matching, exports."" & vbCrLf & vbCrLf & _"
    cm.InsertLines cm.CountOfLines + 1, "        ""Connect a server-backed license verifier before distribution."""
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, ""
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdHome_Click(): ShowPage ""DASHBOARD"": End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdImport_Click(): ShowPage ""IMPORT"": End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdReconcile_Click(): ShowPage ""RECONCILE"": End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdResults_Click(): ShowPage ""RESULTS"": End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdReports_Click(): ShowPage ""REPORTS"": End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdLicense_Click(): ShowPage ""LICENSE"": End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdRefresh_Click(): RefreshStats: End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdImportRun_Click()"
    cm.InsertLines cm.CountOfLines + 1, "    GSTAddinRunConfiguredMacro ""IMPORT"", GST_MACRO_IMPORT"
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdSAPNotes_Click()"
    cm.InsertLines cm.CountOfLines + 1, "    GSTAddinRunConfiguredMacro ""IMPORT"", ""Import_SAP_CN_DN"""
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdGSTR2A_Click()"
    cm.InsertLines cm.CountOfLines + 1, "    GSTAddinRunConfiguredMacro ""IMPORT"", ""Import_GSTR2A_Portal_Files"""
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdGSTR2B_Click()"
    cm.InsertLines cm.CountOfLines + 1, "    GSTAddinRunConfiguredMacro ""IMPORT"", ""Import_GSTR2B_Portal_Files"""
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdReceivables_Click()"
    cm.InsertLines cm.CountOfLines + 1, "    GSTAddinRunConfiguredMacro ""IMPORT"", ""Import_All_Receivable_Ledgers"""
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdReconcileRun_Click()"
    cm.InsertLines cm.CountOfLines + 1, "    GSTAddinRunConfiguredMacro ""RECONCILE"", GST_MACRO_RECONCILE"
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdValidateRun_Click()"
    cm.InsertLines cm.CountOfLines + 1, "    GSTAddinRunConfiguredMacro ""RECONCILE"", ""SAP_Validate_CN_DN_Register"""
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdReportRun_Click()"
    cm.InsertLines cm.CountOfLines + 1, "    GSTAddinRunConfiguredMacro ""REPORTS"", GST_MACRO_REPORT"
    cm.InsertLines cm.CountOfLines + 1, "End Sub"
    cm.InsertLines cm.CountOfLines + 1, "Private Sub cmdClose_Click(): Unload Me: End Sub"
    MsgBox "Dashboard created. Save this project as an XLAM add-in, then run GSTAddinOpenDashboard.", vbInformation
    Exit Sub
InstallError:
    Dim problem As String
    problem = "Setup failed at: " & stage & vbCrLf & _
        "Error " & Err.Number & ": " & Err.Description
    On Error Resume Next
    'Keep manually created UserForm available for inspection after failure.
    On Error GoTo 0
    MsgBox problem & vbCrLf & vbCrLf & _
        "If access is denied, enable Trust access to the VBA project object model.", vbExclamation
End Sub

Private Sub AddLabel(ByVal d As Object, ByVal nm As String, ByVal caption As String, _
    ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
    ByVal fontSize As Single, ByVal strong As Boolean)
    Dim c As Object
    Set c = d.Controls.Add("Forms.Label.1", nm, True)
    With c
        .caption = caption: .Left = x: .Top = y: .Width = w: .Height = h
        .BackStyle = 0: .ForeColor = RGB(226, 232, 240)
        .Font.name = "Segoe UI": .Font.Size = fontSize: .Font.Bold = strong
        .WordWrap = True
    End With
End Sub

Private Sub AddButton(ByVal d As Object, ByVal nm As String, ByVal caption As String, _
    ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    Dim c As Object
    Set c = d.Controls.Add("Forms.CommandButton.1", nm, True)
    With c
        .caption = caption: .Left = x: .Top = y: .Width = w: .Height = h
        .BackColor = RGB(37, 99, 173): .ForeColor = RGB(255, 255, 255)
        .Font.name = "Segoe UI": .Font.Size = 10
        'Avoid setting TakeFocusOnClick: unavailable on some MSForms versions.
    End With
End Sub

Private Sub AddPanel(ByVal d As Object, ByVal nm As String, _
    ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    Dim c As Object
    Set c = d.Controls.Add("Forms.Label.1", nm, True)
    With c
        .caption = "": .Left = x: .Top = y: .Width = w: .Height = h
        .BackStyle = 1: .BackColor = RGB(30, 41, 59)
    End With
End Sub
