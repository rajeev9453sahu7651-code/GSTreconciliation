Attribute VB_Name = "modGSTDashboardRuntime"
Option Explicit

'Import actions target public macros in the active data workbook.
Public Const GST_MACRO_IMPORT As String = "Import_SAP_Regular_Invoices"
'This workflow runs from the add-in and dispatches each step to the data workbook.
Public Const GST_MACRO_RECONCILE As String = "GSTAddinRunReconciliationWorkflow"
Public Const GST_MACRO_REPORT As String = ""

'Feature IDs are placeholders until an actual server-backed license is connected.
Public Function GSTAddinFeatureAllowed(ByVal featureId As String) As Boolean
    Select Case UCase$(Trim$(featureId))
        Case "DASHBOARD", "IMPORT", "RECONCILE", "RESULTS"
            GSTAddinFeatureAllowed = True 'DEMO ONLY: replace with server-approved license permissions
        Case Else
            GSTAddinFeatureAllowed = False
    End Select
End Function

Public Sub GSTAddinRunConfiguredMacro(ByVal featureId As String, ByVal macroName As String)
    Dim dataWorkbook As Workbook

    If Not GSTAddinFeatureAllowed(featureId) Then
        MsgBox "Feature not enabled: " & featureId, vbExclamation, "Feature license"
        Exit Sub
    End If
    If Len(Trim$(macroName)) = 0 Then
        MsgBox "No macro configured for " & featureId & "." & vbCrLf & _
               "Edit the GST_MACRO_* constants in modGSTDashboardRuntime.", _
               vbInformation, "Setup required"
        Exit Sub
    End If
    If StrComp(macroName, "GSTAddinRunReconciliationWorkflow", _
               vbTextCompare) = 0 Then
        GSTAddinRunReconciliationWorkflow
        Exit Sub
    End If
    On Error GoTo Failed
    Set dataWorkbook = GSTAddinGetDataWorkbook()
    GSTRunMacroInWorkbook dataWorkbook, macroName
    Exit Sub
Failed:
    MsgBox "Macro could not run: " & macroName & vbCrLf & _
           Err.Description, vbExclamation, "GST Reconciliation"
End Sub

Public Sub GSTAddinRunReconciliationWorkflow()
    Dim dataWorkbook As Workbook
    Dim currentStep As String
    On Error GoTo WorkflowFailed

    Set dataWorkbook = GSTAddinGetDataWorkbook()

    currentStep = "Normalize source dumps"
    GSTRunMacroInWorkbook dataWorkbook, "Normalize_Source_Dumps"

    currentStep = "Correct TCSION reconciliation"
    GSTRunMacroInWorkbook dataWorkbook, "TCSION_Correct_Reconciliation"

    currentStep = "Flip credit-note signs"
    GSTRunMacroInWorkbook dataWorkbook, "RunCreditNoteSignFlip"

    currentStep = "Match GSTIN zero-net entries"
    GSTRunMacroInWorkbook dataWorkbook, "RunGSTINZeroNetMatch"

    MsgBox "Reconciliation workflow completed in " & dataWorkbook.Name & ".", _
           vbInformation, "GST Reconciliation"
    Exit Sub

WorkflowFailed:
    MsgBox "Workflow stopped during: " & currentStep & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbExclamation, "GST Reconciliation"
End Sub

Public Function GSTAddinGetDataWorkbook() As Workbook
    Dim activeBook As Workbook
    Dim candidate As Workbook
    Dim match As Workbook

    Set activeBook = Application.ActiveWorkbook
    If Not activeBook Is Nothing Then
        If GSTAddinIsDataWorkbook(activeBook) Then
            Set GSTAddinGetDataWorkbook = activeBook
            Exit Function
        End If
    End If

    For Each candidate In Application.Workbooks
        If GSTAddinIsDataWorkbook(candidate) Then
            If Not match Is Nothing Then
                Err.Raise vbObjectError + 701, "GSTAddinGetDataWorkbook", _
                    "More than one GST data workbook is open. Activate the workbook to use."
            End If
            Set match = candidate
        End If
    Next candidate

    If Not match Is Nothing Then
        Set GSTAddinGetDataWorkbook = match
        Exit Function
    End If

    Err.Raise vbObjectError + 702, "GSTAddinGetDataWorkbook", _
        "Open and activate the GST reconciliation .xlsm workbook, then try again."
End Function

Private Function GSTAddinIsDataWorkbook(ByVal wb As Workbook) As Boolean
    If wb Is ThisWorkbook Or wb.IsAddin Then Exit Function
    If Not GSTAddinHasWorksheet(wb, "Reconciliation") Then Exit Function
    If Not GSTAddinHasWorksheet(wb, "SAP Dump") Then Exit Function
    GSTAddinIsDataWorkbook = True
End Function

Private Function GSTAddinHasWorksheet(ByVal wb As Workbook, _
                                      ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    GSTAddinHasWorksheet = Not ws Is Nothing
End Function

Private Sub GSTRunMacroInWorkbook(ByVal wb As Workbook, _
                                  ByVal macroName As String)
    Application.Run "'" & Replace(wb.Name, "'", "''") & "'!" & macroName
End Sub

Public Sub GSTAddinOpenDashboard()
    frmGSTDashboard.Show vbModeless
End Sub

'Run GSTAddinOpenDashboard from the add-in's macro list to show the floating UI.
