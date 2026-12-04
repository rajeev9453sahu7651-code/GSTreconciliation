Attribute VB_Name = "modGSTDashboardRuntime"
Option Explicit

'EDIT THESE MACRO NAMES to match your existing Public Subs.
Public Const GST_MACRO_IMPORT As String = ""
Public Const GST_MACRO_RECONCILE As String = ""
Public Const GST_MACRO_REPORT As String = ""

'Feature IDs are placeholders until an actual server-backed license is connected.
Public Function GSTFeatureAllowed(ByVal featureId As String) As Boolean
    Select Case UCase$(Trim$(featureId))
        Case "DASHBOARD", "IMPORT", "RECONCILE", "RESULTS"
            GSTFeatureAllowed = True 'DEMO ONLY: replace with server-approved license permissions
        Case Else
            GSTFeatureAllowed = False
    End Select
End Function

Public Sub GSTRunConfiguredMacro(ByVal featureId As String, ByVal macroName As String)
    If Not GSTFeatureAllowed(featureId) Then
        MsgBox "Feature not enabled: " & featureId, vbExclamation, "Feature license"
        Exit Sub
    End If
    If Len(Trim$(macroName)) = 0 Then
        MsgBox "No macro configured for " & featureId & "." & vbCrLf & _
               "Edit the GST_MACRO_* constants in modGSTDashboardRuntime.", _
               vbInformation, "Setup required"
        Exit Sub
    End If
    On Error GoTo Failed
    Application.run "'" & Replace(ThisWorkbook.name, "'", "''") & "'!" & macroName
    Exit Sub
Failed:
    MsgBox "Macro could not run: " & macroName & vbCrLf & Err.Description, vbExclamation
End Sub

Public Sub GSTOpenDashboard()
    frmGSTDashboard.Show vbModeless
End Sub

'Optional auto-open: call GSTOpenDashboard from Workbook_Open after testing.
