Attribute VB_Name = "Refresh_all_data"
Sub RefreshAllAndFixDates()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim cell As Range
    Dim rng As Range
    Dim dtValue As Date
    
    Set wb = ThisWorkbook
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    On Error Resume Next
    
    '--- STEP 1: Fix text-formatted dates in all sheets ---
    For Each ws In wb.Worksheets
        Set rng = ws.UsedRange
        For Each cell In rng
            If cell.HasFormula = False And Not IsEmpty(cell) Then
                ' Only touch cells that LOOK like dates but are stored as text
                If cell.numberFormat <> "General" Or Len(cell.value) > 0 Then
                    If VarType(cell.value) = vbString Then
                        If IsDate(cell.value) Then
                            dtValue = CDate(cell.value)
                            cell.value = dtValue
                            cell.numberFormat = "dd-mmm-yyyy"
                        End If
                    End If
                End If
            End If
        Next cell
    Next ws
    
    '--- STEP 2: Refresh all Power Query connections ---
    wb.RefreshAll
    
    ' Give async queries time to complete before pivot refresh
    Application.Wait (Now + TimeValue("0:00:03"))
    
    '--- STEP 3: Refresh all Pivot Tables (belt & suspenders) ---
    For Each ws In wb.Worksheets
        Dim pt As PivotTable
        For Each pt In ws.PivotTables
            pt.RefreshTable
        Next pt
    Next ws
    
    On Error GoTo 0
    
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    
    Calculate
    
    MsgBox "All connections refreshed and text dates converted.", vbInformation

End Sub
