Attribute VB_Name = "mod_Reconciliation_Amount"
Option Explicit

'2026-10-26: source-neutral finish step. All existing columns retained.
'Base reconciliation owns source loading. This module recalculates only
'differences and BK, so running it after CN sign correction is safe.
Private Const SH_RECON As String = "Reconciliation"
Private Const SH_DASHBOARD As String = "Dashboard"

Public Sub Finish_TCSION_Reconciliation_Update()
    Dim oldCalc As XlCalculation, oldEvents As Boolean, oldScreen As Boolean
    Dim message As String
    oldCalc = Application.Calculation
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Refresh_Reconciliation_Amount_Pairs
    Refresh_Dashboard_Formulas
    ThisWorkbook.Worksheets(SH_RECON).Calculate
    ThisWorkbook.Worksheets(SH_DASHBOARD).Calculate
CleanExit:
    Application.Calculation = oldCalc
    Application.EnableEvents = oldEvents
    Application.ScreenUpdating = oldScreen
    If Len(message) > 0 Then MsgBox message, vbCritical, "Reconciliation amount update"
    Exit Sub
Failed:
    message = "Amount update stopped: " & Err.Description
    Resume CleanExit
End Sub

Public Sub Refresh_Reconciliation_Amount_Pairs()
    Dim ws As Worksheet, lastRow As Long, data As Variant
    Dim i As Long, j As Long, status As String, cols As Variant
    Set ws = ThisWorkbook.Worksheets(SH_RECON)
    lastRow = ws.Cells(ws.rows.Count, "A").End(xlUp).Row
    If lastRow < 2 Then Exit Sub
    'Validate all source amounts before any amount/formula writes.
    data = ws.Range("P2:AE" & lastRow).Value2
    cols = Array(1, 2, 4, 5, 7, 8, 10, 11, 13, 14, 15)
    For i = 1 To UBound(data, 1)
        For j = 0 To UBound(cols)
            AMCheckNumber data(i, cols(j)), i + 1, cols(j) + 15
        Next j
    Next i
    Set_Reconciliation_Headers
    'Do not reload TCS sources or rewrite taxable/tax/invoice values.
    ws.Range("R2:R" & lastRow).FormulaR1C1 = "=RC[-2]-RC[-1]"
    ws.Range("U2:U" & lastRow).FormulaR1C1 = "=RC[-2]-RC[-1]"
    ws.Range("X2:X" & lastRow).FormulaR1C1 = "=RC[-2]-RC[-1]"
    ws.Range("AA2:AA" & lastRow).FormulaR1C1 = "=RC[-2]-RC[-1]"
    ws.Range("AE2:AE" & lastRow).FormulaR1C1 = "=RC[-2]-RC[-1]"
    'AB Cess Diff remains authoritative: separate cess columns do not exist.
    'Missing rows use their own signed tax; paired rows show residual tax.
    ws.Range("BK2:BK" & lastRow).FormulaR1C1 = _
        "=IF(AND(LEN(TRIM(RC8))=0,LEN(TRIM(RC9))>0),SUM(RC20,RC23,RC26)-N(RC28)," & _
        "IF(AND(LEN(TRIM(RC8))>0,LEN(TRIM(RC9))=0),SUM(RC19,RC22,RC25,RC28)," & _
        "IF(UPPER(TRIM(RC4))=""MISSING IN BOOKS"",SUM(RC20,RC23,RC26)-N(RC28)," & _
        "IF(UPPER(TRIM(RC4))=""MISSING IN GSTR-2B"",SUM(RC19,RC22,RC25,RC28),SUM(RC21,RC24,RC27,RC28)))))"
    ws.Range("P2:AE" & lastRow).numberFormat = "#,##0.00;[Red](#,##0.00);-"
    ws.Range("BK2:BK" & lastRow).numberFormat = "#,##0.00;[Red](#,##0.00);-"
    ws.Calculate
End Sub

Private Sub AMCheckNumber(ByVal value As Variant, ByVal r As Long, ByVal c As Long)
    If IsError(value) Then GoTo InvalidNumber
    If IsEmpty(value) Then Exit Sub
    If Len(Trim$(CStr(value))) = 0 Then Exit Sub
    If IsNumeric(value) Then Exit Sub
InvalidNumber:
    Err.Raise vbObjectError + 9501, , "Non-numeric source amount at Reconciliation row " & _
        CStr(r) & ", column " & CStr(c) & ". Correct it before refreshing amounts."
End Sub

Private Sub Set_Reconciliation_Headers()
    Dim ws As Worksheet, headers As Variant, audit As Variant, i As Long
    Set ws = ThisWorkbook.Worksheets(SH_RECON)
    headers = Array("Taxable - BOA", "Taxable - GSTN", "Taxable Diff", _
        "IGST - BOA", "IGST - GSTN", "IGST Diff", "CGST - BOA", "CGST - GSTN", _
        "CGST Diff", "SGST - BOA", "SGST - GSTN", "SGST Diff", "Cess Diff", _
        "Invoice Value - BOA", "Invoice Value - GSTN", "Invoice Value Diff", _
        "Mismatch / Adjustment Basis", "Original Claim Type", "Notes / Source Rows", _
        "Document Type", "RCM Applicable", "BOA Register Treatment")
    For i = 0 To UBound(headers)
        'Preserve existing aliases, including SAP CN/DN Validation in AK.
        If Len(Trim$(CStr(ws.Cells(1, 16 + i).Value2))) = 0 Then
            ws.Cells(1, 16 + i).Value2 = headers(i)
        End If
    Next i
    audit = Array("Aggregation Status", "Self GSTIN", "Section", "Supplier GSTIN", _
        "Normalized Document No", "Document Date", "Return Period", "Vendor Name", _
        "ERP Row Count", "GET Row Count", "ERP Source Rows", "GET Source Rows", _
        "Invoice Value - ERP", "Invoice Value - GET", "Invoice Value Diff", _
        "Taxable - ERP", "Taxable - GET", "Taxable Diff", "IGST Diff", "CGST Diff", _
        "SGST Diff", "Cess Diff", "Aggregation Key", "Aggregation Remarks")
    For i = 0 To UBound(audit)
        If Len(Trim$(CStr(ws.Cells(1, 38 + i).Value2))) = 0 Then
            ws.Cells(1, 38 + i).Value2 = audit(i)
        End If
    Next i
    If Len(Trim$(CStr(ws.Range("BK1").Value2))) = 0 Then ws.Range("BK1").Value2 = "Total Tax"
End Sub

Private Sub Refresh_Dashboard_Formulas()
    Dim ws As Worksheet, lastRow As Long, heads As Variant, j As Long
    Set ws = ThisWorkbook.Worksheets(SH_DASHBOARD)
    lastRow = ThisWorkbook.Worksheets(SH_RECON).Cells( _
        ThisWorkbook.Worksheets(SH_RECON).rows.Count, "A").End(xlUp).Row
    If lastRow < 2 Then lastRow = 2
    heads = Array("T", "W", "Z", "S", "V", "Y")
    For j = 0 To 5
        If j < 3 Then
            ws.Cells(8, j + 2).Formula = AMSumIf(heads(j), lastRow, "MISSING IN BOOKS")
        Else
            ws.Cells(9, j - 1).Formula = AMSumIf(heads(j), lastRow, "MISSING IN GSTR-2B")
        End If
    Next j
End Sub

Private Function AMSumIf(ByVal head As String, ByVal lastRow As Long, ByVal status As String) As String
    AMSumIf = "=SUMIFS(Reconciliation!$" & head & "$2:$" & head & "$" & lastRow & _
        ",Reconciliation!$D$2:$D$" & lastRow & ",""" & status & """)"
End Function
