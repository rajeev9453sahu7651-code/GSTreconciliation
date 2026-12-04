Attribute VB_Name = "modCreditNoteSign"
Option Explicit

'True  = use the SAP validation verdict when its column exists.
'False = always use only the Document Type column.
Private Const USE_SAP_VALIDATION_IF_PRESENT As Boolean = True

'===========================================================
' STANDALONE CREDIT NOTE SIGN-FLIP MODULE
'
' Single responsibility: for every row on the Reconciliation
' sheet that is ultimately treated as a Credit Note, flip its
' amount columns to negative. Debit Notes and everything else
' are left untouched.
'
' OPTIONAL: SAP CN/DN VALIDATION (modSAPCNDNValidation)
' (SAP_Validate_CN_DN_Register)
'
'   This module works WITH or WITHOUT that validation.
'   - Not run -> the "BOA Register Treatment" column does not
'     exist and the "Document Type" column is used.
'   - Run -> its verdict overrides Document Type where it says
'     "Treat as CN" / "Treat as DN".
'   - Set USE_SAP_VALIDATION_IF_PRESENT = False (below) to ignore
'     the column even if it exists on the sheet.
'
'
'   That module cross-checks the TCS-derived Document Type
'   against your SAP books register and writes a verdict into
'   a "BOA Register Treatment" column, e.g.:
'     "CONFIRMED CN - Treat as CN | ..."
'     "TCS ERROR: TCS shows DN; BOA confirms CN - Treat as CN | ..."
'     "AMBIGUOUS BOA MATCH - Manual review required | ..."
'     "NOT FOUND IN SAP BOA REGISTER - Review note number and GSTIN"
'   It does NOT overwrite the original "Document Type" column -
'   it only adds this corrected verdict alongside it.
'
'   This module therefore decides each row's treatment as:
'     1. If "BOA Register Treatment" says "Treat as CN" or
'        "Treat as DN" - use that (the SAP-validated answer
'        overrides TCS where the two disagree).
'     2. Otherwise (blank, AMBIGUOUS, NOT FOUND, or the SAP
'        validation was never run / column doesn't exist) -
'        fall back to the original "Document Type" column.
'
' All columns are located by HEADER NAME, not fixed letters,
' because SAP_Validate_CN_DN_Register inserts/appends its
' column dynamically and can shift everything after it.
'
' Run order:
'   1. TCSION_Correct_Reconciliation   (writes the base sheet,
'      incl. Document Type, with all amounts still positive)
'   2. SAP_Validate_CN_DN_Register     (optional - adds "BOA
'      Register Treatment" if you validate against SAP)
'   3. RunCreditNoteSignFlip           (this module)
'   4. RunMatchAfterAggregation        (GSTIN-level netting,
'      needs the negative signs from step 3 to net correctly)
'
'   (If TCSION_Reconcile_GSTR2A is run, run RunCreditNoteSignFlip
'   once more afterwards.)
'
' GSTR-2A BLOCK (added by TCSION_Reconcile_GSTR2A):
'   If the Reconciliation sheet carries the "GSTR-2A ..." columns,
'   the same Credit Note rows are also flipped there (only rows
'   whose "GSTR-2A Run Status" is PROCESSED), and the 2A difference
'   columns are recomputed as BOA - GSTR-2A.
'   Run this module AGAIN after TCSION_Reconcile_GSTR2A so the new
'   2A columns get the same sign treatment as the main columns.
'
' Safe to re-run: a field is only flipped when it is currently
' greater than 0, so running this twice on the same sheet
' leaves already-negative values untouched.
'===========================================================

Public Sub RunCreditNoteSignFlip()

    Dim wsOutput As Worksheet
    Dim lastRow As Long
    Dim r As Long

    Dim colStatus As Long
    Dim colDocType As Long
    Dim colTreatment As Long

    Dim colTaxableBOA As Long, colTaxableGSTN As Long, colTaxableDiff As Long
    Dim colIGSTBOA As Long, colIGSTGSTN As Long, colIGSTDiff As Long
    Dim colCGSTBOA As Long, colCGSTGSTN As Long, colCGSTDiff As Long
    Dim colSGSTBOA As Long, colSGSTGSTN As Long, colSGSTDiff As Long
    Dim colCessDiff As Long
    Dim colInvoiceBOA As Long, colInvoiceGSTN As Long, colInvoiceDiff As Long

    Dim col2ARun As Long
    Dim col2ATaxable As Long, col2AIGST As Long, col2ACGST As Long
    Dim col2ASGST As Long, col2AInvoice As Long
    Dim col2ATaxableDiff As Long, col2AIGSTDiff As Long
    Dim col2ACGSTDiff As Long, col2ASGSTDiff As Long
    Dim col2ACessDiff As Long, col2AInvoiceDiff As Long
    Dim flipped2ACount As Long
    Dim summaryText As String

    Dim treatmentText As String
    Dim documentType As String
    Dim finalType As String
    Dim flippedCount As Long

    On Error GoTo ErrorHandler

    Set wsOutput = ThisWorkbook.Worksheets("Reconciliation")

    colStatus = FindHeaderColumn(wsOutput, Array("Corrected Status"))

    If colStatus = 0 Then
        MsgBox "Column 'Corrected Status' was not found. Run the " & _
               "main reconciliation macro first.", _
               vbInformation, "Credit Note Sign Flip"
        Exit Sub
    End If

    lastRow = wsOutput.Cells( _
        wsOutput.rows.Count, colStatus).End(xlUp).Row

    If lastRow < 2 Then
        MsgBox "No reconciliation data found on the Reconciliation " & _
               "sheet. Run the main reconciliation macro first.", _
               vbInformation, "Credit Note Sign Flip"
        Exit Sub
    End If

    colDocType = FindHeaderColumn(wsOutput, Array("Document Type"))

    If colDocType = 0 Then
        MsgBox "Column 'Document Type' was not found. Run the main " & _
               "reconciliation macro first - it populates Document " & _
               "Type, which this module relies on.", _
               vbExclamation, "Credit Note Sign Flip"
        Exit Sub
    End If

    'Optional - only present if SAP_Validate_CN_DN_Register has run.
    If USE_SAP_VALIDATION_IF_PRESENT Then

        colTreatment = FindHeaderColumn( _
            wsOutput, _
            Array( _
                "SAP CN/DN Validation", _
                "BOA Register Treatment"))

    End If

    colTaxableBOA = FindHeaderColumn(wsOutput, Array("Taxable - BOA"))
    colTaxableGSTN = FindHeaderColumn(wsOutput, Array("Taxable - GSTN"))
    colTaxableDiff = FindHeaderColumn(wsOutput, Array("Taxable Diff"))

    colIGSTBOA = FindHeaderColumn(wsOutput, Array("IGST - BOA"))
    colIGSTGSTN = FindHeaderColumn(wsOutput, Array("IGST - GSTN"))
    colIGSTDiff = FindHeaderColumn(wsOutput, Array("IGST Diff"))

    colCGSTBOA = FindHeaderColumn(wsOutput, Array("CGST - BOA"))
    colCGSTGSTN = FindHeaderColumn(wsOutput, Array("CGST - GSTN"))
    colCGSTDiff = FindHeaderColumn(wsOutput, Array("CGST Diff"))

    colSGSTBOA = FindHeaderColumn(wsOutput, Array("SGST - BOA"))
    colSGSTGSTN = FindHeaderColumn(wsOutput, Array("SGST - GSTN"))
    colSGSTDiff = FindHeaderColumn(wsOutput, Array("SGST Diff"))

    colCessDiff = FindHeaderColumn(wsOutput, Array("Cess Diff"))

    colInvoiceBOA = FindHeaderColumn( _
        wsOutput, Array("Invoice Value - BOA"))
    colInvoiceGSTN = FindHeaderColumn( _
        wsOutput, Array("Invoice Value - GSTN"))
    colInvoiceDiff = FindHeaderColumn( _
        wsOutput, Array("Invoice Value Diff"))

    'Optional - only present after TCSION_Reconcile_GSTR2A has run.
    col2ARun = FindHeaderColumn(wsOutput, Array("GSTR-2A Run Status"))
    col2ATaxable = FindHeaderColumn(wsOutput, Array("GSTR-2A Taxable"))
    col2AIGST = FindHeaderColumn(wsOutput, Array("GSTR-2A IGST"))
    col2ACGST = FindHeaderColumn(wsOutput, Array("GSTR-2A CGST"))
    col2ASGST = FindHeaderColumn(wsOutput, Array("GSTR-2A SGST"))
    col2AInvoice = FindHeaderColumn(wsOutput, Array("GSTR-2A Invoice Value"))
    col2ATaxableDiff = FindHeaderColumn(wsOutput, Array("Taxable Diff (BOA - GSTR-2A)", "Taxable Diff vs GSTR-2A"))
    col2AIGSTDiff = FindHeaderColumn(wsOutput, Array("IGST Diff (BOA - GSTR-2A)", "IGST Diff vs GSTR-2A"))
    col2ACGSTDiff = FindHeaderColumn(wsOutput, Array("CGST Diff (BOA - GSTR-2A)", "CGST Diff vs GSTR-2A"))
    col2ASGSTDiff = FindHeaderColumn(wsOutput, Array("SGST Diff (BOA - GSTR-2A)", "SGST Diff vs GSTR-2A"))
    col2ACessDiff = FindHeaderColumn(wsOutput, Array("Cess Diff (BOA - GSTR-2A)", "Cess Diff vs GSTR-2A"))
    col2AInvoiceDiff = FindHeaderColumn(wsOutput, Array("Invoice Value Diff (BOA - GSTR-2A)", "Invoice Value Diff vs GSTR-2A"))

    Application.StatusBar = _
        "Flipping Credit Note amounts to negative..."

    Application.ScreenUpdating = False

    flippedCount = 0

    For r = 2 To lastRow

        documentType = UCase$(Trim$(CStr( _
            wsOutput.Cells(r, colDocType).Value2)))

        finalType = documentType

        If colTreatment > 0 Then

            treatmentText = CStr(wsOutput.Cells(r, colTreatment).Value2)

            If InStr(1, treatmentText, "Treat as CN", vbTextCompare) > 0 Then
                finalType = "CN"
            ElseIf InStr(1, treatmentText, "Treat as DN", vbTextCompare) > 0 Then
                finalType = "DN"
            End If

            'Blank / AMBIGUOUS / NOT FOUND -> keep the Document
            'Type fallback already assigned above.

        End If

        If finalType = "CN" Then

            FlipPairIfPositive wsOutput, r, _
                colTaxableBOA, colTaxableGSTN, colTaxableDiff

            FlipPairIfPositive wsOutput, r, _
                colIGSTBOA, colIGSTGSTN, colIGSTDiff

            FlipPairIfPositive wsOutput, r, _
                colCGSTBOA, colCGSTGSTN, colCGSTDiff

            FlipPairIfPositive wsOutput, r, _
                colSGSTBOA, colSGSTGSTN, colSGSTDiff

            FlipPairIfPositive wsOutput, r, _
                colInvoiceBOA, colInvoiceGSTN, colInvoiceDiff

            'Cess only has a Diff column on the sheet.
            If colCessDiff > 0 Then
                If ToNumberLocal( _
                    wsOutput.Cells(r, colCessDiff).Value2) > 0 Then

                    wsOutput.Cells(r, colCessDiff).value = _
                        -ToNumberLocal( _
                            wsOutput.Cells(r, colCessDiff).Value2)

                End If
            End If

            'GSTR-2A block: only rows that were actually run against 2A.
            If col2ARun > 0 Then

                If UCase$(Trim$(CStr( _
                    wsOutput.Cells(r, col2ARun).Value2))) = "PROCESSED" Then

                    FlipPairA2 wsOutput, r, colTaxableBOA, _
                        col2ATaxable, col2ATaxableDiff

                    FlipPairA2 wsOutput, r, colIGSTBOA, _
                        col2AIGST, col2AIGSTDiff

                    FlipPairA2 wsOutput, r, colCGSTBOA, _
                        col2ACGST, col2ACGSTDiff

                    FlipPairA2 wsOutput, r, colSGSTBOA, _
                        col2ASGST, col2ASGSTDiff

                    FlipPairA2 wsOutput, r, colInvoiceBOA, _
                        col2AInvoice, col2AInvoiceDiff

                    If col2ACessDiff > 0 Then
                        If ToNumberLocal( _
                            wsOutput.Cells(r, col2ACessDiff).Value2) > 0 Then

                            wsOutput.Cells(r, col2ACessDiff).value = _
                                -ToNumberLocal( _
                                    wsOutput.Cells(r, col2ACessDiff).Value2)

                        End If
                    End If

                    flipped2ACount = flipped2ACount + 1

                End If

            End If

            flippedCount = flippedCount + 1

        End If

    Next r

    Application.ScreenUpdating = True
    Application.StatusBar = False

    summaryText = flippedCount & " Credit Note row(s) flipped to negative."

    If colTreatment > 0 Then
        summaryText = summaryText & vbCrLf & _
            "SAP register verdict was used where available."
    Else
        summaryText = summaryText & vbCrLf & _
            "SAP validation not used - Document Type column applied."
    End If

    If col2ARun > 0 Then
        summaryText = summaryText & vbCrLf & _
            flipped2ACount & " of them also updated in the GSTR-2A columns."
    End If

    MsgBox summaryText, vbInformation, "Credit Note Sign Flip"

    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    MsgBox "Error in RunCreditNoteSignFlip: " & Err.Description, _
           vbCritical, "Credit Note Sign Flip"

End Sub

'-----------------------------------------------------------
' Flips the BOA and GSTN amount in a pair of columns to
' negative (only if currently positive, so re-runs are safe),
' then recomputes the Diff column as BOA - GSTN. Any missing
' column (0) is simply skipped.
'-----------------------------------------------------------
Private Sub FlipPairIfPositive( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long, _
    ByVal boaColumn As Long, _
    ByVal gstnColumn As Long, _
    ByVal diffColumn As Long)

    Dim boaValue As Double
    Dim gstnValue As Double

    If boaColumn = 0 And gstnColumn = 0 Then Exit Sub

    If boaColumn > 0 Then
        boaValue = ToNumberLocal(ws.Cells(rowNumber, boaColumn).Value2)
        If boaValue > 0 Then
            boaValue = -boaValue
            ws.Cells(rowNumber, boaColumn).value = boaValue
        End If
    End If

    If gstnColumn > 0 Then
        gstnValue = ToNumberLocal(ws.Cells(rowNumber, gstnColumn).Value2)
        If gstnValue > 0 Then
            gstnValue = -gstnValue
            ws.Cells(rowNumber, gstnColumn).value = gstnValue
        End If
    End If

    If diffColumn > 0 Then
        ws.Cells(rowNumber, diffColumn).value = boaValue - gstnValue
    End If

End Sub

'-----------------------------------------------------------
' GSTR-2A block: flips the 2A amount to negative (only if
' currently positive, so re-runs are safe) and recomputes the
' 2A Diff as BOA - GSTR-2A. The BOA value is read after the
' main columns were already flipped. Missing columns are skipped.
'-----------------------------------------------------------
Private Sub FlipPairA2( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long, _
    ByVal boaColumn As Long, _
    ByVal a2Column As Long, _
    ByVal diffColumn As Long)

    Dim boaValue As Double
    Dim a2Value As Double

    If a2Column = 0 Then Exit Sub

    a2Value = ToNumberLocal(ws.Cells(rowNumber, a2Column).Value2)

    If a2Value > 0 Then
        a2Value = -a2Value
        ws.Cells(rowNumber, a2Column).value = a2Value
    End If

    If diffColumn > 0 And boaColumn > 0 Then
        boaValue = ToNumberLocal(ws.Cells(rowNumber, boaColumn).Value2)
        ws.Cells(rowNumber, diffColumn).value = boaValue - a2Value
    End If

End Sub

'-----------------------------------------------------------
' Locates a column by header text in row 1 (case-insensitive,
' trimmed exact match against any of the given aliases).
' Returns 0 if not found.
'-----------------------------------------------------------
Private Function FindHeaderColumn( _
    ByVal ws As Worksheet, _
    ByVal aliases As Variant) As Long

    Dim lastCol As Long
    Dim col As Long
    Dim item As Variant
    Dim headerText As String

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    For col = 1 To lastCol

        headerText = UCase$(Trim$(CStr(ws.Cells(1, col).Value2)))

        If Len(headerText) > 0 Then

            For Each item In aliases

                If headerText = UCase$(Trim$(CStr(item))) Then
                    FindHeaderColumn = col
                    Exit Function
                End If

            Next item
        End If

    Next col

End Function

Private Function ToNumberLocal( _
    ByVal value As Variant) As Double

    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then
        Exit Function
    End If

    If IsNumeric(value) Then
        ToNumberLocal = CDbl(value)
    End If

End Function



