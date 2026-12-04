Attribute VB_Name = "modTCSIONReconciliation"
Option Explicit

'===========================================================
' MACROS (run from Alt+F8)
'   TCSION_Correct_Reconciliation
'       Full reconciliation: SAP Dump vs GSTR2B Dump (as before).
'   TCSION_Reconcile_GSTR2A
'       SAP Dump vs GSTR2A Dump.
'       - Reconciliation sheet already filled: runs ONLY the rows that
'         are not matched, and writes the result in NEW columns after
'         the last filled column (existing columns are not touched).
'       - Reconciliation sheet empty: runs the full reconciliation.
'===========================================================

Private Const TWOA_TAG As String = "GSTR-2A"
Private Const TWOA_DUMP_SHEET As String = "GSTR2A Dump"
Private Const TWOA_BLOCK_COLS As Long = 24

Private gPassMode As Boolean
Private gBaseLabel As String

Private Const R_SECTION As Long = 0
Private Const R_SELF_GSTIN As Long = 1
Private Const R_SUPPLIER_GSTIN As Long = 2
Private Const R_VENDOR As Long = 3
Private Const R_DOC_NO As Long = 4
Private Const R_DOC_DATE As Long = 5
Private Const R_POS As Long = 6
Private Const R_INVOICE_VALUE As Long = 7
Private Const R_TAXABLE As Long = 8
Private Const R_IGST As Long = 9
Private Const R_CGST As Long = 10
Private Const R_SGST As Long = 11
Private Const R_CESS As Long = 12
Private Const R_ISSUE As Long = 13
Private Const R_SOURCE_ROW As Long = 14

'Additional local SAP/GSTR record fields
Private Const LR_DOC_TYPE As Long = 15
Private Const LR_RCM As Long = 16
Private Const LR_ROW_COUNT As Long = 17
Private Const LR_SOURCE_ROWS As Long = 18
Private Const LR_SUM_TAXABLE As Long = 19
Private Const LR_SUM_INVOICE As Long = 20
Private Const LR_ALT_DOCS As Long = 21

Private gVendorGSTIN As Object
Private gSelfGSTINMap As Object
Private gAltNotes As Object

'===========================================================
' NORMALIZED SAP DUMP COLUMNS
'===========================================================

Private Const SAP_STATE As Long = 1              'A
Private Const SAP_LOCATION As Long = 2           'B
Private Const SAP_INVOICE_TYPE As Long = 3       'C
Private Const SAP_CATEGORY As Long = 4           'D
Private Const SAP_DOC_NO As Long = 5             'E
Private Const SAP_DOC_DATE As Long = 6           'F
Private Const SAP_VENDOR As Long = 7             'G
Private Const SAP_SUPPLIER_GSTIN As Long = 8     'H
Private Const SAP_SELF_GSTIN As Long = 9         'I
Private Const SAP_TAXABLE As Long = 10           'J
Private Const SAP_IGST As Long = 11              'K
Private Const SAP_CGST As Long = 12              'L
Private Const SAP_SGST As Long = 13              'M
Private Const SAP_CESS As Long = 14              'N
Private Const SAP_INVOICE_VALUE As Long = 15     'O
Private Const SAP_RCM As Long = 16               'P

'Raw SAP fallback columns
Private Const SAP_RAW_INTERNAL_NO As Long = 23       'W
Private Const SAP_RAW_INVOICE_NO As Long = 26        'Z
Private Const SAP_RAW_POSTING_DATE As Long = 27      'AA
Private Const SAP_RAW_VENDOR_BILL As Long = 28       'AB
Private Const SAP_RAW_DOC_DATE As Long = 29          'AC
Private Const SAP_RAW_VENDOR As Long = 34            'AH
Private Const SAP_RAW_SUPPLIER_GSTIN As Long = 35    'AI
Private Const SAP_RAW_VENDOR_INVOICE As Long = 39    'AM
Private Const SAP_RAW_CANCELLED As Long = 50         'AX
Private Const SAP_RAW_TAX_CODE As Long = 54          'BB

'===========================================================
' NORMALIZED GSTR2B DUMP COLUMNS
'===========================================================

Private GST_STATE As Long               'A
Private GST_STATE_CODE As Long          'B
Private GST_SELF_GSTIN As Long          'C
Private GST_CATEGORY As Long            'D
Private GST_INVOICE_TYPE As Long        'E
Private GST_VENDOR As Long              'F
Private GST_SUPPLIER_GSTIN As Long      'G
Private GST_DOC_NO As Long             'J
Private GST_DOC_DATE As Long           'K
Private GST_POS As Long                 'N

'Always use signed GSTR-2B values
Private GST_INVOICE_VALUE As Long      'U
Private GST_TAXABLE As Long            'V
Private GST_IGST As Long               'W
Private GST_CGST As Long               'X
Private GST_SGST As Long               'Y
Private GST_CESS As Long               'Z
Private GST_RCM As Long                 'AB

' Aggregated Missing Records fields
Private Const AG_SELF As Long = 0
Private Const AG_SECTION As Long = 1
Private Const AG_SUPPLIER As Long = 2
Private Const AG_DOC_NORM As Long = 3
Private Const AG_DOC_DISPLAY As Long = 4
Private Const AG_DOC_DATE As Long = 5
Private Const AG_PERIOD As Long = 6
Private Const AG_VENDOR As Long = 7
Private Const AG_POS As Long = 8
Private Const AG_ROW_COUNT As Long = 9
Private Const AG_SOURCE_ROWS As Long = 10
Private Const AG_INVOICE_VALUE As Long = 11
Private Const AG_TAXABLE As Long = 12
Private Const AG_IGST As Long = 13
Private Const AG_CGST As Long = 14
Private Const AG_SGST As Long = 15
Private Const AG_CESS As Long = 16
Private Const AG_CLAIM_TYPE As Long = 17
Private Const AG_ERRORS As Long = 18
Private Const AG_MULTI_VENDOR As Long = 19
Private Const AG_MULTI_POS As Long = 20

Public Sub TCSION_Correct_Reconciliation()

    Dim wsControl As Worksheet
    Dim wsOutput As Worksheet
    Dim wsSAP As Worksheet
    Dim wsGST As Worksheet

    Dim results As Collection
    Dim counts As Object
    Dim resultItem As Variant

    Dim sourceDescription As String
    Dim fallbackGSTIN As String
    Dim valueTolerance As Double
    Dim dateTolerance As Long
    Dim normalizeSpecial As Boolean
    Dim ignoreInvoiceValue As Boolean
    Dim allowDigitsOnly As Boolean
    Dim ignoreVendorName As Boolean

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEvents As Boolean

    Dim messageText As String
    Dim messageStyle As VbMsgBoxStyle

    Set wsControl = RequiredSheet(ThisWorkbook, "Control")
    Set wsOutput = RequiredSheet(ThisWorkbook, "Reconciliation")

    valueTolerance = Abs(ToNumber(wsControl.Range("B10").Value2))
    dateTolerance = Abs(CLng(ToNumber(wsControl.Range("B11").Value2)))
    normalizeSpecial = ToBoolean(wsControl.Range("B12").value, True)
    ignoreInvoiceValue = ToBoolean(wsControl.Range("B13").value, True)
    allowDigitsOnly = ToBoolean(wsControl.Range("B14").value, False)
    ignoreVendorName = ToBoolean(wsControl.Range("B15").value, True)

    Set wsSAP = RequiredSheet(ThisWorkbook, "SAP Dump")
    Set wsGST = RequiredSheet(ThisWorkbook, "GSTR2B Dump")

    sourceDescription = "SAP Dump + GSTR2B Dump"

    gPassMode = False
    gBaseLabel = "GSTR-2B"
    GST_ApplyLayout wsGST
    fallbackGSTIN = UniqueGSTRRecipientGSTIN(wsGST)

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEvents = Application.EnableEvents

    On Error GoTo ReconciliationError

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Validating SAP Dump and GSTR2B Dump layouts..."

    ValidateLocalDumpLayouts wsSAP, wsGST

    ClearSAPAggregationAudit wsOutput
    TwoA_ClearPassBlocks wsOutput

    Set results = New Collection

    Application.StatusBar = _
        "Reconciling SAP Dump against GSTR2B Dump..."

    ProcessSAPGSTR _
        wsSAP, _
        wsGST, _
        results, _
        fallbackGSTIN, _
        valueTolerance, _
        dateTolerance, _
        normalizeSpecial, _
        ignoreInvoiceValue, _
        allowDigitsOnly, _
        ignoreVendorName

    Application.StatusBar = "Writing corrected reconciliation..."

    WriteResults wsOutput, results

    Set counts = CreateObject("Scripting.Dictionary")
    counts.CompareMode = vbTextCompare

    For Each resultItem In results
        IncrementCount counts, CStr(resultItem(3))
    Next resultItem

    UpdateRunSummary _
        wsControl, _
        sourceDescription, _
        results.Count, _
        counts

    'Calculation is currently manual, so explicitly refresh Control and Dashboard.
    Refresh_Dashboard_After_Run

    wsOutput.Activate

    messageText = _
        "Corrected GST reconciliation completed." & vbCrLf & vbCrLf & _
        "Output records: " & Format$(results.Count, "#,##0") & vbCrLf & _
        "Clean / acceptable: " & _
        Format$(CountStatus(counts, "CLEAN MATCH") + _
        CountStatus(counts, "ACCEPTABLE FORCED MATCH") + _
        CountStatus(counts, "MATCHED AFTER AGGREGATION"), "#,##0") & vbCrLf & _
        "Normalized / rounding: " & _
        Format$(CountStatus(counts, _
                "ACCEPT - NORMALIZED / ROUNDING"), "#,##0") & vbCrLf & _
        "Pending review: " & _
        Format$(CountStatus(counts, "REVIEW - MISMATCH"), "#,##0") & vbCrLf & _
        "High-risk forced matches: " & _
        Format$(CountStatus(counts, _
                "HIGH-RISK FORCED MATCH"), "#,##0")

    messageStyle = vbInformation

CleanExit:

    On Error Resume Next

    Application.Calculation = oldCalculation
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    Application.StatusBar = False

    On Error GoTo 0

    If Len(messageText) > 0 Then
        MsgBox messageText, messageStyle, _
               "TCS iON GST Reconciliation"
    End If

    Exit Sub

ReconciliationError:

    messageText = _
        "Reconciliation stopped:" & vbCrLf & Err.Description

    messageStyle = vbCritical

    Resume CleanExit

End Sub

Private Sub ProcessActionPending( _
    ByVal ws As Worksheet, _
    ByVal results As Collection, _
    ByVal valueTolerance As Double, _
    ByVal dateTolerance As Long, _
    ByVal normalizeSpecial As Boolean, _
    ByVal ignoreInvoiceValue As Boolean, _
    ByVal allowDigitsOnly As Boolean, _
    ByVal ignoreVendorName As Boolean)

    Dim lastRow As Long
    Dim rowNumber As Long

    Dim booksRecord As Variant
    Dim gstnRecord As Variant

    Dim correctedStatus As String
    Dim mismatchBasis As String
    Dim recommendedAction As String
    Dim notes As String
    Dim originalCategory As String
    Dim claimType As String
    Dim tcsMismatch As String

    lastRow = LastUsedRow(ws)

    For rowNumber = 3 To lastRow

        If Not IsBlankRow(ws, rowNumber, 1, 92) Then

            booksRecord = PendingRecord(ws, rowNumber, True)
            gstnRecord = PendingRecord(ws, rowNumber, False)

            EvaluatePair booksRecord, gstnRecord, _
                valueTolerance, dateTolerance, normalizeSpecial, _
                ignoreInvoiceValue, allowDigitsOnly, _
                ignoreVendorName, correctedStatus, _
                mismatchBasis, recommendedAction, notes

            originalCategory = SafeText(ws.Cells(rowNumber, 6).Value2)
            claimType = SafeText(ws.Cells(rowNumber, 3).Value2)
            tcsMismatch = SafeText(ws.Cells(rowNumber, 50).Value2)

            If Len(tcsMismatch) > 0 Then
                notes = AddText(notes, _
                    "TCS Values Mismatched: " & tcsMismatch)
            End If

            results.Add BuildOutputRow( _
                "Action Pending Records", _
                "Row " & rowNumber, _
                originalCategory, _
                correctedStatus, _
                recommendedAction, _
                claimType, _
                mismatchBasis, _
                notes, _
                booksRecord, _
                gstnRecord)

        End If

    Next rowNumber

End Sub

Private Sub ProcessActionTaken( _
    ByVal ws As Worksheet, _
    ByVal results As Collection, _
    ByVal valueTolerance As Double, _
    ByVal dateTolerance As Long, _
    ByVal normalizeSpecial As Boolean, _
    ByVal ignoreInvoiceValue As Boolean, _
    ByVal allowDigitsOnly As Boolean, _
    ByVal ignoreVendorName As Boolean)

    Dim groups As Object
    Dim groupRows As Collection

    Dim lastRow As Long
    Dim rowNumber As Long
    Dim currentRow As Variant
    Dim groupID As Variant

    Dim erpRow As Long
    Dim getRow As Long

    Dim booksRecord As Variant
    Dim gstnRecord As Variant

    Dim correctedStatus As String
    Dim mismatchBasis As String
    Dim recommendedAction As String
    Dim notes As String
    Dim claimType As String
    Dim sourceRows As String
    Dim rowType As String

    Set groups = CreateObject("Scripting.Dictionary")
    groups.CompareMode = vbTextCompare

    lastRow = LastUsedRow(ws)

    For rowNumber = 2 To lastRow

        If Not IsBlankRow(ws, rowNumber, 1, 65) Then

            groupID = SafeText(ws.Cells(rowNumber, 6).Value2)

            If Len(CStr(groupID)) = 0 Then
                groupID = "ROW_" & rowNumber
            End If

            If Not groups.Exists(CStr(groupID)) Then
                Set groupRows = New Collection
                groups.Add CStr(groupID), groupRows
            End If

            Set groupRows = groups(CStr(groupID))
            groupRows.Add rowNumber

        End If

    Next rowNumber

    For Each groupID In groups.keys

        Set groupRows = groups(CStr(groupID))

        erpRow = 0
        getRow = 0
        sourceRows = vbNullString

        For Each currentRow In groupRows

            sourceRows = AddText(sourceRows, CStr(currentRow))
            rowType = UCase$(SafeText( _
                ws.Cells(CLng(currentRow), 8).Value2))

            Select Case rowType
                Case "ERP"
                    If erpRow = 0 Then erpRow = CLng(currentRow)

                Case "GET", "GSTN"
                    If getRow = 0 Then getRow = CLng(currentRow)
            End Select

        Next currentRow

        If erpRow > 0 Then
            booksRecord = TakenRecord(ws, erpRow)
        Else
            booksRecord = EmptyRecord()
        End If

        If getRow > 0 Then
            gstnRecord = TakenRecord(ws, getRow)
        Else
            gstnRecord = EmptyRecord()
        End If

        If groupRows.Count <> 2 Or erpRow = 0 Or getRow = 0 Then

            correctedStatus = "DATA ERROR"

            mismatchBasis = _
                "Generated ID does not contain exactly one ERP " & _
                "and one GET record."

            recommendedAction = _
                "Correct the TCS iON grouping before relying " & _
                "on this forced match."

            notes = "Source rows: " & sourceRows
            claimType = vbNullString

        Else

            EvaluatePair booksRecord, gstnRecord, _
                valueTolerance, dateTolerance, normalizeSpecial, _
                ignoreInvoiceValue, allowDigitsOnly, _
                ignoreVendorName, correctedStatus, _
                mismatchBasis, recommendedAction, notes

            If correctedStatus = "CLEAN MATCH" Or _
               correctedStatus = _
                    "ACCEPT - NORMALIZED / ROUNDING" Then

                correctedStatus = "ACCEPTABLE FORCED MATCH"

                recommendedAction = _
                    "Retain supporting evidence. No correction is " & _
                    "required if the ITC treatment is valid."

            ElseIf correctedStatus <> "DATA ERROR" Then

                correctedStatus = "HIGH-RISK FORCED MATCH"

                recommendedAction = _
                    "Review the historical forced match and ITC " & _
                    "claim with supporting documents."

            End If

            claimType = SafeText(ws.Cells(erpRow, 3).Value2)

            notes = AddText(notes, _
                "ERP row " & erpRow & "; GET row " & getRow)

        End If

        results.Add BuildOutputRow( _
            "Action Taken Records", _
            CStr(groupID), _
            "Forced Match", _
            correctedStatus, _
            recommendedAction, _
            claimType, _
            mismatchBasis, _
            notes, _
            booksRecord, _
            gstnRecord)

    Next groupID

End Sub

Private Sub ProcessMissingRecords( _
    ByVal wsMissing As Worksheet, _
    ByRef results As Collection)

    Dim wsControl As Worksheet
    Dim wsOutput As Worksheet

    Dim erpData As Object
    Dim getData As Object
    Dim allKeys As Object

    Dim colType As Long
    Dim colSection As Long
    Dim colSelfGSTIN As Long
    Dim colSupplierGSTIN As Long
    Dim colVendor As Long
    Dim colInvoiceNo As Long
    Dim colInvoiceDate As Long
    Dim colNoteNo As Long
    Dim colNoteDate As Long
    Dim colReturnPeriod As Long
    Dim colPOS As Long
    Dim colInvoiceValue As Long
    Dim colTaxable As Long
    Dim colIGST As Long
    Dim colCGST As Long
    Dim colSGST As Long
    Dim colCESS As Long
    Dim colClaimType As Long

    Dim lastRow As Long
    Dim sourceRow As Long

    Dim amountTolerance As Double
    Dim ignoreSpecialCharacters As Boolean
    Dim ignoreInvoiceDifference As Boolean
    Dim ignoreVendorDifference As Boolean

    Dim sourceType As String
    Dim section As String
    Dim selfGSTIN As String
    Dim supplierGSTIN As String
    Dim vendorName As String
    Dim placeOfSupply As String
    Dim documentNumber As String
    Dim normalizedDocument As String
    Dim returnPeriod As String
    Dim claimType As String

    Dim documentDate As Variant
    Dim documentDateKey As String
    Dim validDate As Boolean
    Dim isCreditNote As Boolean

    Dim invoiceValue As Double
    Dim taxableValue As Double
    Dim igstValue As Double
    Dim cgstValue As Double
    Dim sgstValue As Double
    Dim cessValue As Double

    Dim aggregationKey As String
    Dim validationErrors As String
    Dim targetDictionary As Object
    Dim errorOutput As Variant

    On Error GoTo ErrorHandler

    Set wsControl = ThisWorkbook.Worksheets("Control")
    Set wsOutput = ThisWorkbook.Worksheets("Reconciliation")

    If Not Agg_ToBoolean(wsControl.Range("B16").value) Then
        Err.Raise vbObjectError + 710, _
                  "ProcessMissingRecords", _
                  "Set Control!B16 to TRUE to enable Missing Records aggregation."
    End If

    amountTolerance = Abs(Agg_ToNumber(wsControl.Range("B10").value))
    ignoreSpecialCharacters = Agg_ToBoolean(wsControl.Range("B12").value)
    ignoreInvoiceDifference = Agg_ToBoolean(wsControl.Range("B13").value)
    ignoreVendorDifference = Agg_ToBoolean(wsControl.Range("B15").value)

    Set erpData = CreateObject("Scripting.Dictionary")
    Set getData = CreateObject("Scripting.Dictionary")
    Set allKeys = CreateObject("Scripting.Dictionary")

    erpData.CompareMode = vbTextCompare
    getData.CompareMode = vbTextCompare
    allKeys.CompareMode = vbTextCompare

    '-------------------------------------------------------
    ' Locate source columns from the TCS iON header row
    '-------------------------------------------------------

    colType = Agg_HeaderColumn(wsMissing, 1, _
        Array("Type", "Record Type", "Source Type"))

    colSection = Agg_HeaderColumn(wsMissing, 1, _
        Array("Section", "Document Section"))

    colSelfGSTIN = Agg_HeaderColumn(wsMissing, 1, _
        Array("Self GSTIN", "Recipient GSTIN", "My GSTIN"))

    colSupplierGSTIN = Agg_HeaderColumn(wsMissing, 1, _
        Array("Counter Party GSTIN", _
              "Counterparty GSTIN", _
              "Counter Party GSTIN/UIN", _
              "Supplier GSTIN", _
              "Vendor GSTIN"))

    colVendor = Agg_HeaderColumn(wsMissing, 1, _
        Array("Vendor Name", _
              "Supplier Name", _
              "Trade/Legal Name", _
              "Trade Name", _
              "Legal Name"))

    colInvoiceNo = Agg_HeaderColumn(wsMissing, 1, _
        Array("Invoice Number", _
              "Invoice No", _
              "Invoice No.", _
              "Document Number"))

    colInvoiceDate = Agg_HeaderColumn(wsMissing, 1, _
        Array("Invoice Date", _
              "Document Date"))

    colNoteNo = Agg_HeaderColumn(wsMissing, 1, _
        Array("Credit/Debit Note Number", _
              "Credit/Debit Note No", _
              "Credit Note Number", _
              "Debit Note Number", _
              "Note Number"))

    colNoteDate = Agg_HeaderColumn(wsMissing, 1, _
        Array("Credit/Debit Note Date", _
              "Credit Note Date", _
              "Debit Note Date", _
              "Note Date"))

    colReturnPeriod = Agg_HeaderColumn(wsMissing, 1, _
        Array("Return Period", _
              "Tax Period", _
              "GSTR-2B Period", _
              "GSTR2B Period", _
              "2B Return Period"))

    colPOS = Agg_HeaderColumn(wsMissing, 1, _
        Array("Place of Supply", "POS"))

    colInvoiceValue = Agg_HeaderColumn(wsMissing, 1, _
        Array("Invoice Value", _
              "Document Value", _
              "Total Invoice Value"))

    colTaxable = Agg_HeaderColumn(wsMissing, 1, _
        Array("Taxable Value", _
              "Taxable Amount"))

    colIGST = Agg_HeaderColumn(wsMissing, 1, _
        Array("IGST Amount", _
              "IGST", _
              "Integrated Tax Amount"))

    colCGST = Agg_HeaderColumn(wsMissing, 1, _
        Array("CGST Amount", _
              "CGST", _
              "Central Tax Amount"))

    colSGST = Agg_HeaderColumn(wsMissing, 1, _
        Array("SGST Amount", _
              "SGST", _
              "State/UT Tax Amount", _
              "State Tax Amount"))

    colCESS = Agg_HeaderColumn(wsMissing, 1, _
        Array("CESS Amount", _
              "Cess Amount", _
              "CESS", _
              "Cess"))

    colClaimType = Agg_HeaderColumn(wsMissing, 1, _
        Array("Original Claim Type", _
              "Claim Type"))

    If colType = 0 Then
        Err.Raise vbObjectError + 711, , _
                  "The Type column was not found in Missing Records."
    End If

    If colSection = 0 Then
        Err.Raise vbObjectError + 712, , _
                  "The Section column was not found in Missing Records."
    End If

    If colSelfGSTIN = 0 Then
        Err.Raise vbObjectError + 713, , _
                  "The Self GSTIN column was not found in Missing Records."
    End If

    If colSupplierGSTIN = 0 Then
        Err.Raise vbObjectError + 714, , _
                  "The Counter Party GSTIN column was not found."
    End If

    If colReturnPeriod = 0 Then
        Err.Raise vbObjectError + 715, , _
                  "The Return Period column was not found."
    End If

    If colTaxable = 0 Then
        Err.Raise vbObjectError + 716, , _
                  "The Taxable Value column was not found."
    End If

    If colInvoiceNo = 0 And colNoteNo = 0 Then
        Err.Raise vbObjectError + 717, , _
                  "Invoice Number or Credit/Debit Note Number was not found."
    End If

    If colInvoiceDate = 0 And colNoteDate = 0 Then
        Err.Raise vbObjectError + 718, , _
                  "Invoice Date or Credit/Debit Note Date was not found."
    End If

    lastRow = Agg_LastUsedRow(wsMissing)

    '-------------------------------------------------------
    ' Aggregate ERP and GET records separately
    '-------------------------------------------------------

    For sourceRow = 2 To lastRow

        If Agg_SourceRowIsBlank( _
            wsMissing, sourceRow, colType, colSection, _
            colSupplierGSTIN, colInvoiceNo, colNoteNo) Then

            GoTo ContinueSourceLoop
        End If

        sourceType = UCase$(Agg_CleanText( _
            Agg_CellValue(wsMissing, sourceRow, colType)))

        If InStr(1, sourceType, "ERP", vbTextCompare) > 0 Then
            sourceType = "ERP"
            Set targetDictionary = erpData

        ElseIf InStr(1, sourceType, "GET", vbTextCompare) > 0 _
            Or InStr(1, sourceType, "GSTN", vbTextCompare) > 0 Then

            sourceType = "GET"
            Set targetDictionary = getData

        Else
            errorOutput = Agg_BuildSourceErrorRow( _
                sourceRow, _
                "Invalid or missing Type. Expected ERP or GET.")

            results.Add errorOutput
            GoTo ContinueSourceLoop
        End If

        section = UCase$(Agg_CleanText( _
            Agg_CellValue(wsMissing, sourceRow, colSection)))

        selfGSTIN = Agg_NormalizeGSTIN( _
            Agg_CellValue(wsMissing, sourceRow, colSelfGSTIN))

        supplierGSTIN = Agg_NormalizeGSTIN( _
            Agg_CellValue(wsMissing, sourceRow, colSupplierGSTIN))

        vendorName = Agg_CleanText( _
            Agg_CellValue(wsMissing, sourceRow, colVendor))

        placeOfSupply = Agg_CleanText( _
            Agg_CellValue(wsMissing, sourceRow, colPOS))

        returnPeriod = Agg_NormalizeReturnPeriod( _
            Agg_CellValue(wsMissing, sourceRow, colReturnPeriod))

        claimType = Agg_CleanText( _
            Agg_CellValue(wsMissing, sourceRow, colClaimType))

        isCreditNote = _
            Left$(Agg_CanonicalText(section), 3) = "CDN" _
            Or InStr(1, section, "CREDIT", vbTextCompare) > 0 _
            Or InStr(1, section, "DEBIT", vbTextCompare) > 0

        If isCreditNote Then
            documentNumber = Agg_CleanText( _
                Agg_CellValue(wsMissing, sourceRow, colNoteNo))

            If Len(documentNumber) = 0 Then
                documentNumber = Agg_CleanText( _
                    Agg_CellValue(wsMissing, sourceRow, colInvoiceNo))
            End If

            documentDateKey = Agg_DateKey( _
                Agg_CellValue(wsMissing, sourceRow, colNoteDate), _
                documentDate, validDate)

            If Not validDate And colInvoiceDate > 0 Then
                documentDateKey = Agg_DateKey( _
                    Agg_CellValue(wsMissing, sourceRow, colInvoiceDate), _
                    documentDate, validDate)
            End If

        Else
            documentNumber = Agg_CleanText( _
                Agg_CellValue(wsMissing, sourceRow, colInvoiceNo))

            If Len(documentNumber) = 0 Then
                documentNumber = Agg_CleanText( _
                    Agg_CellValue(wsMissing, sourceRow, colNoteNo))
            End If

            documentDateKey = Agg_DateKey( _
                Agg_CellValue(wsMissing, sourceRow, colInvoiceDate), _
                documentDate, validDate)

            If Not validDate And colNoteDate > 0 Then
                documentDateKey = Agg_DateKey( _
                    Agg_CellValue(wsMissing, sourceRow, colNoteDate), _
                    documentDate, validDate)
            End If
        End If

        normalizedDocument = Agg_NormalizeDocument( _
            documentNumber, ignoreSpecialCharacters)

        invoiceValue = Agg_ToNumber( _
            Agg_CellValue(wsMissing, sourceRow, colInvoiceValue))

        taxableValue = Agg_ToNumber( _
            Agg_CellValue(wsMissing, sourceRow, colTaxable))

        igstValue = Agg_ToNumber( _
            Agg_CellValue(wsMissing, sourceRow, colIGST))

        cgstValue = Agg_ToNumber( _
            Agg_CellValue(wsMissing, sourceRow, colCGST))

        sgstValue = Agg_ToNumber( _
            Agg_CellValue(wsMissing, sourceRow, colSGST))

        cessValue = Agg_ToNumber( _
            Agg_CellValue(wsMissing, sourceRow, colCESS))

        validationErrors = vbNullString

        If Len(selfGSTIN) = 0 Then
            validationErrors = Agg_AddIssue( _
                validationErrors, "Missing Self GSTIN")
        End If

        If Len(section) = 0 Then
            validationErrors = Agg_AddIssue( _
                validationErrors, "Missing Section")
        End If

        If Len(supplierGSTIN) = 0 Then
            validationErrors = Agg_AddIssue( _
                validationErrors, "Missing Supplier GSTIN")
        End If

        If Len(normalizedDocument) = 0 Then
            validationErrors = Agg_AddIssue( _
                validationErrors, "Missing Document Number")
        End If

        If Not validDate Then
            validationErrors = Agg_AddIssue( _
                validationErrors, "Invalid Document Date")
        End If

        If Len(returnPeriod) = 0 Then
            validationErrors = Agg_AddIssue( _
                validationErrors, "Missing Return Period")
        End If

        If Len(placeOfSupply) = 0 Then
            validationErrors = Agg_AddIssue( _
                validationErrors, "Missing Place of Supply")
        End If

        'NOTE: Row grouping is intentionally disabled - each source
        'row must appear as its own output row and must never be
        'combined or summed with another row. Appending the source
        'row number makes every key unique.
        aggregationKey = _
            selfGSTIN & Chr$(30) & _
            Agg_CanonicalText(section) & Chr$(30) & _
            supplierGSTIN & Chr$(30) & _
            normalizedDocument & Chr$(30) & _
            documentDateKey & Chr$(30) & _
            returnPeriod & Chr$(30) & _
            CStr(sourceRow)

        Agg_AddAggregateLine targetDictionary, aggregationKey, _
            selfGSTIN, section, supplierGSTIN, _
            normalizedDocument, documentNumber, documentDate, _
            returnPeriod, vendorName, placeOfSupply, _
            sourceRow, invoiceValue, taxableValue, _
            igstValue, cgstValue, sgstValue, _
            cessValue, claimType, validationErrors

ContinueSourceLoop:
    Next sourceRow

    '-------------------------------------------------------
    ' Create combined list of ERP and GET keys
    '-------------------------------------------------------

    Dim dictionaryKey As Variant

    For Each dictionaryKey In erpData.keys
        allKeys(CStr(dictionaryKey)) = True
    Next dictionaryKey

    For Each dictionaryKey In getData.keys
        allKeys(CStr(dictionaryKey)) = True
    Next dictionaryKey

    wsOutput.Range("AL2:BI50000").ClearContents

    If allKeys.Count = 0 Then Exit Sub

    Dim auditOutput() As Variant
    Dim auditRow As Long
    Dim hasERP As Boolean
    Dim hasGET As Boolean

    Dim erpRecord As Variant
    Dim getRecord As Variant
    Dim commonRecord As Variant
    Dim outputRow As Variant

    Dim correctedStatus As String
    Dim remarks As String
    Dim displayKey As String
    Dim vendorDisplay As String

    Dim invoiceDifference As Double
    Dim taxableDifference As Double
    Dim igstDifference As Double
    Dim cgstDifference As Double
    Dim sgstDifference As Double
    Dim cessDifference As Double

    ReDim auditOutput(1 To allKeys.Count, 1 To 24)

    auditRow = 0

    For Each dictionaryKey In allKeys.keys

        auditRow = auditRow + 1

        hasERP = erpData.Exists(CStr(dictionaryKey))
        hasGET = getData.Exists(CStr(dictionaryKey))

        If hasERP Then erpRecord = erpData(CStr(dictionaryKey))
        If hasGET Then getRecord = getData(CStr(dictionaryKey))

        correctedStatus = Agg_ClassifyAggregate( _
            hasERP, hasGET, erpRecord, getRecord, _
            amountTolerance, _
            ignoreInvoiceDifference, _
            ignoreVendorDifference, _
            remarks)

        invoiceDifference = _
            Agg_NumberFromRecord(erpRecord, hasERP, AG_INVOICE_VALUE) - _
            Agg_NumberFromRecord(getRecord, hasGET, AG_INVOICE_VALUE)

        taxableDifference = _
            Agg_NumberFromRecord(erpRecord, hasERP, AG_TAXABLE) - _
            Agg_NumberFromRecord(getRecord, hasGET, AG_TAXABLE)

        igstDifference = _
            Agg_NumberFromRecord(erpRecord, hasERP, AG_IGST) - _
            Agg_NumberFromRecord(getRecord, hasGET, AG_IGST)

        cgstDifference = _
            Agg_NumberFromRecord(erpRecord, hasERP, AG_CGST) - _
            Agg_NumberFromRecord(getRecord, hasGET, AG_CGST)

        sgstDifference = _
            Agg_NumberFromRecord(erpRecord, hasERP, AG_SGST) - _
            Agg_NumberFromRecord(getRecord, hasGET, AG_SGST)

        cessDifference = _
            Agg_NumberFromRecord(erpRecord, hasERP, AG_CESS) - _
            Agg_NumberFromRecord(getRecord, hasGET, AG_CESS)

        If hasERP Then
            commonRecord = erpRecord
        Else
            commonRecord = getRecord
        End If

        displayKey = Agg_DisplayKey(commonRecord)

        vendorDisplay = Agg_TextFromRecord( _
            erpRecord, hasERP, AG_VENDOR)

        If hasERP And hasGET Then
            vendorDisplay = MK_AuditVendor( _
                CStr(erpRecord(AG_VENDOR)), CStr(getRecord(AG_VENDOR)), _
                CStr(erpRecord(AG_SUPPLIER)), CStr(getRecord(AG_SUPPLIER)), _
                "ERP", "GET")

        ElseIf hasGET Then
            vendorDisplay = CStr(getRecord(AG_VENDOR))
        End If

        'AL:BI aggregation audit output
        auditOutput(auditRow, 1) = correctedStatus
        auditOutput(auditRow, 2) = commonRecord(AG_SELF)
        auditOutput(auditRow, 3) = commonRecord(AG_SECTION)
        auditOutput(auditRow, 4) = commonRecord(AG_SUPPLIER)
        auditOutput(auditRow, 5) = commonRecord(AG_DOC_NORM)
        auditOutput(auditRow, 6) = commonRecord(AG_DOC_DATE)
        auditOutput(auditRow, 7) = commonRecord(AG_PERIOD)
        auditOutput(auditRow, 8) = vendorDisplay

        auditOutput(auditRow, 9) = _
            Agg_NumberFromRecord(erpRecord, hasERP, AG_ROW_COUNT)

        auditOutput(auditRow, 10) = _
            Agg_NumberFromRecord(getRecord, hasGET, AG_ROW_COUNT)

        auditOutput(auditRow, 11) = _
            Agg_TextFromRecord(erpRecord, hasERP, AG_SOURCE_ROWS)

        auditOutput(auditRow, 12) = _
            Agg_TextFromRecord(getRecord, hasGET, AG_SOURCE_ROWS)

        auditOutput(auditRow, 13) = _
            Agg_NumberFromRecord(erpRecord, hasERP, AG_INVOICE_VALUE)

        auditOutput(auditRow, 14) = _
            Agg_NumberFromRecord(getRecord, hasGET, AG_INVOICE_VALUE)

        auditOutput(auditRow, 15) = invoiceDifference

        auditOutput(auditRow, 16) = _
            Agg_NumberFromRecord(erpRecord, hasERP, AG_TAXABLE)

        auditOutput(auditRow, 17) = _
            Agg_NumberFromRecord(getRecord, hasGET, AG_TAXABLE)

        auditOutput(auditRow, 18) = taxableDifference
        auditOutput(auditRow, 19) = igstDifference
        auditOutput(auditRow, 20) = cgstDifference
        auditOutput(auditRow, 21) = sgstDifference
        auditOutput(auditRow, 22) = cessDifference
        auditOutput(auditRow, 23) = displayKey
        auditOutput(auditRow, 24) = remarks

        outputRow = Agg_BuildAggregateOutputRow( _
            correctedStatus, _
            remarks, _
            displayKey, _
            hasERP, _
            hasGET, _
            erpRecord, _
            getRecord)

        results.Add outputRow
    Next dictionaryKey

    wsOutput.Range("AL2").Resize( _
    allKeys.Count, 24).value = auditOutput

    Exit Sub

ErrorHandler:
    Err.Raise Err.Number, _
              "ProcessMissingRecords", _
              Err.Description
End Sub

Private Sub EvaluatePair( _
    ByVal booksRecord As Variant, _
    ByVal gstnRecord As Variant, _
    ByVal valueTolerance As Double, _
    ByVal dateTolerance As Long, _
    ByVal normalizeSpecial As Boolean, _
    ByVal ignoreInvoiceValue As Boolean, _
    ByVal allowDigitsOnly As Boolean, _
    ByVal ignoreVendorName As Boolean, _
    ByRef correctedStatus As String, _
    ByRef mismatchBasis As String, _
    ByRef recommendedAction As String, _
    ByRef notes As String)

    Dim criticalIssues As String
    Dim acceptableAdjustments As String
    Dim documentResult As String
    Dim dateDifference As Long

    criticalIssues = vbNullString
    acceptableAdjustments = vbNullString
    notes = vbNullString

    If Len(CStr(booksRecord(R_ISSUE))) > 0 Then
        criticalIssues = AddText(criticalIssues, _
            "BOA data: " & CStr(booksRecord(R_ISSUE)))
    End If

    If Len(CStr(gstnRecord(R_ISSUE))) > 0 Then
        criticalIssues = AddText(criticalIssues, _
            "GSTN data: " & CStr(gstnRecord(R_ISSUE)))
    End If

    If NormalizeGSTIN(CStr(booksRecord(R_SELF_GSTIN))) <> _
       NormalizeGSTIN(CStr(gstnRecord(R_SELF_GSTIN))) Then

        criticalIssues = AddText(criticalIssues, "Self GSTIN")

    End If

    If NormalizeGSTIN(CStr(booksRecord(R_SUPPLIER_GSTIN))) <> _
       NormalizeGSTIN(CStr(gstnRecord(R_SUPPLIER_GSTIN))) Then

        criticalIssues = AddText(criticalIssues, "Supplier GSTIN")

    End If

    If NormalizeText(CStr(booksRecord(R_SECTION))) <> _
       NormalizeText(CStr(gstnRecord(R_SECTION))) Then

        criticalIssues = AddText(criticalIssues, "Section")

    End If

    documentResult = CompareDocumentNumbers( _
        CStr(booksRecord(R_DOC_NO)), _
        CStr(gstnRecord(R_DOC_NO)), _
        normalizeSpecial, _
        allowDigitsOnly)

    Select Case documentResult

        Case "SPECIAL"

            acceptableAdjustments = AddText( _
                acceptableAdjustments, _
                "Document number matched after removing " & _
                "special characters")

        Case "DIGITS"

            acceptableAdjustments = AddText( _
                acceptableAdjustments, _
                "Document number matched using digits only")

        Case "DIGITS_REVIEW"

            criticalIssues = AddText( _
                criticalIssues, _
                "Document number requires digits-only matching")

        Case "DIFFERENT"

            criticalIssues = AddText( _
                criticalIssues, _
                "Document number")

    End Select

    If CDbl(booksRecord(R_DOC_DATE)) > 0 And _
       CDbl(gstnRecord(R_DOC_DATE)) > 0 Then

        dateDifference = Abs( _
            CLng(booksRecord(R_DOC_DATE)) - _
            CLng(gstnRecord(R_DOC_DATE)))

        If dateDifference > dateTolerance Then

            criticalIssues = AddText( _
                criticalIssues, _
                "Document date difference " & _
                dateDifference & " day(s)")

        ElseIf dateDifference > 0 Then

            acceptableAdjustments = AddText( _
                acceptableAdjustments, _
                "Document date within configured tolerance")

        End If

    End If

    If NormalizeText(CStr(booksRecord(R_POS))) <> _
       NormalizeText(CStr(gstnRecord(R_POS))) Then

        criticalIssues = AddText( _
            criticalIssues, _
            "Place of supply")

    End If

    CompareAmount "Taxable value", _
        CDbl(booksRecord(R_TAXABLE)), _
        CDbl(gstnRecord(R_TAXABLE)), _
        valueTolerance, criticalIssues, acceptableAdjustments

    CompareAmount "IGST", _
        CDbl(booksRecord(R_IGST)), _
        CDbl(gstnRecord(R_IGST)), _
        valueTolerance, criticalIssues, acceptableAdjustments

    CompareAmount "CGST", _
        CDbl(booksRecord(R_CGST)), _
        CDbl(gstnRecord(R_CGST)), _
        valueTolerance, criticalIssues, acceptableAdjustments

    CompareAmount "SGST", _
        CDbl(booksRecord(R_SGST)), _
        CDbl(gstnRecord(R_SGST)), _
        valueTolerance, criticalIssues, acceptableAdjustments

    CompareAmount "Cess", _
        CDbl(booksRecord(R_CESS)), _
        CDbl(gstnRecord(R_CESS)), _
        valueTolerance, criticalIssues, acceptableAdjustments

    If ignoreInvoiceValue Then

        If Abs(CDbl(booksRecord(R_INVOICE_VALUE)) - _
               CDbl(gstnRecord(R_INVOICE_VALUE))) > _
               valueTolerance Then

            notes = AddText(notes, _
                "Gross invoice value differs but is ignored " & _
                "under the current setting")

        End If

    Else

        CompareAmount "Invoice value", _
            CDbl(booksRecord(R_INVOICE_VALUE)), _
            CDbl(gstnRecord(R_INVOICE_VALUE)), _
            valueTolerance, criticalIssues, acceptableAdjustments

    End If

    If MK_VendorNamesDiffer( _
        CStr(booksRecord(R_VENDOR)), _
        CStr(gstnRecord(R_VENDOR))) Then

        If ignoreVendorName Then

            notes = AddText(notes, _
                "Vendor name differs but is treated as non-critical")

        Else

            criticalIssues = AddText( _
                criticalIssues, _
                "Vendor name")

        End If

    End If

    If Len(CStr(booksRecord(R_ISSUE))) > 0 Or _
       Len(CStr(gstnRecord(R_ISSUE))) > 0 Then

        correctedStatus = "DATA ERROR"
        mismatchBasis = criticalIssues

        recommendedAction = _
            "Correct the source data and rerun reconciliation."

    ElseIf Len(criticalIssues) > 0 Then

        correctedStatus = "REVIEW - MISMATCH"
        mismatchBasis = criticalIssues

        If Len(acceptableAdjustments) > 0 Then
            mismatchBasis = mismatchBasis & _
                "; non-critical: " & acceptableAdjustments
        End If

        recommendedAction = _
            "Hold and verify supporting documents before " & _
            "accepting the match or claiming ITC."

    ElseIf Len(acceptableAdjustments) > 0 Then

        correctedStatus = "ACCEPT - NORMALIZED / ROUNDING"
        mismatchBasis = acceptableAdjustments

        recommendedAction = _
            "Accept after documenting the normalization " & _
            "or rounding basis."

    Else

        correctedStatus = "CLEAN MATCH"

        mismatchBasis = _
            "All critical reconciliation fields agree."

        recommendedAction = _
            "Accept the match, subject to normal ITC " & _
            "eligibility checks."

    End If

End Sub

Private Function SAPSameInvoiceIdentity( _
    ByVal booksRecord As Variant, _
    ByVal gstnRecord As Variant, _
    ByVal dateTolerance As Long, _
    ByVal ignoreVendorName As Boolean) As Boolean

    Dim dateDifference As Long

    'Do not classify records containing source-data errors.
    If Len(CStr(booksRecord(R_ISSUE))) > 0 Or _
       Len(CStr(gstnRecord(R_ISSUE))) > 0 Then
        Exit Function
    End If

    If NormalizeGSTIN( _
        CStr(booksRecord(R_SELF_GSTIN))) <> _
       NormalizeGSTIN( _
        CStr(gstnRecord(R_SELF_GSTIN))) Then
        Exit Function
    End If

    If NormalizeGSTIN( _
        CStr(booksRecord(R_SUPPLIER_GSTIN))) <> _
       NormalizeGSTIN( _
        CStr(gstnRecord(R_SUPPLIER_GSTIN))) Then
        Exit Function
    End If

    If NormalizeText( _
        CStr(booksRecord(R_SECTION))) <> _
       NormalizeText( _
        CStr(gstnRecord(R_SECTION))) Then
        Exit Function
    End If

    'Use the same relaxed document-number logic as the SAP key.
    If MK_DocKey(CStr(booksRecord(R_DOC_NO))) <> _
       MK_DocKey(CStr(gstnRecord(R_DOC_NO))) Then
        Exit Function
    End If

    If CDbl(booksRecord(R_DOC_DATE)) <= 0 Or _
       CDbl(gstnRecord(R_DOC_DATE)) <= 0 Then
        Exit Function
    End If

    dateDifference = Abs( _
        CLng(booksRecord(R_DOC_DATE)) - _
        CLng(gstnRecord(R_DOC_DATE)))

    If dateDifference > dateTolerance Then
        Exit Function
    End If

    If NormalizeText(CStr(booksRecord(R_POS))) <> _
       NormalizeText(CStr(gstnRecord(R_POS))) Then
        Exit Function
    End If

    If Not ignoreVendorName Then

        If MK_VendorNamesDiffer( _
            CStr(booksRecord(R_VENDOR)), _
            CStr(gstnRecord(R_VENDOR))) Then
            Exit Function
        End If

    End If

    If Not SAPRcmCompatible( _
        LocalRecordText(booksRecord, LR_RCM), _
        LocalRecordText(gstnRecord, LR_RCM)) Then
        Exit Function
    End If

    SAPSameInvoiceIdentity = True

End Function

Private Function SAPHasInvoiceDifference( _
    ByVal booksRecord As Variant, _
    ByVal gstnRecord As Variant, _
    ByVal tolerance As Double) As Boolean

    Dim idx As Variant

    For Each idx In Array( _
        R_INVOICE_VALUE, R_TAXABLE, R_IGST, R_CGST, R_SGST, R_CESS)

        If Abs(CDbl(booksRecord(CLng(idx))) - _
               CDbl(gstnRecord(CLng(idx)))) > tolerance Then

            SAPHasInvoiceDifference = True
            Exit Function

        End If

    Next idx

End Function

Private Function SAPInvoiceDifferenceBasis( _
    ByVal booksRecord As Variant, _
    ByVal gstnRecord As Variant) As String

    Dim result As String
    Dim difference As Double
    Dim idx As Variant
    Dim labels As Variant
    Dim n As Long

    labels = Array( _
        "Invoice value", "Taxable value", "IGST", _
        "CGST", "SGST", "Cess")

    n = 0

    For Each idx In Array( _
        R_INVOICE_VALUE, R_TAXABLE, R_IGST, R_CGST, R_SGST, R_CESS)

        difference = _
            CDbl(booksRecord(CLng(idx))) - _
            CDbl(gstnRecord(CLng(idx)))

        If Abs(difference) > 0.000001 Then
            result = AddText( _
                result, _
                labels(n) & " difference " & _
                Format$(difference, "#,##0.00"))
        End If

        n = n + 1

    Next idx

    SAPInvoiceDifferenceBasis = result

End Function

Private Sub CompareAmount( _
    ByVal fieldName As String, _
    ByVal booksAmount As Double, _
    ByVal gstnAmount As Double, _
    ByVal tolerance As Double, _
    ByRef criticalIssues As String, _
    ByRef acceptableAdjustments As String)

    Dim difference As Double

    difference = booksAmount - gstnAmount

    If Abs(difference) > tolerance Then

        criticalIssues = AddText( _
            criticalIssues, _
            fieldName & " difference " & _
            Format$(difference, "#,##0.00"))

    ElseIf Abs(difference) > 0.0000001 Then

        acceptableAdjustments = AddText( _
            acceptableAdjustments, _
            fieldName & " rounding " & _
            Format$(difference, "#,##0.00"))

    End If

End Sub

Private Function SAPCoreAmountsWithinTolerance( _
    ByVal booksRecord As Variant, _
    ByVal gstnRecord As Variant, _
    ByVal tolerance As Double) As Boolean

    If Abs(CDbl(booksRecord(R_TAXABLE)) - _
           CDbl(gstnRecord(R_TAXABLE))) > tolerance Then Exit Function

    If Abs(CDbl(booksRecord(R_IGST)) - _
           CDbl(gstnRecord(R_IGST))) > tolerance Then Exit Function

    If Abs(CDbl(booksRecord(R_CGST)) - _
           CDbl(gstnRecord(R_CGST))) > tolerance Then Exit Function

    If Abs(CDbl(booksRecord(R_SGST)) - _
           CDbl(gstnRecord(R_SGST))) > tolerance Then Exit Function

    If Abs(CDbl(booksRecord(R_CESS)) - _
           CDbl(gstnRecord(R_CESS))) > tolerance Then Exit Function

    SAPCoreAmountsWithinTolerance = True

End Function

Private Function PendingRecord( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long, _
    ByVal isBooks As Boolean) As Variant

    Dim section As String

    Dim supplierColumn As Long
    Dim vendorColumn As Long
    Dim documentColumn As Long
    Dim dateColumn As Long
    Dim posColumn As Long
    Dim invoiceValueColumn As Long
    Dim taxableColumn As Long
    Dim igstColumn As Long
    Dim cgstColumn As Long
    Dim sgstColumn As Long
    Dim cessColumn As Long

    section = SafeText(ws.Cells(rowNumber, 7).Value2)

    If isBooks Then

        supplierColumn = 11
        vendorColumn = 13
        posColumn = 25
        invoiceValueColumn = 27
        taxableColumn = 29
        igstColumn = 32
        cgstColumn = 35
        sgstColumn = 38
        cessColumn = 41

        If IsCDNSection(section) Then
            documentColumn = 54
            dateColumn = 56
        Else
            documentColumn = 21
            dateColumn = 23
        End If

    Else

        supplierColumn = 12
        vendorColumn = 14
        posColumn = 26
        invoiceValueColumn = 28
        taxableColumn = 30
        igstColumn = 33
        cgstColumn = 36
        sgstColumn = 39
        cessColumn = 42

        If IsCDNSection(section) Then
            documentColumn = 55
            dateColumn = 57
        Else
            documentColumn = 22
            dateColumn = 24
        End If

    End If

    PendingRecord = MakeRecord( _
        section, _
        SafeText(ws.Cells(rowNumber, 8).Value2), _
        SafeText(ws.Cells(rowNumber, supplierColumn).Value2), _
        SafeText(ws.Cells(rowNumber, vendorColumn).Value2), _
        SafeText(ws.Cells(rowNumber, documentColumn).Value2), _
        ParseDateSafe(ws.Cells(rowNumber, dateColumn).value), _
        SafeText(ws.Cells(rowNumber, posColumn).Value2), _
        ToNumber(ws.Cells(rowNumber, invoiceValueColumn).Value2), _
        ToNumber(ws.Cells(rowNumber, taxableColumn).Value2), _
        ToNumber(ws.Cells(rowNumber, igstColumn).Value2), _
        ToNumber(ws.Cells(rowNumber, cgstColumn).Value2), _
        ToNumber(ws.Cells(rowNumber, sgstColumn).Value2), _
        ToNumber(ws.Cells(rowNumber, cessColumn).Value2), _
        rowNumber)

End Function

Private Function TakenRecord( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long) As Variant

    Dim section As String
    Dim documentColumn As Long
    Dim dateColumn As Long

    section = SafeText(ws.Cells(rowNumber, 9).Value2)

    If IsCDNSection(section) Then
        documentColumn = 33
        dateColumn = 34
    Else
        documentColumn = 11
        dateColumn = 20
    End If

    TakenRecord = MakeRecord( _
        section, _
        SafeText(ws.Cells(rowNumber, 10).Value2), _
        SafeText(ws.Cells(rowNumber, 13).Value2), _
        SafeText(ws.Cells(rowNumber, 14).Value2), _
        SafeText(ws.Cells(rowNumber, documentColumn).Value2), _
        ParseDateSafe(ws.Cells(rowNumber, dateColumn).value), _
        SafeText(ws.Cells(rowNumber, 21).Value2), _
        ToNumber(ws.Cells(rowNumber, 22).Value2), _
        ToNumber(ws.Cells(rowNumber, 23).Value2), _
        ToNumber(ws.Cells(rowNumber, 24).Value2), _
        ToNumber(ws.Cells(rowNumber, 25).Value2), _
        ToNumber(ws.Cells(rowNumber, 26).Value2), _
        ToNumber(ws.Cells(rowNumber, 27).Value2), _
        rowNumber)

End Function

Private Function MissingRecord( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long) As Variant

    Dim section As String
    Dim documentColumn As Long
    Dim dateColumn As Long

    section = SafeText(ws.Cells(rowNumber, 5).Value2)

    If IsCDNSection(section) Then
        documentColumn = 29
        dateColumn = 30
    Else
        documentColumn = 7
        dateColumn = 16
    End If

    MissingRecord = MakeRecord( _
        section, _
        SafeText(ws.Cells(rowNumber, 6).Value2), _
        SafeText(ws.Cells(rowNumber, 9).Value2), _
        SafeText(ws.Cells(rowNumber, 10).Value2), _
        SafeText(ws.Cells(rowNumber, documentColumn).Value2), _
        ParseDateSafe(ws.Cells(rowNumber, dateColumn).value), _
        SafeText(ws.Cells(rowNumber, 17).Value2), _
        ToNumber(ws.Cells(rowNumber, 18).Value2), _
        ToNumber(ws.Cells(rowNumber, 19).Value2), _
        ToNumber(ws.Cells(rowNumber, 20).Value2), _
        ToNumber(ws.Cells(rowNumber, 21).Value2), _
        ToNumber(ws.Cells(rowNumber, 22).Value2), _
        ToNumber(ws.Cells(rowNumber, 23).Value2), _
        rowNumber)

End Function

Private Function MakeRecord( _
    ByVal section As String, _
    ByVal selfGSTIN As String, _
    ByVal supplierGSTIN As String, _
    ByVal vendorName As String, _
    ByVal documentNumber As String, _
    ByVal documentDate As Double, _
    ByVal placeOfSupply As String, _
    ByVal invoiceValue As Double, _
    ByVal taxableValue As Double, _
    ByVal igstAmount As Double, _
    ByVal cgstAmount As Double, _
    ByVal sgstAmount As Double, _
    ByVal cessAmount As Double, _
    ByVal sourceRow As Long) As Variant

    Dim issueText As String

    If Not IsValidGSTIN(supplierGSTIN) Then
        issueText = AddText(issueText, _
            "Supplier GSTIN is blank or invalid")
    End If

    If Len(Trim$(documentNumber)) = 0 Then
        issueText = AddText(issueText, _
            "Document number is blank")
    End If

    If documentDate = 0 Then
        issueText = AddText(issueText, _
            "Document date is blank or invalid")
    End If

    MakeRecord = Array( _
        section, selfGSTIN, supplierGSTIN, vendorName, _
        documentNumber, documentDate, placeOfSupply, _
        invoiceValue, taxableValue, igstAmount, cgstAmount, _
        sgstAmount, cessAmount, issueText, sourceRow)

End Function

Private Function EmptyRecord() As Variant

    EmptyRecord = Array( _
        vbNullString, vbNullString, vbNullString, _
        vbNullString, vbNullString, 0#, vbNullString, _
        0#, 0#, 0#, 0#, 0#, 0#, vbNullString, 0&)

End Function

Private Function BuildOutputRow( _
    ByVal sourceName As String, _
    ByVal sourceReference As String, _
    ByVal originalCategory As String, _
    ByVal correctedStatus As String, _
    ByVal recommendedAction As String, _
    ByVal claimType As String, _
    ByVal mismatchBasis As String, _
    ByVal notes As String, _
    ByVal booksRecord As Variant, _
    ByVal gstnRecord As Variant) As Variant

    Dim outputRow(0 To 35) As Variant

    outputRow(0) = sourceName
    outputRow(1) = sourceReference
    outputRow(2) = originalCategory
    outputRow(3) = correctedStatus
    outputRow(4) = recommendedAction

    If Len(CStr(booksRecord(R_SECTION))) > 0 Then
        outputRow(5) = booksRecord(R_SECTION)
        outputRow(6) = booksRecord(R_SELF_GSTIN)
    Else
        outputRow(5) = gstnRecord(R_SECTION)
        outputRow(6) = gstnRecord(R_SELF_GSTIN)
    End If

    outputRow(7) = booksRecord(R_SUPPLIER_GSTIN)
    outputRow(8) = gstnRecord(R_SUPPLIER_GSTIN)
    outputRow(9) = booksRecord(R_VENDOR)
    outputRow(10) = gstnRecord(R_VENDOR)
    outputRow(11) = booksRecord(R_DOC_NO)
    outputRow(12) = gstnRecord(R_DOC_NO)

    If CDbl(booksRecord(R_DOC_DATE)) > 0 Then
        outputRow(13) = CDate(booksRecord(R_DOC_DATE))
    End If

    If CDbl(gstnRecord(R_DOC_DATE)) > 0 Then
        outputRow(14) = CDate(gstnRecord(R_DOC_DATE))
    End If

    'Taxable value
    outputRow(15) = CDbl(booksRecord(R_TAXABLE))
    outputRow(16) = CDbl(gstnRecord(R_TAXABLE))
    outputRow(17) = _
        CDbl(booksRecord(R_TAXABLE)) - _
        CDbl(gstnRecord(R_TAXABLE))

    'IGST
    outputRow(18) = CDbl(booksRecord(R_IGST))
    outputRow(19) = CDbl(gstnRecord(R_IGST))
    outputRow(20) = _
        CDbl(booksRecord(R_IGST)) - _
        CDbl(gstnRecord(R_IGST))

    'CGST
    outputRow(21) = CDbl(booksRecord(R_CGST))
    outputRow(22) = CDbl(gstnRecord(R_CGST))
    outputRow(23) = _
        CDbl(booksRecord(R_CGST)) - _
        CDbl(gstnRecord(R_CGST))

    'SGST
    outputRow(24) = CDbl(booksRecord(R_SGST))
    outputRow(25) = CDbl(gstnRecord(R_SGST))
    outputRow(26) = _
        CDbl(booksRecord(R_SGST)) - _
        CDbl(gstnRecord(R_SGST))

    'Cess difference
    outputRow(27) = _
        CDbl(booksRecord(R_CESS)) - _
        CDbl(gstnRecord(R_CESS))

    'Invoice value
    outputRow(28) = CDbl(booksRecord(R_INVOICE_VALUE))
    outputRow(29) = CDbl(gstnRecord(R_INVOICE_VALUE))
    outputRow(30) = _
        CDbl(booksRecord(R_INVOICE_VALUE)) - _
        CDbl(gstnRecord(R_INVOICE_VALUE))

    outputRow(31) = mismatchBasis
    outputRow(32) = claimType
    outputRow(33) = notes

    outputRow(34) = Extra_ResolvePair( _
        LocalRecordText(booksRecord, LR_DOC_TYPE), _
        LocalRecordText(gstnRecord, LR_DOC_TYPE), _
        "SAP", _
        "GSTR-2B", _
        Extra_DocumentType( _
            outputRow(5), vbNullString))

    outputRow(35) = Extra_ResolvePair( _
        LocalRecordText(booksRecord, LR_RCM), _
        LocalRecordText(gstnRecord, LR_RCM), _
        "SAP", _
        "GSTR-2B", _
        "Not stated")

    BuildOutputRow = outputRow

End Function

Private Sub WriteResults( _
    ByVal ws As Worksheet, _
    ByVal results As Collection)

    Dim headers As Variant
    Dim outputData() As Variant
    Dim resultItem As Variant

    Dim lastRow As Long
    Dim rowNumber As Long
    Dim columnNumber As Long

    ReDim headers(0 To 35)

    headers(0) = "Source"
    headers(1) = "Source Row / Group ID"
    headers(2) = "Original Category"
    headers(3) = "Corrected Status"
    headers(4) = "Recommended Action"
    headers(5) = "Section"
    headers(6) = "Self GSTIN"
    headers(7) = "Supplier GSTIN - BOA"
    headers(8) = "Supplier GSTIN - GSTN"
    headers(9) = "Vendor - BOA"
    headers(10) = "Vendor - GSTN"
    headers(11) = "Document No - BOA"
    headers(12) = "Document No - GSTN"
    headers(13) = "Document Date - BOA"
    headers(14) = "Document Date - GSTN"
    headers(15) = "Taxable - BOA"
    headers(16) = "Taxable - GSTN"
    headers(17) = "Taxable Diff"
    headers(18) = "IGST - BOA"
    headers(19) = "IGST - GSTN"
    headers(20) = "IGST Diff"
    headers(21) = "CGST - BOA"
    headers(22) = "CGST - GSTN"
    headers(23) = "CGST Diff"
    headers(24) = "SGST - BOA"
    headers(25) = "SGST - GSTN"
    headers(26) = "SGST Diff"
    headers(27) = "Cess Diff"
    headers(28) = "Invoice Value - BOA"
    headers(29) = "Invoice Value - GSTN"
    headers(30) = "Invoice Value Diff"
    headers(31) = "Mismatch / Adjustment Basis"
    headers(32) = "Original Claim Type"
    headers(33) = "Notes / Source Rows"
    headers(34) = "Document Type"
    headers(35) = "RCM Applicable"

    lastRow = LastUsedRow(ws)
    If lastRow < 2 Then lastRow = 2

    'Clear main output and Document Type/RCM.
    'AK is deliberately preserved for BOA Register Treatment.
    With ws.Range("A2:AJ" & lastRow)
        .ClearContents
        .FormatConditions.Delete
        .Interior.Pattern = xlNone
    End With

    For columnNumber = 0 To 35
        ws.Cells(1, columnNumber + 1).value = _
            headers(columnNumber)
    Next columnNumber

    ws.Columns("A:AJ").numberFormat = "General"
    ws.Columns("G:I").numberFormat = "@"
    ws.Columns("L:M").numberFormat = "@"
    ws.Columns("N:O").numberFormat = "dd-mmm-yyyy"

    ws.Columns("P:AE").numberFormat = _
        "#,##0.00;[Red](#,##0.00);-"

    If results.Count > 0 Then

        ReDim outputData(1 To results.Count, 1 To 36)

        For rowNumber = 1 To results.Count

            resultItem = results(rowNumber)

            For columnNumber = 0 To 35
                outputData(rowNumber, columnNumber + 1) = _
                    resultItem(columnNumber)
            Next columnNumber

        Next rowNumber

        'Fill blank BOA / GSTN supplier columns where the same
        'Supplier GSTIN exists on the other side.
        FillBlankSameGSTIN outputData

        ws.Range("A2").Resize( _
            results.Count, 36).value = outputData

    End If

    PopulateTotalTaxColumns ws, results.Count

    FormatOutput ws, results.Count + 1

End Sub

'===========================================================
' POPULATE TOTAL TAX AND TOTAL TAX DIFFERENCE
'
' Source columns are located dynamically from row-1 headers.
' Output columns remain fixed:
'   BK = Total Tax
'   BL = Total Tax Difference
'===========================================================
Private Sub PopulateTotalTaxColumns( _
    ByVal ws As Worksheet, _
    ByVal outputCount As Long)

    Dim colIGSTBOA As Long
    Dim colIGSTGSTN As Long
    Dim colIGSTDiff As Long

    Dim colCGSTBOA As Long
    Dim colCGSTGSTN As Long
    Dim colCGSTDiff As Long

    Dim colSGSTBOA As Long
    Dim colSGSTGSTN As Long
    Dim colSGSTDiff As Long

    Dim colTotalTax As Long
    Dim colTotalTaxDiff As Long

    Dim lastOutputRow As Long
    Dim previousLastRow As Long

    Dim missingHeaders As String
    Dim formulaTotalTax As String
    Dim formulaTotalDiff As String

    '-------------------------------------------------------
    ' Search row 1 for the required source columns.
    ' These column positions are not hard-coded.
    '-------------------------------------------------------
    colIGSTBOA = TCSHeaderColumn( _
        ws, "IGST - BOA")

    colIGSTGSTN = TCSHeaderColumn( _
        ws, "IGST - GSTN")

    colIGSTDiff = TCSHeaderColumn( _
        ws, "IGST Diff")

    colCGSTBOA = TCSHeaderColumn( _
        ws, "CGST - BOA")

    colCGSTGSTN = TCSHeaderColumn( _
        ws, "CGST - GSTN")

    colCGSTDiff = TCSHeaderColumn( _
        ws, "CGST Diff")

    colSGSTBOA = TCSHeaderColumn( _
        ws, "SGST - BOA")

    colSGSTGSTN = TCSHeaderColumn( _
        ws, "SGST - GSTN")

    colSGSTDiff = TCSHeaderColumn( _
        ws, "SGST Diff")

    '-------------------------------------------------------
    ' Validate the required source headers.
    ' The macro stops instead of silently using a wrong
    ' column when a heading has been changed or removed.
    '-------------------------------------------------------
    If colIGSTBOA = 0 Then
        missingHeaders = AddText( _
            missingHeaders, "IGST - BOA")
    End If

    If colIGSTGSTN = 0 Then
        missingHeaders = AddText( _
            missingHeaders, "IGST - GSTN")
    End If

    If colIGSTDiff = 0 Then
        missingHeaders = AddText( _
            missingHeaders, "IGST Diff")
    End If

    If colCGSTBOA = 0 Then
        missingHeaders = AddText( _
            missingHeaders, "CGST - BOA")
    End If

    If colCGSTGSTN = 0 Then
        missingHeaders = AddText( _
            missingHeaders, "CGST - GSTN")
    End If

    If colCGSTDiff = 0 Then
        missingHeaders = AddText( _
            missingHeaders, "CGST Diff")
    End If

    If colSGSTBOA = 0 Then
        missingHeaders = AddText( _
            missingHeaders, "SGST - BOA")
    End If

    If colSGSTGSTN = 0 Then
        missingHeaders = AddText( _
            missingHeaders, "SGST - GSTN")
    End If

    If colSGSTDiff = 0 Then
        missingHeaders = AddText( _
            missingHeaders, "SGST Diff")
    End If

    If Len(missingHeaders) > 0 Then

        Err.Raise _
            vbObjectError + 3350, _
            "PopulateTotalTaxColumns", _
            "The following required Reconciliation " & _
            "headers were not found:" & vbCrLf & _
            missingHeaders

    End If

    '-------------------------------------------------------
    ' BK and BL are fixed output columns.
    '
    ' They are deliberately kept fixed because
    ' modGSTINZeroNetMatch reads Total Tax from BK.
    '-------------------------------------------------------
    colTotalTax = ws.Range("BK1").Column
    colTotalTaxDiff = ws.Range("BL1").Column

    ws.Cells(1, colTotalTax).Value2 = _
        "Total Tax"

    ws.Cells(1, colTotalTaxDiff).Value2 = _
        "Total Tax Difference"

    'Format the two output headers like the main headers.
    With ws.Range( _
        ws.Cells(1, colTotalTax), _
        ws.Cells(1, colTotalTaxDiff))

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(29, 35, 48)
        .WrapText = True

    End With

    '-------------------------------------------------------
    ' Find the furthest row used in either BK or BL.
    ' This allows formulas from a previous longer run to be
    ' cleared.
    '-------------------------------------------------------
    previousLastRow = Application.Max( _
        2, _
        ws.Cells( _
            ws.rows.Count, _
            colTotalTax).End(xlUp).Row, _
        ws.Cells( _
            ws.rows.Count, _
            colTotalTaxDiff).End(xlUp).Row)

    'Clear contents only. Existing formatting is retained.
    ws.Range( _
        ws.Cells(2, colTotalTax), _
        ws.Cells(previousLastRow, _
                 colTotalTaxDiff)).ClearContents

    If outputCount <= 0 Then Exit Sub

    lastOutputRow = outputCount + 1

    '-------------------------------------------------------
    ' BK Total Tax:
    '
    ' First use BOA tax:
    '   IGST - BOA + CGST - BOA + SGST - BOA
    '
    ' If the BOA total is zero, use GSTN tax:
    '   IGST - GSTN + CGST - GSTN + SGST - GSTN
    '
    ' Relative formula references are generated from the
    ' dynamically located source columns.
    '-------------------------------------------------------
    formulaTotalTax = _
        "=IF(" & _
        TCSRelativeReference( _
            colIGSTBOA - colTotalTax) & "+" & _
        TCSRelativeReference( _
            colCGSTBOA - colTotalTax) & "+" & _
        TCSRelativeReference( _
            colSGSTBOA - colTotalTax) & "=0," & _
        TCSRelativeReference( _
            colIGSTGSTN - colTotalTax) & "+" & _
        TCSRelativeReference( _
            colCGSTGSTN - colTotalTax) & "+" & _
        TCSRelativeReference( _
            colSGSTGSTN - colTotalTax) & "," & _
        TCSRelativeReference( _
            colIGSTBOA - colTotalTax) & "+" & _
        TCSRelativeReference( _
            colCGSTBOA - colTotalTax) & "+" & _
        TCSRelativeReference( _
            colSGSTBOA - colTotalTax) & ")"

    '-------------------------------------------------------
    ' BL Total Tax Difference:
    '
    '   IGST Diff + CGST Diff + SGST Diff
    '-------------------------------------------------------
    formulaTotalDiff = _
        "=" & _
        TCSRelativeReference( _
            colIGSTDiff - colTotalTaxDiff) & "+" & _
        TCSRelativeReference( _
            colCGSTDiff - colTotalTaxDiff) & "+" & _
        TCSRelativeReference( _
            colSGSTDiff - colTotalTaxDiff)

    '-------------------------------------------------------
    ' Write the BK formulas.
    '-------------------------------------------------------
    With ws.Range( _
        ws.Cells(2, colTotalTax), _
        ws.Cells(lastOutputRow, colTotalTax))

        .FormulaR1C1 = formulaTotalTax

        .numberFormat = _
            "#,##0.00;[Red](#,##0.00);-"

    End With

    '-------------------------------------------------------
    ' Write the BL formulas.
    '-------------------------------------------------------
    With ws.Range( _
        ws.Cells(2, colTotalTaxDiff), _
        ws.Cells(lastOutputRow, colTotalTaxDiff))

        .FormulaR1C1 = formulaTotalDiff

        .numberFormat = _
            "#,##0.00;[Red](#,##0.00);-"

    End With

    ws.Columns(colTotalTax).columnWidth = 18
    ws.Columns(colTotalTaxDiff).columnWidth = 22

    'The main reconciliation macro is running with Excel
    'calculation set to manual, so calculate BK and BL now.
    ws.Range( _
        ws.Cells(2, colTotalTax), _
        ws.Cells(lastOutputRow, _
                 colTotalTaxDiff)).Calculate

End Sub


'===========================================================
' FIND A COLUMN FROM ITS ROW-1 HEADER
'===========================================================
Private Function TCSHeaderColumn( _
    ByVal ws As Worksheet, _
    ByVal requiredHeader As String) As Long

    Dim lastColumn As Long
    Dim columnNumber As Long
    Dim currentHeader As String

    lastColumn = ws.Cells( _
        1, ws.Columns.Count).End(xlToLeft).Column

    For columnNumber = 1 To lastColumn

        currentHeader = SafeText( _
            ws.Cells(1, columnNumber).Value2)

        If StrComp( _
            currentHeader, _
            requiredHeader, _
            vbTextCompare) = 0 Then

            TCSHeaderColumn = columnNumber
            Exit Function

        End If

    Next columnNumber

End Function


'===========================================================
' CREATE A RELATIVE R1C1 COLUMN REFERENCE
'
' Example:
'   -44 becomes RC[-44]
'   +2  becomes RC[2]
'    0  becomes RC
'===========================================================
Private Function TCSRelativeReference( _
    ByVal columnOffset As Long) As String

    If columnOffset = 0 Then

        TCSRelativeReference = "RC"

    Else

        TCSRelativeReference = _
            "RC[" & CStr(columnOffset) & "]"

    End If

End Function

'===========================================================
' FILL BLANK SUPPLIER COLUMNS WHEN THE GSTIN IS THE SAME
'
' A one-sided row leaves Supplier GSTIN / Vendor blank on the other
' side. The blank side is filled ONLY when the same Self GSTIN +
' Supplier GSTIN exists on the other side (BOA or GSTN) elsewhere
' in this run. Amounts, document no and dates are never copied.
'===========================================================
Private Sub FillBlankSameGSTIN(ByRef outputData() As Variant)

    Dim boaSeen As Object
    Dim gstnSeen As Object
    Dim r As Long
    Dim keyText As String
    Dim boaGSTIN As String
    Dim gstnGSTIN As String

    Set boaSeen = CreateObject("Scripting.Dictionary")
    Set gstnSeen = CreateObject("Scripting.Dictionary")
    boaSeen.CompareMode = vbTextCompare
    gstnSeen.CompareMode = vbTextCompare

    'Pass 1: GSTINs present on each side (vendor name kept)
    For r = LBound(outputData, 1) To UBound(outputData, 1)

        boaGSTIN = Trim$(CStr(outputData(r, 8)))
        gstnGSTIN = Trim$(CStr(outputData(r, 9)))

        If Len(boaGSTIN) > 0 Then
            keyText = Trim$(CStr(outputData(r, 7))) & "|" & boaGSTIN
            If Not boaSeen.Exists(keyText) Then
                boaSeen(keyText) = CStr(outputData(r, 10))
            ElseIf Len(CStr(boaSeen(keyText))) = 0 Then
                boaSeen(keyText) = CStr(outputData(r, 10))
            End If
        End If

        If Len(gstnGSTIN) > 0 Then
            keyText = Trim$(CStr(outputData(r, 7))) & "|" & gstnGSTIN
            If Not gstnSeen.Exists(keyText) Then
                gstnSeen(keyText) = CStr(outputData(r, 11))
            ElseIf Len(CStr(gstnSeen(keyText))) = 0 Then
                gstnSeen(keyText) = CStr(outputData(r, 11))
            End If
        End If

    Next r

    'Pass 2: fill the blank side (uses pass-1 lists only)
    For r = LBound(outputData, 1) To UBound(outputData, 1)

        boaGSTIN = Trim$(CStr(outputData(r, 8)))
        gstnGSTIN = Trim$(CStr(outputData(r, 9)))

        If Len(boaGSTIN) > 0 And Len(gstnGSTIN) = 0 Then

            keyText = Trim$(CStr(outputData(r, 7))) & "|" & boaGSTIN

            If gstnSeen.Exists(keyText) Then
                outputData(r, 9) = boaGSTIN
                If Len(CStr(outputData(r, 11))) = 0 Then
                    outputData(r, 11) = CStr(gstnSeen(keyText))
                End If
            End If

        ElseIf Len(gstnGSTIN) > 0 And Len(boaGSTIN) = 0 Then

            keyText = Trim$(CStr(outputData(r, 7))) & "|" & gstnGSTIN

            If boaSeen.Exists(keyText) Then
                outputData(r, 8) = gstnGSTIN
                If Len(CStr(outputData(r, 10))) = 0 Then
                    outputData(r, 10) = CStr(boaSeen(keyText))
                End If
            End If

        End If

    Next r

End Sub

Private Sub FormatOutput( _
    ByVal ws As Worksheet, _
    ByVal lastRow As Long)

    Dim dataRange As Range

    With ws.Range("A1:AJ1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(29, 35, 48)
        .WrapText = True
    End With

    ws.rows(1).RowHeight = 32

    If ws.AutoFilterMode Then
        ws.AutoFilterMode = False
    End If

    ws.Range("A1:AJ" & lastRow).AutoFilter

    If lastRow >= 2 Then

        Set dataRange = ws.Range("A2:AJ" & lastRow)

        AddStatusFormat dataRange, _
            "CLEAN MATCH", _
            RGB(226, 239, 218), RGB(0, 97, 0)

        AddStatusFormat dataRange, _
            "ACCEPTABLE FORCED MATCH", _
            RGB(226, 239, 218), RGB(0, 97, 0)

        AddStatusFormat dataRange, _
            "MATCHED AFTER AGGREGATION", _
            RGB(226, 239, 218), RGB(0, 97, 0)

        AddStatusFormat dataRange, _
            "ACCEPT - NORMALIZED / ROUNDING", _
            RGB(255, 242, 204), RGB(127, 96, 0)

        AddStatusFormat dataRange, _
            "REVIEW - MISMATCH", _
            RGB(252, 228, 214), RGB(156, 87, 0)

        AddStatusFormat dataRange, _
            "HIGH-RISK FORCED MATCH", _
            RGB(255, 199, 206), RGB(156, 0, 6)

        AddStatusFormat dataRange, _
            "MISSING IN GSTR-2B", _
            RGB(255, 199, 206), RGB(156, 0, 6)

        AddStatusFormat dataRange, _
            "MISSING IN BOOKS", _
            RGB(255, 235, 156), RGB(156, 101, 0)

        AddStatusFormat dataRange, _
            "DATA ERROR", _
            RGB(217, 217, 217), RGB(89, 89, 89)

        AddStatusFormat dataRange, _
            "DUPLICATE / DATA ERROR", _
            RGB(217, 217, 217), RGB(89, 89, 89)
            
        AddStatusFormat dataRange, _
            "MATCHED AFTER AGGREGATION", _
            RGB(226, 239, 218), _
            RGB(0, 97, 0)

    End If

    ws.Columns("A:A").columnWidth = 24
    ws.Columns("B:B").columnWidth = 20
    ws.Columns("C:D").columnWidth = 27
    ws.Columns("E:E").columnWidth = 48
    ws.Columns("F:I").columnWidth = 19
    ws.Columns("J:K").columnWidth = 28
    ws.Columns("L:M").columnWidth = 23
    ws.Columns("N:O").columnWidth = 17
    ws.Columns("P:AE").columnWidth = 15
    ws.Columns("AF:AF").columnWidth = 52
    ws.Columns("AG:AG").columnWidth = 20
    ws.Columns("AH:AH").columnWidth = 35
    ws.Columns("AI:AI").columnWidth = 24
    ws.Columns("AJ:AJ").columnWidth = 20

    ws.Activate

    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = 1
    ActiveWindow.FreezePanes = True

End Sub

Private Sub AddStatusFormat( _
    ByVal targetRange As Range, _
    ByVal statusText As String, _
    ByVal fillColor As Long, _
    ByVal fontColor As Long)

    Dim condition As FormatCondition

    Set condition = targetRange.FormatConditions.Add( _
        Type:=xlExpression, _
        Formula1:="=$D2=""" & statusText & """")

    condition.Interior.Color = fillColor
    condition.Font.Color = fontColor
    condition.StopIfTrue = True

End Sub

Private Function CompareDocumentNumbers( _
    ByVal booksDocument As String, _
    ByVal gstnDocument As String, _
    ByVal normalizeSpecial As Boolean, _
    ByVal allowDigitsOnly As Boolean) As String

    Dim booksExact As String
    Dim gstnExact As String

    Dim booksNormalized As String
    Dim gstnNormalized As String

    Dim booksDigits As String
    Dim gstnDigits As String

    booksExact = UCase$(Trim$(booksDocument))
    gstnExact = UCase$(Trim$(gstnDocument))

    If booksExact = gstnExact Then
        CompareDocumentNumbers = "EXACT"
        Exit Function
    End If

    booksNormalized = AlphaNumericOnly(booksExact)
    gstnNormalized = AlphaNumericOnly(gstnExact)

    If normalizeSpecial And _
       Len(booksNormalized) > 0 And _
       booksNormalized = gstnNormalized Then

        CompareDocumentNumbers = "SPECIAL"
        Exit Function

    End If

    booksDigits = DigitsOnly(booksExact)
    gstnDigits = DigitsOnly(gstnExact)

    If Len(booksDigits) > 0 And _
       booksDigits = gstnDigits Then

        If allowDigitsOnly Then
            CompareDocumentNumbers = "DIGITS"
        Else
            CompareDocumentNumbers = "DIGITS_REVIEW"
        End If

        Exit Function

    End If

    CompareDocumentNumbers = "DIFFERENT"

End Function

Private Function MissingKey( _
    ByVal recordType As String, _
    ByVal record As Variant) As String

    MissingKey = _
        recordType & "|" & _
        NormalizeGSTIN(CStr(record(R_SELF_GSTIN))) & "|" & _
        NormalizeGSTIN(CStr(record(R_SUPPLIER_GSTIN))) & "|" & _
        NormalizeText(CStr(record(R_SECTION))) & "|" & _
        AlphaNumericOnly(CStr(record(R_DOC_NO))) & "|" & _
        Format$(CDbl(record(R_DOC_DATE)), "0") & "|" & _
        Format$(CDbl(record(R_TAXABLE)), "0.00") & "|" & _
        Format$(CDbl(record(R_IGST)), "0.00") & "|" & _
        Format$(CDbl(record(R_CGST)), "0.00") & "|" & _
        Format$(CDbl(record(R_SGST)), "0.00") & "|" & _
        Format$(CDbl(record(R_CESS)), "0.00")

End Function

Private Sub UpdateRunSummary( _
    ByVal ws As Worksheet, _
    ByVal sourcePath As String, _
    ByVal outputCount As Long, _
    ByVal counts As Object)

    ws.Range("E20").value = Now
    ws.Range("E20").numberFormat = "dd-mmm-yyyy hh:mm"

    ws.Range("E21").value = sourcePath
    ws.Range("E22").value = outputCount

    ws.Range("E23").value = _
    CountStatus(counts, "CLEAN MATCH") + _
    CountStatus(counts, "ACCEPTABLE FORCED MATCH") + _
    CountStatus(counts, "MATCHED AFTER AGGREGATION")

    ws.Range("E24").value = _
        CountStatus(counts, _
                    "ACCEPT - NORMALIZED / ROUNDING")

    ws.Range("E25").value = _
        CountStatus(counts, "REVIEW - MISMATCH")

    ws.Range("E26").value = _
        CountStatus(counts, "HIGH-RISK FORCED MATCH")

    ws.Range("E27").value = _
        CountStatus(counts, "MISSING IN GSTR-2B")

    ws.Range("E28").value = _
        CountStatus(counts, "MISSING IN BOOKS")

    ws.Range("E29").value = _
        CountStatus(counts, "DATA ERROR") + _
        CountStatus(counts, "DUPLICATE / DATA ERROR")

    ws.Range("E22:E29").numberFormat = "#,##0"

End Sub

Private Sub IncrementCount( _
    ByVal dictionary As Object, _
    ByVal statusText As String)

    If dictionary.Exists(statusText) Then
        dictionary(statusText) = _
            CLng(dictionary(statusText)) + 1
    Else
        dictionary.Add statusText, 1
    End If

End Sub

Private Function CountStatus( _
    ByVal dictionary As Object, _
    ByVal statusText As String) As Long

    If dictionary.Exists(statusText) Then
        CountStatus = CLng(dictionary(statusText))
    End If

End Function

Private Sub ValidateLayout( _
    ByVal wsMissing As Worksheet, _
    ByVal wsTaken As Worksheet, _
    ByVal wsPending As Worksheet)

    If NormalizeText(SafeText( _
        wsMissing.Cells(1, 3).Value2)) <> _
        NormalizeText("Category") Then

        Err.Raise vbObjectError + 2101, , _
            "The Missing Records layout is not recognized."

    End If

    If NormalizeText(SafeText( _
        wsTaken.Cells(1, 6).Value2)) <> _
        NormalizeText("Generated ID") Then

        Err.Raise vbObjectError + 2102, , _
            "The Action Taken Records layout is not recognized."

    End If

    If UCase$(SafeText( _
        wsPending.Cells(2, 21).Value2)) <> "BOA" Or _
       UCase$(SafeText( _
        wsPending.Cells(2, 22).Value2)) <> "GSTN" Then

        Err.Raise vbObjectError + 2103, , _
            "The Action Pending Records layout is not recognized."

    End If

End Sub

Private Sub ValidateLocalDumpLayouts( _
    ByVal wsSAP As Worksheet, _
    ByVal wsGST As Worksheet)

    RequireLocalHeader wsSAP, SAP_INVOICE_TYPE, _
        "Invoice Type"

    RequireLocalHeader wsSAP, SAP_CATEGORY, _
        "SAP Record Category"

    RequireLocalHeader wsSAP, SAP_DOC_NO, _
        "Document Number"

    RequireLocalHeader wsSAP, SAP_DOC_DATE, _
        "Document Date"

    RequireLocalHeader wsSAP, SAP_TAXABLE, _
        "Taxable Value"

    RequireLocalHeader wsSAP, SAP_INVOICE_VALUE, _
        "Invoice Value"

    GST_ApplyLayout wsGST

End Sub

Private Sub RequireLocalHeader( _
    ByVal ws As Worksheet, _
    ByVal columnNumber As Long, _
    ByVal expectedHeader As String)

    Dim actualHeader As String

    actualHeader = SafeText( _
        ws.Cells(1, columnNumber).Value2)

    If StrComp( _
        actualHeader, expectedHeader, _
        vbTextCompare) <> 0 Then

        Err.Raise vbObjectError + 3100, , _
            "Expected '" & expectedHeader & _
            "' in " & ws.name & _
            " column " & columnNumber & _
            ", but found '" & actualHeader & "'."

    End If

End Sub

Private Function LocalSection( _
    ByVal invoiceType As String, _
    ByVal recordCategory As String) As String

    Dim combinedText As String

    combinedText = UCase$( _
        invoiceType & " " & recordCategory)

    If InStr(1, combinedText, _
             "REGULAR", vbTextCompare) > 0 _
        Or InStr(1, combinedText, _
                 "B2B", vbTextCompare) > 0 Then

        LocalSection = "B2B"

    ElseIf InStr(1, combinedText, _
                 "CREDIT", vbTextCompare) > 0 _
        Or InStr(1, combinedText, _
                 "DEBIT", vbTextCompare) > 0 _
        Or InStr(1, combinedText, _
                 "CN/DN", vbTextCompare) > 0 _
        Or InStr(1, combinedText, _
                 "CDN", vbTextCompare) > 0 Then

        LocalSection = "CDN"

    Else
        LocalSection = "OTHER"
    End If

End Function

Private Function LocalDocumentType( _
    ByVal invoiceType As String, _
    ByVal recordCategory As String) As String

    Dim combinedText As String

    combinedText = UCase$( _
        invoiceType & " " & recordCategory)

    If InStr(1, combinedText, _
             "CREDIT", vbTextCompare) > 0 Then

        LocalDocumentType = "Credit Note"

    ElseIf InStr(1, combinedText, _
                 "DEBIT", vbTextCompare) > 0 Then

        LocalDocumentType = "Debit Note"

    ElseIf InStr(1, combinedText, _
                 "REGULAR", vbTextCompare) > 0 _
        Or InStr(1, combinedText, _
                 "B2B", vbTextCompare) > 0 Then

        LocalDocumentType = "Regular Invoice"

    Else
        LocalDocumentType = "Other"
    End If

End Function

Private Function MakeLocalRecord( _
    ByVal section As String, _
    ByVal selfGSTIN As String, _
    ByVal supplierGSTIN As String, _
    ByVal vendorName As String, _
    ByVal documentNumber As String, _
    ByVal documentDate As Double, _
    ByVal placeOfSupply As String, _
    ByVal invoiceValue As Double, _
    ByVal taxableValue As Double, _
    ByVal igstAmount As Double, _
    ByVal cgstAmount As Double, _
    ByVal sgstAmount As Double, _
    ByVal cessAmount As Double, _
    ByVal sourceRow As Long, _
    ByVal documentType As String, _
    ByVal rcmStatus As String) As Variant

    Dim baseRecord As Variant
    Dim outputRecord(0 To 21) As Variant
    Dim itemNumber As Long

    baseRecord = MakeRecord( _
        section, selfGSTIN, supplierGSTIN, _
        vendorName, documentNumber, documentDate, _
        placeOfSupply, invoiceValue, taxableValue, _
        igstAmount, cgstAmount, sgstAmount, _
        cessAmount, sourceRow)

    For itemNumber = 0 To 14
        outputRecord(itemNumber) = _
            baseRecord(itemNumber)
    Next itemNumber

    If Not IsValidGSTIN(selfGSTIN) Then
        outputRecord(R_ISSUE) = AddText( _
            CStr(outputRecord(R_ISSUE)), _
            "Recipient GSTIN is blank or invalid")
    End If

    outputRecord(LR_DOC_TYPE) = documentType
    outputRecord(LR_RCM) = rcmStatus
    outputRecord(LR_ROW_COUNT) = 1
    outputRecord(LR_SOURCE_ROWS) = CStr(sourceRow)
    outputRecord(LR_SUM_TAXABLE) = taxableValue
    outputRecord(LR_SUM_INVOICE) = invoiceValue
    outputRecord(LR_ALT_DOCS) = vbNullString

    MakeLocalRecord = outputRecord

End Function

Private Function SAPLocalRecord( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long, _
    ByVal fallbackGSTIN As String) As Variant

    Dim invoiceType As String
    Dim category As String
    Dim section As String
    Dim documentType As String

    Dim selfGSTIN As String
    Dim supplierGSTIN As String
    Dim vendorName As String
    Dim documentNumber As String
    Dim rcmStatus As String
    Dim taxCode As String

    Dim documentDate As Double
    Dim rec As Variant
    Dim vKey As String

    invoiceType = SafeText( _
        ws.Cells(rowNumber, SAP_INVOICE_TYPE).Value2)

    category = SafeText( _
        ws.Cells(rowNumber, SAP_CATEGORY).Value2)

    section = LocalSection(invoiceType, category)

    documentType = LocalDocumentType( _
        invoiceType, category)

    selfGSTIN = SafeText( _
        ws.Cells(rowNumber, SAP_SELF_GSTIN).Value2)

    If Len(selfGSTIN) = 0 Then
        selfGSTIN = SAPLookupSelfGSTIN( _
            SafeText(ws.Cells(rowNumber, SAP_STATE).Value2), _
            SafeText(ws.Cells(rowNumber, SAP_LOCATION).Value2), _
            fallbackGSTIN)
    End If

    supplierGSTIN = SafeText( _
        ws.Cells(rowNumber, _
                 SAP_SUPPLIER_GSTIN).Value2)

    If Len(supplierGSTIN) = 0 Then
        supplierGSTIN = SafeText( _
            ws.Cells(rowNumber, _
                     SAP_RAW_SUPPLIER_GSTIN).Value2)
    End If

    vendorName = SafeText( _
        ws.Cells(rowNumber, SAP_VENDOR).Value2)

    If Len(vendorName) = 0 Then
        vendorName = SafeText( _
            ws.Cells(rowNumber, _
                     SAP_RAW_VENDOR).Value2)
    End If

    If Len(NormalizeGSTIN(supplierGSTIN)) = 0 And Not gVendorGSTIN Is Nothing Then
        'Exact vendor key first, then near-exact spelling (modRecoMatchKeys).
        'Only a vendor that maps to ONE GSTIN is inferred.
        vKey = MK_ResolveGSTIN(gVendorGSTIN, vendorName)
        If Len(vKey) > 0 Then
            supplierGSTIN = vKey
            gAltNotes("R" & CStr(rowNumber)) = _
                "Supplier GSTIN inferred from vendor name"
        End If
    End If

    documentNumber = SafeText( _
        ws.Cells(rowNumber, SAP_DOC_NO).Value2)

    If Len(documentNumber) = 0 Then
        documentNumber = SafeText( _
            ws.Cells(rowNumber, _
                     SAP_RAW_VENDOR_INVOICE).Value2)
    End If

    If Len(documentNumber) = 0 Then
        documentNumber = SafeText( _
            ws.Cells(rowNumber, _
                     SAP_RAW_VENDOR_BILL).Value2)
    End If

    If Len(documentNumber) = 0 Then
        documentNumber = SafeText( _
            ws.Cells(rowNumber, _
                     SAP_RAW_INVOICE_NO).Value2)
    End If

    documentDate = ParseDateSafe( _
        ws.Cells(rowNumber, SAP_DOC_DATE).value)

    If documentDate = 0 Then
        documentDate = ParseDateSafe( _
            ws.Cells(rowNumber, _
                     SAP_RAW_DOC_DATE).value)
    End If

    If documentDate = 0 Then
        documentDate = ParseDateSafe( _
            ws.Cells(rowNumber, _
                     SAP_RAW_POSTING_DATE).value)
    End If

    rcmStatus = Extra_NormalizeRCM( _
        ws.Cells(rowNumber, SAP_RCM).Value2)

    If Len(rcmStatus) = 0 Then

        taxCode = SafeText( _
            ws.Cells(rowNumber, _
                     SAP_RAW_TAX_CODE).Value2)

        If Len(taxCode) > 0 Then

            If Right$( _
                AlphaNumericOnly(taxCode), 1) = "0" Then

                rcmStatus = "Yes"
            Else
                rcmStatus = "No"
            End If

        End If

    End If

    If Len(rcmStatus) = 0 Then
        rcmStatus = "Not stated"
    End If

    rec = MakeLocalRecord(section, selfGSTIN, _
        supplierGSTIN, vendorName, documentNumber, _
        documentDate, SafeText(ws.Cells(rowNumber, SAP_STATE).Value2), _
        ToNumber(ws.Cells(rowNumber, SAP_INVOICE_VALUE).Value2), ToNumber(ws.Cells( _
            rowNumber, SAP_TAXABLE).Value2), ToNumber(ws.Cells(rowNumber, SAP_IGST).Value2), _
        ToNumber(ws.Cells(rowNumber, SAP_CGST).Value2), ToNumber(ws.Cells( _
            rowNumber, SAP_SGST).Value2), ToNumber(ws.Cells(rowNumber, SAP_CESS).Value2), _
        rowNumber, documentType, rcmStatus)

    rec(LR_ALT_DOCS) = SAPAltDocs(ws, rowNumber, documentNumber)
    SAPLocalRecord = rec

End Function

Private Function GSTLocalRecord( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long) As Variant

    Dim invoiceType As String
    Dim category As String
    Dim section As String
    Dim documentType As String
    Dim rcmStatus As String

    invoiceType = SafeText( _
        ws.Cells(rowNumber, GST_INVOICE_TYPE).Value2)

    category = SafeText( _
        ws.Cells(rowNumber, GST_CATEGORY).Value2)

    section = LocalSection(invoiceType, category)

    documentType = LocalDocumentType( _
        invoiceType, category)

    rcmStatus = Extra_NormalizeRCM( _
        ws.Cells(rowNumber, GST_RCM).Value2)

    If Len(rcmStatus) = 0 Then
        rcmStatus = "Not stated"
    End If

    GSTLocalRecord = MakeLocalRecord(section, SafeText(ws.Cells( _
            rowNumber, GST_SELF_GSTIN).Value2), SafeText(ws.Cells(rowNumber, GST_SUPPLIER_GSTIN).Value2), _
        SafeText(ws.Cells(rowNumber, GST_VENDOR).Value2), SafeText(ws.Cells( _
            rowNumber, GST_DOC_NO).Value2), ParseDateSafe(ws.Cells(rowNumber, GST_DOC_DATE).value), _
        SafeText(ws.Cells(rowNumber, GST_POS).Value2), ToNumber(ws.Cells( _
            rowNumber, GST_INVOICE_VALUE).Value2), ToNumber(ws.Cells(rowNumber, GST_TAXABLE).Value2), _
        ToNumber(ws.Cells(rowNumber, GST_IGST).Value2), ToNumber(ws.Cells( _
            rowNumber, GST_CGST).Value2), ToNumber(ws.Cells(rowNumber, GST_SGST).Value2), _
        ToNumber(ws.Cells(rowNumber, GST_CESS).Value2), rowNumber, _
        documentType, rcmStatus)

End Function

Private Function LocalRecoKey( _
    ByVal recordData As Variant) As String

    'Aggregation / join key. Rows of one invoice that are split over
    'several lines are consolidated into ONE record when they share:
    '   Self GSTIN | Section | Supplier | relaxed document no | date
    '
    ' - Document no is relaxed (MK_DocKey): financial-year segment and
    '   leading zeros ignored, so 26-27/00189 = 189 = 00189.
    ' - A blank Supplier GSTIN no longer isolates the row. The vendor
    '   name key is used instead, so split lines with a vendor name but
    '   no GSTIN (e.g. SAP rows for unregistered / unmapped vendors) are
    '   consolidated too.
    ' - A missing date no longer isolates the row.
    Dim selfKey As String
    Dim supplierKey As String
    Dim docKey As String

    selfKey = NormalizeGSTIN(CStr(recordData(R_SELF_GSTIN)))
    supplierKey = NormalizeGSTIN(CStr(recordData(R_SUPPLIER_GSTIN)))

    If Len(supplierKey) = 0 Then
        supplierKey = MK_VendorCanon(CStr(recordData(R_VENDOR)))
        If Len(supplierKey) > 0 Then supplierKey = "V:" & supplierKey
    End If

    docKey = MK_DocKey(CStr(recordData(R_DOC_NO)))

    LocalRecoKey = _
        selfKey & "|" & _
        NormalizeText(CStr(recordData(R_SECTION))) & "|" & _
        supplierKey & "|" & _
        docKey & "|" & _
        Format$(CDbl(recordData(R_DOC_DATE)), "0")

    'Prevent unrelated invalid records from aggregating.
    If Len(selfKey) = 0 Or Len(supplierKey) = 0 Or Len(docKey) = 0 Then
        LocalRecoKey = LocalRecoKey & _
            "|ROW" & CStr(recordData(R_SOURCE_ROW))
    End If

End Function

Private Sub ProcessSAPGSTR( _
    ByVal wsSAP As Worksheet, _
    ByVal wsGST As Worksheet, _
    ByVal results As Collection, _
    ByVal fallbackGSTIN As String, _
    ByVal valueTolerance As Double, _
    ByVal dateTolerance As Long, _
    ByVal normalizeSpecial As Boolean, _
    ByVal ignoreInvoiceValue As Boolean, _
    ByVal allowDigitsOnly As Boolean, _
    ByVal ignoreVendorName As Boolean)

    Dim auditRows As Collection
    Dim auditRecord As Variant
    Set auditRows = New Collection

    Dim pairs As Object, usedGST As Object, pairEvidence As Object
    Dim gstKey As String, evidence As Variant, auditKey As String
    Dim fuzzySettings As Worksheet
    Dim sapData As Object
    Dim gstData As Object
    Dim allKeys As Object

    Dim rowNumber As Long
    Dim lastRow As Long
    Dim dictionaryKey As Variant

    Dim booksRecord As Variant
    Dim gstnRecord As Variant

    Dim hasSAP As Boolean
    Dim hasGST As Boolean

    Dim correctedStatus As String
    Dim mismatchBasis As String
    Dim recommendedAction As String
    Dim notes As String
    Dim originalCategory As String
    Dim sourceReference As String
    Dim aggNote As String

    Set sapData = CreateObject( _
        "Scripting.Dictionary")

    Set gstData = CreateObject( _
        "Scripting.Dictionary")

    Set allKeys = CreateObject( _
        "Scripting.Dictionary")

    sapData.CompareMode = vbTextCompare
    gstData.CompareMode = vbTextCompare
    allKeys.CompareMode = vbTextCompare

    '---------------------------------------------
    'Read visible, non-cancelled SAP rows
    '---------------------------------------------
    lastRow = LastUsedRow(wsSAP)

    SAPBuildLookups wsSAP, lastRow
    SAPLearnVendorGSTINFromGST wsGST
    MK_ResetResolveCache

    For rowNumber = 2 To lastRow

        If Not wsSAP.rows(rowNumber).Hidden Then

            If UCase$(SafeText( _
                wsSAP.Cells(rowNumber, _
                    SAP_RAW_CANCELLED).Value2)) <> "Y" Then

                booksRecord = SAPLocalRecord( _
                    wsSAP, rowNumber, fallbackGSTIN)

                dictionaryKey = LocalRecoKey( _
                    booksRecord)

                AddLocalAggregate _
                    sapData, _
                    CStr(dictionaryKey), _
                    booksRecord, _
                    True

            End If

        End If

    Next rowNumber

    '---------------------------------------------
    'Read visible GSTR-2B rows
    '---------------------------------------------
    lastRow = LastUsedRow(wsGST)

    For rowNumber = 2 To lastRow

        If Not wsGST.rows(rowNumber).Hidden Then

            gstnRecord = GSTLocalRecord( _
                wsGST, rowNumber)

            dictionaryKey = LocalRecoKey( _
                gstnRecord)

            AddLocalAggregate _
                gstData, _
                CStr(dictionaryKey), _
                gstnRecord, _
                False

        End If

    Next rowNumber

    SAPResolveTaxableBasis sapData
    SAPRekeyAlternateDocs sapData, gstData

    For Each dictionaryKey In sapData.keys
        allKeys(CStr(dictionaryKey)) = True
    Next dictionaryKey

    For Each dictionaryKey In gstData.keys
        allKeys(CStr(dictionaryKey)) = True
    Next dictionaryKey

    Set fuzzySettings = SAPFuzzySettings()
    SAPBuildPairs sapData, gstData, pairs, usedGST, pairEvidence, _
        fuzzySettings, valueTolerance, ignoreInvoiceValue, dateTolerance

    '---------------------------------------------
    'Compare combined keys
    '---------------------------------------------
    For Each dictionaryKey In allKeys.keys

        hasSAP = sapData.Exists( _
            CStr(dictionaryKey))

        If Not hasSAP And usedGST.Exists(CStr(dictionaryKey)) Then
            GoTo NextOutputKey
        End If
        gstKey = CStr(dictionaryKey)
        If hasSAP Then
            If pairs.Exists(CStr(dictionaryKey)) Then
                gstKey = CStr(pairs(CStr(dictionaryKey)))
            End If
        End If
        hasGST = gstData.Exists(gstKey)
        If hasGST And Not hasSAP Then
            'An unmatched portal-only key is emitted once below.
        ElseIf hasSAP Then
            hasGST = pairs.Exists(CStr(dictionaryKey))
        End If

        If hasSAP Then
            booksRecord = sapData( _
                CStr(dictionaryKey))
        Else
            booksRecord = EmptyLocalRecord()
        End If

        If hasGST Then
            gstnRecord = gstData(gstKey)
        Else
            gstnRecord = EmptyLocalRecord()
        End If

        aggNote = vbNullString
        If hasSAP And hasGST Then
            booksRecord = SAPChooseAggregation(booksRecord, gstnRecord, aggNote)
        End If

        notes = vbNullString

        sourceReference = _
            "SAP: " & LocalRecordText( _
                booksRecord, LR_SOURCE_ROWS) & _
            " | GSTR-2B: " & LocalRecordText( _
                gstnRecord, LR_SOURCE_ROWS)

        If hasSAP And hasGST Then

            EvaluatePair _
                booksRecord, _
                gstnRecord, _
                valueTolerance, _
                dateTolerance, _
                normalizeSpecial, _
                ignoreInvoiceValue, _
                allowDigitsOnly, _
                ignoreVendorName, _
                correctedStatus, _
                mismatchBasis, _
                recommendedAction, _
                notes

            'Invoice-difference status is allowed only when all
            'core taxable and tax differences are within tolerance.
            If correctedStatus <> "DATA ERROR" Then

                If SAPCoreAmountsWithinTolerance( _
                    booksRecord, _
                    gstnRecord, _
                    valueTolerance) Then

                    If Abs(CDbl(booksRecord(R_INVOICE_VALUE)) - _
                           CDbl(gstnRecord(R_INVOICE_VALUE))) > _
                           valueTolerance Then

                        correctedStatus = _
                            "MATCHED - INVOICE DIFFERENCE"

                        mismatchBasis = _
                            "Invoice value difference " & _
                            Format$( _
                                CDbl(booksRecord(R_INVOICE_VALUE)) - _
                                CDbl(gstnRecord(R_INVOICE_VALUE)), _
                                "#,##0.00")

                        recommendedAction = _
                            "Invoice identified on both sides. " & _
                            "Review and reconcile the invoice difference."

                    End If

                Else

                    correctedStatus = "REVIEW - MISMATCH"

                    recommendedAction = _
                        "Hold and verify supporting documents before " & _
                        "accepting the match or claiming ITC."

                End If

            End If

            originalCategory = _
                "SAP + GSTR-2B"

            If correctedStatus = "CLEAN MATCH" Then

                If CLng(booksRecord( _
                    LR_ROW_COUNT)) > 1 _
                    Or CLng(gstnRecord( _
                    LR_ROW_COUNT)) > 1 Then

                    correctedStatus = _
                        "MATCHED AFTER AGGREGATION"

                    mismatchBasis = _
                        "Aggregated SAP and GSTR-2B " & _
                        "values agree."

                End If

            End If

        ElseIf hasSAP Then

            correctedStatus = _
                "MISSING IN GSTR-2B"

            originalCategory = "Books Only"

            mismatchBasis = _
                "SAP reconciliation key has no " & _
                "corresponding GSTR-2B record."

            recommendedAction = _
                "Supplier follow-up and ITC " & _
                "eligibility review."

            If SAPOutsidePeriod(fuzzySettings, CDbl(booksRecord(R_DOC_DATE))) And Not gPassMode Then
                correctedStatus = "OUT OF PERIOD - NOT IN 2B SCOPE"
                recommendedAction = "Document date is outside the GSTR-2B period set in " & _
                    "SAP_Match_Settings (B13:B14); reconcile in its own period."
            End If

        Else

            correctedStatus = _
                "MISSING IN BOOKS"

            originalCategory = "Portal Only"

            mismatchBasis = _
                "GSTR-2B reconciliation key has no " & _
                "corresponding SAP record."

            recommendedAction = _
                "Verify and record the document in " & _
                "SAP, or document its exclusion."

        End If

        auditKey = CStr(dictionaryKey)
        If hasSAP And hasGST Then
            If pairEvidence.Exists(CStr(dictionaryKey)) Then
                evidence = pairEvidence(CStr(dictionaryKey))
                mismatchBasis = AddText(mismatchBasis, CStr(evidence(1)))
                auditKey = "SAP: " & CStr(dictionaryKey) & " || GSTR-2B: " & gstKey
                If CLng(evidence(0)) >= 2 Then
                    correctedStatus = "REVIEW - MISMATCH"
                    recommendedAction = "Candidate pair found; verify both invoices before accepting or claiming ITC."
                End If
            End If
        End If

        If hasSAP And Not hasGST Then
            If pairEvidence.Exists(CStr(dictionaryKey)) Then
                evidence = pairEvidence(CStr(dictionaryKey))
                mismatchBasis = AddText(mismatchBasis, CStr(evidence(1)))
                recommendedAction = "Review unresolved candidates; no automatic pair was assigned."
            End If
        End If

        notes = AddText(notes, _
            "Source rows: " & sourceReference)

        If Len(aggNote) > 0 Then notes = AddText(notes, aggNote)
        If hasSAP Then
            If gAltNotes.Exists("R" & CStr(booksRecord(R_SOURCE_ROW))) Then
                notes = AddText(notes, CStr(gAltNotes("R" & CStr(booksRecord(R_SOURCE_ROW)))))
            End If
        End If

        auditRecord = SAPAuditRecord( _
            booksRecord, gstnRecord, hasSAP, hasGST, _
            auditKey, correctedStatus, mismatchBasis)
        auditRows.Add auditRecord

        results.Add BuildOutputRow( _
            "SAP / " & TwoA_BaseLabel(), _
            sourceReference, _
            originalCategory, _
            correctedStatus, _
            recommendedAction, _
            vbNullString, _
            mismatchBasis, _
            notes, _
            booksRecord, _
            gstnRecord)

NextOutputKey:
    Next dictionaryKey

    If Not gPassMode Then
        WriteSAPAggregationAudit _
            ThisWorkbook.Worksheets("Reconciliation"), auditRows
    End If
End Sub


'Split SAP B2B invoices: decide per invoice whether the lines carry
'LINE-level amounts (sum them) or repeat the INVOICE-level amount on
'every line (keep one). Test 1: invoice value = taxable + tax.
'Test 2 (if test 1 is inconclusive): tax / taxable is a GST slab rate.
'If nothing can be verified the previous rule (largest value) stays.
Private Sub SAPResolveTaxableBasis(ByVal sapData As Object)

    Dim keyList As Variant
    Dim n As Long
    Dim rec As Variant
    Dim tax As Double
    Dim maxT As Double
    Dim sumT As Double
    Dim maxI As Double
    Dim sumI As Double
    Dim tol As Double
    Dim fitMax As Boolean
    Dim fitSum As Boolean
    Dim useSum As Boolean
    Dim noteKey As String

    If sapData.Count = 0 Then Exit Sub

    keyList = sapData.keys

    For n = LBound(keyList) To UBound(keyList)

        rec = sapData(CStr(keyList(n)))

        If CLng(rec(LR_ROW_COUNT)) > 1 And _
           NormalizeText(CStr(rec(R_SECTION))) = "B2B" Then

            tax = CDbl(rec(R_IGST)) + CDbl(rec(R_CGST)) + _
                  CDbl(rec(R_SGST)) + CDbl(rec(R_CESS))

            maxT = CDbl(rec(R_TAXABLE))
            sumT = CDbl(rec(LR_SUM_TAXABLE))
            maxI = CDbl(rec(R_INVOICE_VALUE))
            sumI = CDbl(rec(LR_SUM_INVOICE))

            If Abs(sumT - maxT) > 0.01 Or Abs(sumI - maxI) > 0.01 Then

                useSum = False

                tol = 0.005 * Abs(sumI)
                If tol < 2 Then tol = 2

                fitMax = (Abs(maxI - (maxT + tax)) <= tol)
                fitSum = (Abs(sumI - (sumT + tax)) <= tol)

                If fitSum And Not fitMax Then
                    useSum = True
                ElseIf Not fitSum And Not fitMax Then
                    useSum = SAPSlabFits(tax, sumT) And Not SAPSlabFits(tax, maxT)
                End If

                If useSum Then

                    rec(R_TAXABLE) = sumT
                    rec(R_INVOICE_VALUE) = sumI

                    noteKey = "R" & CStr(rec(R_SOURCE_ROW))

                    If gAltNotes.Exists(noteKey) Then
                        gAltNotes(noteKey) = AddText( _
                            CStr(gAltNotes(noteKey)), _
                            "Taxable/invoice value summed across split lines")
                    Else
                        gAltNotes(noteKey) = _
                            "Taxable/invoice value summed across split lines"
                    End If

                    sapData(CStr(keyList(n))) = rec

                End If

            End If

        End If

    Next n

End Sub

Private Function SAPSlabFits(ByVal tax As Double, ByVal taxable As Double) As Boolean

    Dim rate As Double
    Dim slabs As Variant
    Dim i As Long

    If Abs(taxable) < 1 Or Abs(tax) < 0.01 Then Exit Function

    rate = Abs(tax) / Abs(taxable)
    slabs = Array(0.025, 0.05, 0.12, 0.18, 0.28)

    For i = LBound(slabs) To UBound(slabs)
        If Abs(rate - CDbl(slabs(i))) <= 0.003 Then
            SAPSlabFits = True
            Exit Function
        End If
    Next i

End Function

Private Sub AddLocalAggregate( _
    ByVal dictionary As Object, _
    ByVal dictionaryKey As String, _
    ByVal newRecord As Variant, _
    ByVal isSAP As Boolean)

    Dim currentRecord As Variant
    Dim isRegular As Boolean

    If Not dictionary.Exists( _
        dictionaryKey) Then

        dictionary.Add dictionaryKey, newRecord
        Exit Sub

    End If

    currentRecord = dictionary(dictionaryKey)

    isRegular = _
        NormalizeText(CStr( _
            currentRecord(R_SECTION))) = _
        NormalizeText("B2B")

    If isSAP And isRegular Then

        currentRecord(R_TAXABLE) = _
            MaxAbsoluteValue( _
                CDbl(currentRecord(R_TAXABLE)), _
                CDbl(newRecord(R_TAXABLE)))

        currentRecord(R_INVOICE_VALUE) = _
            MaxAbsoluteValue( _
                CDbl(currentRecord(R_INVOICE_VALUE)), _
                CDbl(newRecord(R_INVOICE_VALUE)))

    Else

        currentRecord(R_TAXABLE) = _
            CDbl(currentRecord(R_TAXABLE)) + _
            CDbl(newRecord(R_TAXABLE))

        currentRecord(R_INVOICE_VALUE) = _
            CDbl(currentRecord(R_INVOICE_VALUE)) + _
            CDbl(newRecord(R_INVOICE_VALUE))

    End If

    currentRecord(LR_SUM_TAXABLE) = _
        CDbl(currentRecord(LR_SUM_TAXABLE)) + CDbl(newRecord(R_TAXABLE))

    currentRecord(LR_SUM_INVOICE) = _
        CDbl(currentRecord(LR_SUM_INVOICE)) + CDbl(newRecord(R_INVOICE_VALUE))

    currentRecord(R_IGST) = _
        CDbl(currentRecord(R_IGST)) + _
        CDbl(newRecord(R_IGST))

    currentRecord(R_CGST) = _
        CDbl(currentRecord(R_CGST)) + _
        CDbl(newRecord(R_CGST))

    currentRecord(R_SGST) = _
        CDbl(currentRecord(R_SGST)) + _
        CDbl(newRecord(R_SGST))

    currentRecord(R_CESS) = _
        CDbl(currentRecord(R_CESS)) + _
        CDbl(newRecord(R_CESS))

    currentRecord(R_ISSUE) = AddText( _
        CStr(currentRecord(R_ISSUE)), _
        CStr(newRecord(R_ISSUE)))

    currentRecord(LR_DOC_TYPE) = _
        Extra_CombineDistinct( _
            CStr(currentRecord(LR_DOC_TYPE)), _
            CStr(newRecord(LR_DOC_TYPE)))

    currentRecord(LR_RCM) = _
        Extra_CombineDistinct( _
            CStr(currentRecord(LR_RCM)), _
            CStr(newRecord(LR_RCM)))

    currentRecord(LR_ROW_COUNT) = _
        CLng(currentRecord(LR_ROW_COUNT)) + 1

    currentRecord(LR_SOURCE_ROWS) = _
        CStr(currentRecord(LR_SOURCE_ROWS)) & _
        ", " & _
        CStr(newRecord(R_SOURCE_ROW))

    dictionary(dictionaryKey) = currentRecord

End Sub

Private Function MaxAbsoluteValue( _
    ByVal firstValue As Double, _
    ByVal secondValue As Double) As Double

    If Abs(secondValue) > Abs(firstValue) Then
        MaxAbsoluteValue = secondValue
    Else
        MaxAbsoluteValue = firstValue
    End If

End Function

Private Function EmptyLocalRecord() As Variant

    Dim outputRecord(0 To 21) As Variant

    outputRecord(LR_SUM_TAXABLE) = 0#
    outputRecord(LR_SUM_INVOICE) = 0#
    outputRecord(R_DOC_DATE) = 0#
    outputRecord(R_INVOICE_VALUE) = 0#
    outputRecord(R_TAXABLE) = 0#
    outputRecord(R_IGST) = 0#
    outputRecord(R_CGST) = 0#
    outputRecord(R_SGST) = 0#
    outputRecord(R_CESS) = 0#
    outputRecord(R_SOURCE_ROW) = 0
    outputRecord(LR_ROW_COUNT) = 0

    EmptyLocalRecord = outputRecord

End Function

Private Function LocalRecordText( _
    ByVal recordData As Variant, _
    ByVal itemIndex As Long) As String

    On Error GoTo NoValue

    LocalRecordText = _
        CStr(recordData(itemIndex))

    Exit Function

NoValue:
    LocalRecordText = vbNullString

End Function

Private Function SelectTCSIONFile() As String

    With Application.FileDialog(3)

        .Title = "Select the TCS iON GST reconciliation export"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel workbooks", _
            "*.xlsx;*.xlsm;*.xlsb;*.xls"

        If .Show = -1 Then
            SelectTCSIONFile = .SelectedItems(1)
        End If

    End With

End Function

Private Function RequiredSheet( _
    ByVal workbookObject As Workbook, _
    ByVal sheetName As String) As Worksheet

    On Error Resume Next

    Set RequiredSheet = _
        workbookObject.Worksheets(sheetName)

    On Error GoTo 0

    If RequiredSheet Is Nothing Then

        Err.Raise vbObjectError + 2100, , _
            "Required worksheet '" & sheetName & _
            "' was not found."

    End If

End Function

Private Function IsCDNSection( _
    ByVal section As String) As Boolean

    IsCDNSection = _
        Left$(UCase$(Trim$(section)), 3) = "CDN"

End Function

Private Function IsValidGSTIN( _
    ByVal gstin As String) As Boolean

    gstin = NormalizeGSTIN(gstin)

    IsValidGSTIN = _
        Len(gstin) = 15 And _
        Left$(gstin, 2) Like "##"

End Function

Private Function NormalizeGSTIN( _
    ByVal value As String) As String

    NormalizeGSTIN = AlphaNumericOnly(value)

End Function

Private Function UniqueGSTRRecipientGSTIN( _
    ByVal wsGST As Worksheet) As String

    Dim uniqueGSTINs As Object
    Dim lastRow As Long
    Dim rowNumber As Long
    Dim gstinValue As String
    Dim keys As Variant

    Set uniqueGSTINs = _
        CreateObject("Scripting.Dictionary")

    uniqueGSTINs.CompareMode = vbTextCompare

    lastRow = LastUsedRow(wsGST)

    For rowNumber = 2 To lastRow

        gstinValue = NormalizeGSTIN( _
            SafeText(wsGST.Cells( _
                rowNumber, GST_SELF_GSTIN).Value2))

        If Len(gstinValue) > 0 Then

            If Not IsValidGSTIN(gstinValue) Then

                Err.Raise _
                    vbObjectError + 3110, _
                    "UniqueGSTRRecipientGSTIN", _
                    "Invalid Recipient GSTIN '" & _
                    gstinValue & "' in " & wsGST.name & _
                    " row " & rowNumber & "."

            End If

            If Not uniqueGSTINs.Exists(gstinValue) Then
                uniqueGSTINs.Add gstinValue, True
            End If

        End If

    Next rowNumber

    If uniqueGSTINs.Count = 0 Then

        Err.Raise _
            vbObjectError + 3111, _
            "UniqueGSTRRecipientGSTIN", _
            "No valid Recipient GSTIN was found in " & _
            wsGST.name & " column C."

    End If

    If uniqueGSTINs.Count > 1 Then
        'Combined state-wise dump: no single fallback GSTIN.
        UniqueGSTRRecipientGSTIN = vbNullString
        Exit Function
    End If

    UniqueGSTRRecipientGSTIN = _
        CStr(uniqueGSTINs.keys()(0))

End Function

Private Function NormalizeText( _
    ByVal value As String) As String

    NormalizeText = AlphaNumericOnly(value)

End Function

Private Function AlphaNumericOnly( _
    ByVal value As String) As String

    Dim characterNumber As Long
    Dim currentCharacter As String
    Dim result As String
    Dim charCode As Long

    value = UCase$(Trim$(value))

    For characterNumber = 1 To Len(value)

        currentCharacter = _
            Mid$(value, characterNumber, 1)

        charCode = AscW(currentCharacter)
        If charCode < 0 Then charCode = charCode + 65536
        If charCode >= &HFF10 And charCode <= &HFF19 Then
            currentCharacter = ChrW(charCode - &HFF10 + 48)
        ElseIf charCode >= &HFF21 And charCode <= &HFF3A Then
            currentCharacter = ChrW(charCode - &HFF21 + 65)
        ElseIf charCode >= &H966 And charCode <= &H96F Then
            currentCharacter = ChrW(charCode - &H966 + 48)
        End If

        If currentCharacter Like "[A-Z0-9]" Then
            result = result & currentCharacter
        End If

    Next characterNumber

    AlphaNumericOnly = result

End Function

Private Function DigitsOnly( _
    ByVal value As String) As String

    Dim characterNumber As Long
    Dim currentCharacter As String
    Dim result As String

    For characterNumber = 1 To Len(value)

        currentCharacter = _
            Mid$(value, characterNumber, 1)

        If currentCharacter Like "[0-9]" Then
            result = result & currentCharacter
        End If

    Next characterNumber

    DigitsOnly = result

End Function

Private Function ParseDateSafe( _
    ByVal value As Variant) As Double

    Dim dateText As String
    Dim dateParts As Variant

    Dim yearNumber As Long
    Dim monthNumber As Long
    Dim dayNumber As Long
    Dim numericValue As Double
    Dim firstSpace As Long

    On Error GoTo InvalidDate

    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then
        Exit Function
    End If

    If VarType(value) = vbDate Then

        ParseDateSafe = CLng(CDate(value))
        Exit Function

    End If

    If IsNumeric(value) Then

        numericValue = CDbl(value)

        If numericValue > 20000 And numericValue < 100000 Then
            ParseDateSafe = CLng(numericValue)
            Exit Function
        End If

    End If

    dateText = Trim$(CStr(value))

    If Len(dateText) = 0 Then Exit Function

    dateParts = Split(dateText, " ")
    If UBound(dateParts) >= 2 Then
        If Not IsNumeric(dateParts(1)) And Len(dateParts(0)) <= 2 Then
            dateText = dateParts(0) & "-" & dateParts(1) & "-" & dateParts(2)
        End If
    End If

    firstSpace = InStr(1, dateText, " ")

    If firstSpace > 0 Then
        dateText = Left$(dateText, firstSpace - 1)
    End If

    dateText = Replace(dateText, "/", "-")
    dateText = Replace(dateText, ".", "-")
    dateText = Replace(dateText, "\", "-")

    dateParts = Split(dateText, "-")

    If UBound(dateParts) = 2 Then

        dateParts(1) = DateMonthToken(CStr(dateParts(1)))

        If Len(dateParts(0)) = 4 Then

            yearNumber = CLng(dateParts(0))
            monthNumber = CLng(dateParts(1))
            dayNumber = CLng(dateParts(2))

        ElseIf Len(dateParts(2)) = 4 Then

            dayNumber = CLng(dateParts(0))
            monthNumber = CLng(dateParts(1))
            yearNumber = CLng(dateParts(2))

        ElseIf Len(dateParts(2)) = 2 And IsNumeric(dateParts(0)) _
            And IsNumeric(dateParts(1)) And IsNumeric(dateParts(2)) Then

            dayNumber = CLng(dateParts(0))
            monthNumber = CLng(dateParts(1))
            yearNumber = 2000 + CLng(dateParts(2))

        End If

        If yearNumber > 0 Then

            ParseDateSafe = CLng( _
                DateSerial(yearNumber, monthNumber, dayNumber))

            Exit Function

        End If

    End If

    If IsDate(dateText) Then
        ParseDateSafe = CLng(CDate(dateText))
    End If

    Exit Function

InvalidDate:

    ParseDateSafe = 0

End Function

Private Function ToNumber( _
    ByVal value As Variant) As Double

    Dim numberText As String
    Dim isNegative As Boolean

    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then
        Exit Function
    End If

    If IsNumeric(value) Then
        ToNumber = CDbl(value)
        Exit Function
    End If

    numberText = Trim$(CStr(value))

    If Len(numberText) = 0 Or numberText = "-" Then
        Exit Function
    End If

    isNegative = _
        Left$(numberText, 1) = "(" And _
        Right$(numberText, 1) = ")"

    numberText = Replace(numberText, ",", "")
    numberText = Replace(numberText, ChrW(8377), "")
    numberText = Replace(numberText, ChrW(160), "")
    numberText = Replace(numberText, "INR", "", _
                         Compare:=vbTextCompare)
    numberText = Replace(numberText, "RS.", "", _
                         Compare:=vbTextCompare)
    numberText = Replace(numberText, "RS", "", _
                         Compare:=vbTextCompare)
    numberText = Replace(numberText, "(", "")
    numberText = Replace(numberText, ")", "")
    numberText = Trim$(numberText)

    If IsNumeric(numberText) Then

        ToNumber = CDbl(numberText)

        If isNegative Then
            ToNumber = -Abs(ToNumber)
        End If

    End If

End Function

Private Function ToBoolean( _
    ByVal value As Variant, _
    ByVal defaultValue As Boolean) As Boolean

    Dim valueText As String

    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then
        ToBoolean = defaultValue
        Exit Function
    End If

    If VarType(value) = vbBoolean Then
        ToBoolean = CBool(value)
        Exit Function
    End If

    valueText = UCase$(Trim$(CStr(value)))

    Select Case valueText

        Case "TRUE", "YES", "Y", "1"
            ToBoolean = True

        Case "FALSE", "NO", "N", "0"
            ToBoolean = False

        Case Else
            ToBoolean = defaultValue

    End Select

End Function

Private Function SafeText( _
    ByVal value As Variant) As String

    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then
        Exit Function
    End If

    SafeText = Trim$(CStr(value))

End Function

Private Function AddText( _
    ByVal existingText As String, _
    ByVal newText As String) As String

    If Len(Trim$(newText)) = 0 Then

        AddText = existingText

    ElseIf Len(Trim$(existingText)) = 0 Then

        AddText = newText

    Else

        AddText = existingText & "; " & newText

    End If

End Function

Private Function IsBlankRow( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long, _
    ByVal firstColumn As Long, _
    ByVal lastColumn As Long) As Boolean

    IsBlankRow = _
        Application.CountA( _
            ws.Range( _
                ws.Cells(rowNumber, firstColumn), _
                ws.Cells(rowNumber, lastColumn))) = 0

End Function

Private Function LastUsedRow( _
    ByVal ws As Worksheet) As Long

    Dim lastCell As Range

    Set lastCell = ws.Cells.Find( _
        What:="*", _
        After:=ws.Cells(1, 1), _
        LookIn:=xlFormulas, _
        LookAt:=xlPart, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, _
        MatchCase:=False)

    If lastCell Is Nothing Then
        LastUsedRow = 1
    Else
        LastUsedRow = lastCell.Row
    End If

End Function


'===========================================================
' AGGREGATION HELPER PROCEDURES
'===========================================================

Private Sub Agg_AddAggregateLine(ByVal targetDictionary As Object, ByVal aggregationKey As String, _
    ByVal selfGSTIN As String, ByVal section As String, ByVal supplierGSTIN As String, _
    ByVal normalizedDocument As String, ByVal displayDocument As String, ByVal documentDate As Variant, _
    ByVal returnPeriod As String, ByVal vendorName As String, ByVal placeOfSupply As String, _
    ByVal sourceRow As Long, ByVal invoiceValue As Double, ByVal taxableValue As Double, _
    ByVal igstValue As Double, ByVal cgstValue As Double, ByVal sgstValue As Double, _
    ByVal cessValue As Double, ByVal claimType As String, ByVal validationErrors As String)

    Dim recordData As Variant

    If targetDictionary.Exists(aggregationKey) Then
        recordData = targetDictionary(aggregationKey)

        recordData(AG_ROW_COUNT) = _
            CLng(recordData(AG_ROW_COUNT)) + 1

        recordData(AG_SOURCE_ROWS) = Agg_AppendSourceRow( _
            CStr(recordData(AG_SOURCE_ROWS)), sourceRow)

        recordData(AG_INVOICE_VALUE) = _
            CDbl(recordData(AG_INVOICE_VALUE)) + invoiceValue

        recordData(AG_TAXABLE) = _
            CDbl(recordData(AG_TAXABLE)) + taxableValue

        recordData(AG_IGST) = _
            CDbl(recordData(AG_IGST)) + igstValue

        recordData(AG_CGST) = _
            CDbl(recordData(AG_CGST)) + cgstValue

        recordData(AG_SGST) = _
            CDbl(recordData(AG_SGST)) + sgstValue

        recordData(AG_CESS) = _
            CDbl(recordData(AG_CESS)) + cessValue

        If Len(vendorName) > 0 Then
            If Agg_CanonicalText(recordData(AG_VENDOR)) <> _
               Agg_CanonicalText(vendorName) Then

                recordData(AG_MULTI_VENDOR) = True
            End If
        End If

        If Len(placeOfSupply) > 0 Then
            If Agg_CanonicalText(recordData(AG_POS)) <> _
               Agg_CanonicalText(placeOfSupply) Then

                recordData(AG_MULTI_POS) = True
                validationErrors = Agg_AddIssue( _
                    validationErrors, _
                    "Multiple Place of Supply values in aggregate")
            End If
        End If

        recordData(AG_CLAIM_TYPE) = Agg_CombineDistinctText( _
            CStr(recordData(AG_CLAIM_TYPE)), claimType)

        recordData(AG_ERRORS) = Agg_AddIssue( _
            CStr(recordData(AG_ERRORS)), validationErrors)

    Else
        ReDim recordData(0 To 20)

        recordData(AG_SELF) = selfGSTIN
        recordData(AG_SECTION) = section
        recordData(AG_SUPPLIER) = supplierGSTIN
        recordData(AG_DOC_NORM) = normalizedDocument
        recordData(AG_DOC_DISPLAY) = displayDocument
        recordData(AG_DOC_DATE) = documentDate
        recordData(AG_PERIOD) = returnPeriod
        recordData(AG_VENDOR) = vendorName
        recordData(AG_POS) = placeOfSupply
        recordData(AG_ROW_COUNT) = 1
        recordData(AG_SOURCE_ROWS) = CStr(sourceRow)
        recordData(AG_INVOICE_VALUE) = invoiceValue
        recordData(AG_TAXABLE) = taxableValue
        recordData(AG_IGST) = igstValue
        recordData(AG_CGST) = cgstValue
        recordData(AG_SGST) = sgstValue
        recordData(AG_CESS) = cessValue
        recordData(AG_CLAIM_TYPE) = claimType
        recordData(AG_ERRORS) = validationErrors
        recordData(AG_MULTI_VENDOR) = False
        recordData(AG_MULTI_POS) = False
    End If

    targetDictionary(aggregationKey) = recordData
End Sub


Private Function Agg_ClassifyAggregate( _
    ByVal hasERP As Boolean, _
    ByVal hasGET As Boolean, _
    ByVal erpRecord As Variant, _
    ByVal getRecord As Variant, _
    ByVal tolerance As Double, _
    ByVal ignoreInvoiceDifference As Boolean, _
    ByVal ignoreVendorDifference As Boolean, _
    ByRef remarks As String) As String

    Dim errors As String
    Dim invoiceDifference As Double
    Dim taxableDifference As Double
    Dim igstDifference As Double
    Dim cgstDifference As Double
    Dim sgstDifference As Double
    Dim cessDifference As Double

    Dim hasCriticalMismatch As Boolean
    Dim withinToleranceDifference As Boolean

    remarks = vbNullString

    If hasERP Then
        errors = Agg_AddIssue(errors, _
            CStr(erpRecord(AG_ERRORS)))
    End If

    If hasGET Then
        errors = Agg_AddIssue(errors, _
            CStr(getRecord(AG_ERRORS)))
    End If

    If Len(errors) > 0 Then
        remarks = errors
        Agg_ClassifyAggregate = "DATA ERROR"
        Exit Function
    End If

    If hasERP And Not hasGET Then
        remarks = _
            "ERP aggregate has no corresponding GET/GSTR-2B aggregate. " & _
            "ERP rows: " & CStr(erpRecord(AG_SOURCE_ROWS))

        Agg_ClassifyAggregate = "MISSING IN GSTR-2B"
        Exit Function
    End If

    If hasGET And Not hasERP Then
        remarks = _
            "GET/GSTR-2B aggregate has no corresponding ERP aggregate. " & _
            "GET rows: " & CStr(getRecord(AG_SOURCE_ROWS))

        Agg_ClassifyAggregate = "MISSING IN BOOKS"
        Exit Function
    End If

    invoiceDifference = _
        CDbl(erpRecord(AG_INVOICE_VALUE)) - _
        CDbl(getRecord(AG_INVOICE_VALUE))

    taxableDifference = _
        CDbl(erpRecord(AG_TAXABLE)) - _
        CDbl(getRecord(AG_TAXABLE))

    igstDifference = _
        CDbl(erpRecord(AG_IGST)) - _
        CDbl(getRecord(AG_IGST))

    cgstDifference = _
        CDbl(erpRecord(AG_CGST)) - _
        CDbl(getRecord(AG_CGST))

    sgstDifference = _
        CDbl(erpRecord(AG_SGST)) - _
        CDbl(getRecord(AG_SGST))

    cessDifference = _
        CDbl(erpRecord(AG_CESS)) - _
        CDbl(getRecord(AG_CESS))

    If Agg_CanonicalText(erpRecord(AG_POS)) <> _
       Agg_CanonicalText(getRecord(AG_POS)) Then

        hasCriticalMismatch = True
        remarks = Agg_AddIssue( _
            remarks, _
            "Place of Supply differs: ERP=" & _
            CStr(erpRecord(AG_POS)) & _
            ", GET=" & CStr(getRecord(AG_POS)))
    End If

    If Not ignoreVendorDifference Then
        If MK_VendorNamesDiffer( _
            CStr(erpRecord(AG_VENDOR)), _
            CStr(getRecord(AG_VENDOR))) Then

            hasCriticalMismatch = True
            remarks = Agg_AddIssue( _
                remarks, "Vendor name differs")
        End If

        If CBool(erpRecord(AG_MULTI_VENDOR)) _
            Or CBool(getRecord(AG_MULTI_VENDOR)) Then

            hasCriticalMismatch = True
            remarks = Agg_AddIssue( _
                remarks, _
                "Multiple vendor names exist in the aggregate")
        End If
    End If

    If Abs(taxableDifference) > tolerance Then
        hasCriticalMismatch = True
        remarks = Agg_AddIssue(remarks, _
            "Taxable difference=" & Format$(taxableDifference, "0.00"))
    ElseIf Abs(taxableDifference) > 0.000001 Then
        withinToleranceDifference = True
    End If

    If Abs(igstDifference) > tolerance Then
        hasCriticalMismatch = True
        remarks = Agg_AddIssue(remarks, _
            "IGST difference=" & Format$(igstDifference, "0.00"))
    ElseIf Abs(igstDifference) > 0.000001 Then
        withinToleranceDifference = True
    End If

    If Abs(cgstDifference) > tolerance Then
        hasCriticalMismatch = True
        remarks = Agg_AddIssue(remarks, _
            "CGST difference=" & Format$(cgstDifference, "0.00"))
    ElseIf Abs(cgstDifference) > 0.000001 Then
        withinToleranceDifference = True
    End If

    If Abs(sgstDifference) > tolerance Then
        hasCriticalMismatch = True
        remarks = Agg_AddIssue(remarks, _
            "SGST difference=" & Format$(sgstDifference, "0.00"))
    ElseIf Abs(sgstDifference) > 0.000001 Then
        withinToleranceDifference = True
    End If

    If Abs(cessDifference) > tolerance Then
        hasCriticalMismatch = True
        remarks = Agg_AddIssue(remarks, _
            "Cess difference=" & Format$(cessDifference, "0.00"))
    ElseIf Abs(cessDifference) > 0.000001 Then
        withinToleranceDifference = True
    End If

    If Abs(invoiceDifference) > tolerance Then
        If ignoreInvoiceDifference Then
            remarks = Agg_AddIssue(remarks, _
                "Invoice value difference ignored by Control setting: " & _
                Format$(invoiceDifference, "0.00"))
        Else
            hasCriticalMismatch = True
            remarks = Agg_AddIssue(remarks, _
                "Invoice value difference=" & _
                Format$(invoiceDifference, "0.00"))
        End If

    ElseIf Abs(invoiceDifference) > 0.000001 Then
        withinToleranceDifference = True
    End If

    If hasCriticalMismatch Then
        Agg_ClassifyAggregate = "REVIEW - MISMATCH"

    Else
        Agg_ClassifyAggregate = "MATCHED AFTER AGGREGATION"

        If withinToleranceDifference Then
            remarks = Agg_AddIssue(remarks, _
                "Aggregated values match within INR tolerance of " & _
                Format$(tolerance, "0.00"))
        Else
            remarks = Agg_AddIssue(remarks, _
                "Aggregated ERP and GET values match")
        End If

        remarks = Agg_AddIssue(remarks, _
            "ERP rows=" & CStr(erpRecord(AG_ROW_COUNT)) & _
            ", GET rows=" & CStr(getRecord(AG_ROW_COUNT)))
    End If
End Function


Private Function Agg_BuildAggregateOutputRow( _
    ByVal correctedStatus As String, _
    ByVal remarks As String, _
    ByVal displayKey As String, _
    ByVal hasERP As Boolean, _
    ByVal hasGET As Boolean, _
    ByVal erpRecord As Variant, _
    ByVal getRecord As Variant) As Variant

    Dim outputData As Variant
    Dim commonRecord As Variant
    Dim recommendedAction As String
    Dim sourceRows As String
    Dim claimType As String

    ReDim outputData(0 To 33)

    If hasERP Then
        commonRecord = erpRecord
    Else
        commonRecord = getRecord
    End If

    Select Case correctedStatus

        Case "MATCHED AFTER AGGREGATION"
            recommendedAction = _
                "Remove from residual missing queue; retain aggregation evidence"

        Case "MISSING IN GSTR-2B"
            recommendedAction = _
                "Supplier follow-up and ITC eligibility review"

        Case "MISSING IN BOOKS"
            recommendedAction = _
                "Verify and post in books or document exclusion"

        Case "REVIEW - MISMATCH"
            recommendedAction = _
                "Review aggregate differences before claiming ITC"

        Case Else
            recommendedAction = _
                "Correct source data and rerun reconciliation"

    End Select

    sourceRows = _
        "ERP: " & Agg_TextFromRecord( _
            erpRecord, hasERP, AG_SOURCE_ROWS) & _
        " | GET: " & Agg_TextFromRecord( _
            getRecord, hasGET, AG_SOURCE_ROWS)

    claimType = Agg_CombineDistinctText( _
        Agg_TextFromRecord(erpRecord, hasERP, AG_CLAIM_TYPE), _
        Agg_TextFromRecord(getRecord, hasGET, AG_CLAIM_TYPE))

    outputData(0) = "Missing Records - Aggregated"
    outputData(1) = sourceRows
    outputData(2) = "Missing Records"
    outputData(3) = correctedStatus
    outputData(4) = recommendedAction
    outputData(5) = commonRecord(AG_SECTION)
    outputData(6) = commonRecord(AG_SELF)

    outputData(7) = _
        Agg_TextFromRecord(erpRecord, hasERP, AG_SUPPLIER)

    outputData(8) = _
        Agg_TextFromRecord(getRecord, hasGET, AG_SUPPLIER)

    outputData(9) = _
        Agg_TextFromRecord(erpRecord, hasERP, AG_VENDOR)

    outputData(10) = _
        Agg_TextFromRecord(getRecord, hasGET, AG_VENDOR)

    outputData(11) = _
        Agg_TextFromRecord(erpRecord, hasERP, AG_DOC_DISPLAY)

    outputData(12) = _
        Agg_TextFromRecord(getRecord, hasGET, AG_DOC_DISPLAY)

    outputData(13) = _
        Agg_ValueFromRecord(erpRecord, hasERP, AG_DOC_DATE)

    outputData(14) = _
        Agg_ValueFromRecord(getRecord, hasGET, AG_DOC_DATE)

    'Taxable
    outputData(15) = _
        Agg_NumberFromRecord(erpRecord, hasERP, AG_TAXABLE)

    outputData(16) = _
        Agg_NumberFromRecord(getRecord, hasGET, AG_TAXABLE)

    outputData(17) = outputData(15) - outputData(16)

    'IGST
    outputData(18) = _
        Agg_NumberFromRecord(erpRecord, hasERP, AG_IGST)

    outputData(19) = _
        Agg_NumberFromRecord(getRecord, hasGET, AG_IGST)

    outputData(20) = outputData(18) - outputData(19)

    'CGST
    outputData(21) = _
        Agg_NumberFromRecord(erpRecord, hasERP, AG_CGST)

    outputData(22) = _
        Agg_NumberFromRecord(getRecord, hasGET, AG_CGST)

    outputData(23) = outputData(21) - outputData(22)

    'SGST
    outputData(24) = _
        Agg_NumberFromRecord(erpRecord, hasERP, AG_SGST)

    outputData(25) = _
        Agg_NumberFromRecord(getRecord, hasGET, AG_SGST)

    outputData(26) = outputData(24) - outputData(25)

    'Cess difference
    outputData(27) = _
        Agg_NumberFromRecord(erpRecord, hasERP, AG_CESS) - _
        Agg_NumberFromRecord(getRecord, hasGET, AG_CESS)

    'Invoice value
    outputData(28) = _
        Agg_NumberFromRecord(erpRecord, hasERP, AG_INVOICE_VALUE)

    outputData(29) = _
        Agg_NumberFromRecord(getRecord, hasGET, AG_INVOICE_VALUE)

    outputData(30) = outputData(28) - outputData(29)

    outputData(31) = remarks
    outputData(32) = claimType

    outputData(33) = Agg_LimitText( _
        "Aggregation key: " & displayKey & _
        " | Source rows: " & sourceRows)

    Agg_BuildAggregateOutputRow = outputData

End Function


Private Function Agg_BuildSourceErrorRow( _
    ByVal sourceRow As Long, _
    ByVal issueDescription As String) As Variant

    Dim outputData As Variant

    ReDim outputData(0 To 33)

    outputData(0) = "Missing Records"
    outputData(1) = sourceRow
    outputData(2) = "Invalid Source Record"
    outputData(3) = "DATA ERROR"
    outputData(4) = "Correct source data and rerun"
    outputData(31) = issueDescription
    outputData(33) = "Missing Records source row " & sourceRow

    Agg_BuildSourceErrorRow = outputData

End Function


Private Function Agg_HeaderColumn( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long, _
    ByVal aliases As Variant) As Long

    Dim lastColumn As Long
    Dim columnNumber As Long
    Dim aliasValue As Variant
    Dim cellHeader As String
    Dim aliasHeader As String

    lastColumn = ws.Cells( _
        headerRow, ws.Columns.Count).End(xlToLeft).Column

    For columnNumber = 1 To lastColumn
        cellHeader = Agg_CanonicalText( _
            ws.Cells(headerRow, columnNumber).value)

        For Each aliasValue In aliases
            aliasHeader = Agg_CanonicalText(aliasValue)

            If cellHeader = aliasHeader Then
                Agg_HeaderColumn = columnNumber
                Exit Function
            End If
        Next aliasValue
    Next columnNumber
End Function


Private Function Agg_SourceRowIsBlank( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long, _
    ByVal colType As Long, _
    ByVal colSection As Long, _
    ByVal colSupplier As Long, _
    ByVal colInvoiceNo As Long, _
    ByVal colNoteNo As Long) As Boolean

    Agg_SourceRowIsBlank = _
        Len(Agg_CleanText(Agg_CellValue( _
            ws, rowNumber, colType))) = 0 _
        And Len(Agg_CleanText(Agg_CellValue( _
            ws, rowNumber, colSection))) = 0 _
        And Len(Agg_CleanText(Agg_CellValue( _
            ws, rowNumber, colSupplier))) = 0 _
        And Len(Agg_CleanText(Agg_CellValue( _
            ws, rowNumber, colInvoiceNo))) = 0 _
        And Len(Agg_CleanText(Agg_CellValue( _
            ws, rowNumber, colNoteNo))) = 0
End Function


Private Function Agg_CellValue( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long, _
    ByVal columnNumber As Long) As Variant

    If columnNumber <= 0 Then
        Agg_CellValue = Empty
    Else
        Agg_CellValue = ws.Cells( _
            rowNumber, columnNumber).Value2
    End If
End Function


Private Function Agg_LastUsedRow( _
    ByVal ws As Worksheet) As Long

    Dim lastCell As Range

    Set lastCell = ws.Cells.Find( _
        What:="*", _
        After:=ws.Range("A1"), _
        LookIn:=xlFormulas, _
        LookAt:=xlPart, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, _
        MatchCase:=False)

    If lastCell Is Nothing Then
        Agg_LastUsedRow = 1
    Else
        Agg_LastUsedRow = lastCell.Row
    End If
End Function


Private Function Agg_NormalizeGSTIN( _
    ByVal inputValue As Variant) As String

    Agg_NormalizeGSTIN = Agg_CanonicalText(inputValue)
End Function


Private Function Agg_NormalizeDocument( _
    ByVal inputValue As Variant, _
    ByVal ignoreSpecialCharacters As Boolean) As String

    If ignoreSpecialCharacters Then
        Agg_NormalizeDocument = _
            Agg_CanonicalText(inputValue)
    Else
        Agg_NormalizeDocument = _
            UCase$(Agg_CleanText(inputValue))
    End If
End Function


Private Function Agg_NormalizeReturnPeriod( _
    ByVal inputValue As Variant) As String

    Dim parsedDate As Date
    Dim rawValue As String
    Dim canonicalValue As String
    Dim yearPart As Long
    Dim monthPart As Long

    'TCS iON generally supplies Return Period as MMYYYY,
    'for example: 042026.
    '
    'The six-digit period must be checked before Agg_TryDate.
    'Otherwise VBA may treat 042026 as Excel serial number 42026
    'and incorrectly convert it to 201501.

    rawValue = Agg_CleanText(inputValue)
    canonicalValue = Agg_CanonicalText(rawValue)

    '-----------------------------------------------
    'Check YYYYMM format
    'Example: 202604
    '-----------------------------------------------
    If Len(canonicalValue) = 6 _
        And IsNumeric(canonicalValue) Then

        yearPart = CLng(Left$(canonicalValue, 4))
        monthPart = CLng(Right$(canonicalValue, 2))

        If yearPart >= 2000 _
            And yearPart <= 2100 _
            And monthPart >= 1 _
            And monthPart <= 12 Then

            Agg_NormalizeReturnPeriod = _
                CStr(yearPart) & Format$(monthPart, "00")

            Exit Function
        End If

        '-------------------------------------------
        'Check MMYYYY format
        'Example: 042026 becomes 202604
        '-------------------------------------------
        monthPart = CLng(Left$(canonicalValue, 2))
        yearPart = CLng(Right$(canonicalValue, 4))

        If yearPart >= 2000 _
            And yearPart <= 2100 _
            And monthPart >= 1 _
            And monthPart <= 12 Then

            Agg_NormalizeReturnPeriod = _
                CStr(yearPart) & Format$(monthPart, "00")

            Exit Function
        End If

    End If

    'Allow a genuine Excel date as a fallback.
    If Agg_TryDate(inputValue, parsedDate) Then

        Agg_NormalizeReturnPeriod = _
            Format$(parsedDate, "yyyymm")

        Exit Function

    End If

    'Allow text periods such as Apr-2026 or April 2026.
    If Len(rawValue) > 0 Then

        If IsDate("1-" & rawValue) Then

            Agg_NormalizeReturnPeriod = _
                Format$(CDate("1-" & rawValue), "yyyymm")

            Exit Function

        End If

    End If

    'Return the cleaned value so invalid periods are visible
    'during source-data validation.
    Agg_NormalizeReturnPeriod = canonicalValue

End Function


Private Function Agg_DateKey( _
    ByVal inputValue As Variant, _
    ByRef displayValue As Variant, _
    ByRef isValid As Boolean) As String

    Dim parsedDate As Date
    Dim rawValue As String

    If Agg_TryDate(inputValue, parsedDate) Then
        displayValue = parsedDate
        isValid = True
        Agg_DateKey = Format$(parsedDate, "yyyymmdd")
    Else
        rawValue = Agg_CleanText(inputValue)
        displayValue = rawValue
        isValid = False

        If Len(rawValue) = 0 Then
            Agg_DateKey = "NODATE"
        Else
            Agg_DateKey = _
                "INVALIDDATE" & Agg_CanonicalText(rawValue)
        End If
    End If
End Function


Private Function Agg_TryDate( _
    ByVal inputValue As Variant, _
    ByRef parsedDate As Date) As Boolean

    Dim numericValue As Double
    Dim rawValue As String
    Dim normalizedValue As String
    Dim dateParts As Variant
    Dim firstPart As Long
    Dim secondPart As Long
    Dim thirdPart As Long

    On Error GoTo InvalidDate

    If IsError(inputValue) Or IsEmpty(inputValue) Then Exit Function

    If VarType(inputValue) = vbDate Then
        parsedDate = CDate(inputValue)
        Agg_TryDate = True
        Exit Function
    End If

    If IsNumeric(inputValue) Then
        numericValue = CDbl(inputValue)

        If numericValue > 0 And numericValue < 100000 Then
            parsedDate = DateSerial(1899, 12, 30) + numericValue
            Agg_TryDate = True
            Exit Function
        End If
    End If

    rawValue = Agg_CleanText(inputValue)
    If Len(rawValue) = 0 Then Exit Function

    normalizedValue = Replace(rawValue, ".", "/")
    normalizedValue = Replace(normalizedValue, "-", "/")
    normalizedValue = Replace(normalizedValue, "\", "/")

    dateParts = Split(normalizedValue, "/")

    If UBound(dateParts) = 2 Then

        If IsNumeric(dateParts(0)) _
            And IsNumeric(dateParts(1)) _
            And IsNumeric(dateParts(2)) Then

            firstPart = CLng(dateParts(0))
            secondPart = CLng(dateParts(1))
            thirdPart = CLng(dateParts(2))

            If Len(CStr(dateParts(0))) = 4 Then
                parsedDate = DateSerial( _
                    firstPart, secondPart, thirdPart)
            Else
                parsedDate = DateSerial( _
                    thirdPart, secondPart, firstPart)
            End If

            Agg_TryDate = True
            Exit Function
        End If
    End If

    If IsDate(rawValue) Then
        parsedDate = CDate(rawValue)
        Agg_TryDate = True
    End If

    Exit Function

InvalidDate:
    Agg_TryDate = False
End Function


Private Function Agg_ToNumber( _
    ByVal inputValue As Variant) As Double

    Dim rawValue As String
    Dim isNegative As Boolean

    If IsError(inputValue) Or IsEmpty(inputValue) Then Exit Function

    If IsNumeric(inputValue) Then
        Agg_ToNumber = CDbl(inputValue)
        Exit Function
    End If

    rawValue = Agg_CleanText(inputValue)

    If Len(rawValue) = 0 Or rawValue = "-" Then Exit Function

    If Left$(rawValue, 1) = "(" _
        And Right$(rawValue, 1) = ")" Then

        isNegative = True
        rawValue = Mid$(rawValue, 2, Len(rawValue) - 2)
    End If

    rawValue = Replace(rawValue, ",", "")
    rawValue = Replace(rawValue, "?", "")
    rawValue = Replace(rawValue, "INR", "", _
        1, -1, vbTextCompare)

    If IsNumeric(rawValue) Then
        Agg_ToNumber = CDbl(rawValue)

        If isNegative Then
            Agg_ToNumber = -Agg_ToNumber
        End If
    End If
End Function


Private Function Agg_ToBoolean( _
    ByVal inputValue As Variant) As Boolean

    Select Case UCase$(Agg_CleanText(inputValue))
        Case "TRUE", "YES", "Y", "1"
            Agg_ToBoolean = True
        Case Else
            Agg_ToBoolean = False
    End Select
End Function


Private Function Agg_CleanText( _
    ByVal inputValue As Variant) As String

    Dim outputText As String

    If IsError(inputValue) Or IsEmpty(inputValue) Then Exit Function

    outputText = CStr(inputValue)
    outputText = Replace(outputText, Chr$(160), " ")
    outputText = Replace(outputText, vbCr, " ")
    outputText = Replace(outputText, vbLf, " ")
    outputText = Trim$(outputText)

    Do While InStr(outputText, "  ") > 0
        outputText = Replace(outputText, "  ", " ")
    Loop

    Agg_CleanText = outputText
End Function


Private Function Agg_CanonicalText( _
    ByVal inputValue As Variant) As String

    Dim sourceText As String
    Dim outputText As String
    Dim characterNumber As Long
    Dim currentCharacter As String

    sourceText = UCase$(Agg_CleanText(inputValue))

    For characterNumber = 1 To Len(sourceText)
        currentCharacter = Mid$( _
            sourceText, characterNumber, 1)

        If currentCharacter Like "[A-Z0-9]" Then
            outputText = outputText & currentCharacter
        End If
    Next characterNumber

    Agg_CanonicalText = outputText
End Function


Private Function Agg_AddIssue( _
    ByVal existingIssues As String, _
    ByVal newIssue As String) As String

    existingIssues = Trim$(existingIssues)
    newIssue = Trim$(newIssue)

    If Len(newIssue) = 0 Then
        Agg_AddIssue = existingIssues
        Exit Function
    End If

    If Len(existingIssues) = 0 Then
        Agg_AddIssue = newIssue

    ElseIf InStr(1, existingIssues, _
        newIssue, vbTextCompare) = 0 Then

        Agg_AddIssue = existingIssues & "; " & newIssue
    Else
        Agg_AddIssue = existingIssues
    End If
End Function


Private Function Agg_CombineDistinctText( _
    ByVal firstValue As String, _
    ByVal secondValue As String) As String

    If Len(Trim$(firstValue)) = 0 Then
        Agg_CombineDistinctText = secondValue

    ElseIf Len(Trim$(secondValue)) = 0 Then
        Agg_CombineDistinctText = firstValue

    ElseIf Agg_CanonicalText(firstValue) = _
           Agg_CanonicalText(secondValue) Then

        Agg_CombineDistinctText = firstValue
    Else
        Agg_CombineDistinctText = _
            firstValue & " | " & secondValue
    End If
End Function


Private Function Agg_AppendSourceRow( _
    ByVal existingRows As String, _
    ByVal sourceRow As Long) As String

    If Len(existingRows) = 0 Then
        Agg_AppendSourceRow = CStr(sourceRow)

    ElseIf Len(existingRows) < 30000 Then
        Agg_AppendSourceRow = _
            existingRows & ", " & CStr(sourceRow)

    Else
        Agg_AppendSourceRow = existingRows
    End If
End Function


Private Function Agg_NumberFromRecord( _
    ByVal recordData As Variant, _
    ByVal recordExists As Boolean, _
    ByVal itemIndex As Long) As Double

    If recordExists Then
        Agg_NumberFromRecord = _
            CDbl(recordData(itemIndex))
    End If
End Function


Private Function Agg_TextFromRecord( _
    ByVal recordData As Variant, _
    ByVal recordExists As Boolean, _
    ByVal itemIndex As Long) As String

    If recordExists Then
        Agg_TextFromRecord = _
            CStr(recordData(itemIndex))
    End If
End Function


Private Function Agg_ValueFromRecord( _
    ByVal recordData As Variant, _
    ByVal recordExists As Boolean, _
    ByVal itemIndex As Long) As Variant

    If recordExists Then
        Agg_ValueFromRecord = recordData(itemIndex)
    Else
        Agg_ValueFromRecord = Empty
    End If
End Function


Private Function Agg_DisplayKey( _
    ByVal recordData As Variant) As String

    Dim dateText As String

    If IsDate(recordData(AG_DOC_DATE)) Then
        dateText = Format$( _
            CDate(recordData(AG_DOC_DATE)), "dd-mmm-yyyy")
    Else
        dateText = CStr(recordData(AG_DOC_DATE))
    End If

    Agg_DisplayKey = _
        CStr(recordData(AG_SELF)) & " | " & _
        CStr(recordData(AG_SECTION)) & " | " & _
        CStr(recordData(AG_SUPPLIER)) & " | " & _
        CStr(recordData(AG_DOC_NORM)) & " | " & _
        dateText & " | " & _
        CStr(recordData(AG_PERIOD))
End Function


Private Function Agg_LimitText( _
    ByVal inputText As String) As String

    If Len(inputText) > 32000 Then
        Agg_LimitText = Left$(inputText, 32000)
    Else
        Agg_LimitText = inputText
    End If
End Function

Private Sub PopulateDocumentTypeAndRCM( _
    ByVal sourceBook As Workbook, _
    ByVal wsOutput As Worksheet)

    Dim wsMissing As Worksheet
    Dim wsTaken As Worksheet
    Dim wsPending As Worksheet

    Dim takenMap As Object
    Dim takenInfo As Variant

    Dim sourceNames As Variant
    Dim sourceReferences As Variant
    Dim sections As Variant

    Dim documentOutput() As Variant
    Dim rcmOutput() As Variant

    Dim lastOutputRow As Long
    Dim outputRowCount As Long
    Dim outputIndex As Long
    Dim sourceRow As Long

    Dim sourceName As String
    Dim sourceReference As String
    Dim section As String

    Dim documentType As String
    Dim rcmStatus As String

    Set wsMissing = _
        sourceBook.Worksheets("Missing Records")

    Set wsTaken = _
        sourceBook.Worksheets("Action Taken Records")

    Set wsPending = _
        sourceBook.Worksheets("Action Pending Records")

    Set takenMap = Extra_BuildTakenMap(wsTaken)

    'Remove values from the previous macro run.
    wsOutput.Range("AI2:AJ50000").ClearContents

    wsOutput.Range("AI1").value = "Document Type"
    wsOutput.Range("AJ1").value = "RCM Applicable"

    'Use Corrected Status column to find the last main output row.
    lastOutputRow = wsOutput.Cells( _
        wsOutput.rows.Count, 4).End(xlUp).Row

    If lastOutputRow >= 2 Then

        sourceNames = wsOutput.Range( _
            "A2:A" & lastOutputRow).Value2

        sourceReferences = wsOutput.Range( _
            "B2:B" & lastOutputRow).Value2

        sections = wsOutput.Range( _
            "F2:F" & lastOutputRow).Value2

        outputRowCount = UBound(sourceNames, 1)

        ReDim documentOutput(1 To outputRowCount, 1 To 1)
        ReDim rcmOutput(1 To outputRowCount, 1 To 1)

        For outputIndex = 1 To outputRowCount

            sourceName = SafeText( _
                sourceNames(outputIndex, 1))

            sourceReference = SafeText( _
                sourceReferences(outputIndex, 1))

            section = SafeText( _
                sections(outputIndex, 1))

            documentType = vbNullString
            rcmStatus = vbNullString

            Select Case UCase$(sourceName)

                Case "ACTION PENDING RECORDS"

                    sourceRow = _
                        Extra_FirstNumber(sourceReference)

                    If sourceRow >= 3 Then

                        documentType = Extra_ResolvePair( _
                            Extra_DocumentType( _
                                section, _
                                wsPending.Cells( _
                                    sourceRow, 52).Value2), _
                            Extra_DocumentType( _
                                section, _
                                wsPending.Cells( _
                                    sourceRow, 53).Value2), _
                            "BOA", _
                            "GSTN", _
                            Extra_DocumentType( _
                                section, vbNullString))

                        rcmStatus = Extra_ResolvePair( _
                            Extra_NormalizeRCM( _
                                wsPending.Cells( _
                                    sourceRow, 61).Value2), _
                            Extra_NormalizeRCM( _
                                wsPending.Cells( _
                                    sourceRow, 62).Value2), _
                            "BOA", _
                            "GSTN", _
                            "Not stated")

                    End If

                Case "ACTION TAKEN RECORDS"

                    If takenMap.Exists(sourceReference) Then

                        takenInfo = _
                            takenMap(sourceReference)

                        documentType = Extra_ResolvePair( _
                            Extra_DocumentType( _
                                takenInfo(0), takenInfo(1)), _
                            Extra_DocumentType( _
                                takenInfo(3), takenInfo(4)), _
                            "ERP", _
                            "GET", _
                            Extra_DocumentType( _
                                section, vbNullString))

                        rcmStatus = Extra_ResolvePair( _
                            Extra_NormalizeRCM( _
                                takenInfo(2)), _
                            Extra_NormalizeRCM( _
                                takenInfo(5)), _
                            "ERP", _
                            "GET", _
                            "Not stated")

                    End If

                Case Else

                    If InStr( _
                        1, sourceName, _
                        "Missing Records", _
                        vbTextCompare) > 0 Then

                        Extra_ResolveMissingIndicators _
                            wsMissing, _
                            sourceReference, _
                            section, _
                            documentType, _
                            rcmStatus

                    End If

            End Select

            If Len(documentType) = 0 Then

                documentType = Extra_DocumentType( _
                    section, vbNullString)

            End If

            If Len(documentType) = 0 Then
                documentType = "Other"
            End If

            If Len(rcmStatus) = 0 Then
                rcmStatus = "Not stated"
            End If

            documentOutput(outputIndex, 1) = _
                documentType

            rcmOutput(outputIndex, 1) = _
                rcmStatus

        Next outputIndex

        wsOutput.Range("AI2").Resize( _
            outputRowCount, 1).value = documentOutput

        wsOutput.Range("AJ2").Resize( _
            outputRowCount, 1).value = rcmOutput

    End If

    'Format the two new output columns.
    With wsOutput.Range("AI1:AJ1")

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(29, 35, 48)
        .WrapText = True

    End With

    wsOutput.Columns("AI:AJ").numberFormat = "General"
    wsOutput.Columns("AI:AI").columnWidth = 28
    wsOutput.Columns("AJ:AJ").columnWidth = 22

    'Include the new fields in the main output filter.
    If wsOutput.AutoFilterMode Then
        wsOutput.AutoFilterMode = False
    End If

    If lastOutputRow < 1 Then lastOutputRow = 1

    wsOutput.Range( _
        "A1:AJ" & lastOutputRow).AutoFilter

End Sub


Private Function Extra_BuildTakenMap( _
    ByVal ws As Worksheet) As Object

    Dim result As Object
    Dim recordInfo As Variant

    Dim lastRow As Long
    Dim rowNumber As Long

    Dim generatedID As String
    Dim recordType As String

    Set result = CreateObject( _
        "Scripting.Dictionary")

    result.CompareMode = vbTextCompare

    lastRow = LastUsedRow(ws)

    For rowNumber = 2 To lastRow

        If Not IsBlankRow( _
            ws, rowNumber, 1, 65) Then

            generatedID = SafeText( _
                ws.Cells(rowNumber, 6).Value2)

            If Len(generatedID) = 0 Then
                generatedID = "ROW_" & rowNumber
            End If

            If result.Exists(generatedID) Then

                recordInfo = result(generatedID)

            Else

                recordInfo = Array( _
                    vbNullString, _
                    vbNullString, _
                    vbNullString, _
                    vbNullString, _
                    vbNullString, _
                    vbNullString)

            End If

            recordType = UCase$(SafeText( _
                ws.Cells(rowNumber, 8).Value2))

            Select Case recordType

                Case "ERP"

                    recordInfo(0) = SafeText( _
                        ws.Cells(rowNumber, 9).Value2)

                    recordInfo(1) = SafeText( _
                        ws.Cells(rowNumber, 32).Value2)

                    recordInfo(2) = SafeText( _
                        ws.Cells(rowNumber, 39).Value2)

                Case "GET", "GSTN"

                    recordInfo(3) = SafeText( _
                        ws.Cells(rowNumber, 9).Value2)

                    recordInfo(4) = SafeText( _
                        ws.Cells(rowNumber, 32).Value2)

                    recordInfo(5) = SafeText( _
                        ws.Cells(rowNumber, 39).Value2)

            End Select

            result(generatedID) = recordInfo

        End If

    Next rowNumber

    Set Extra_BuildTakenMap = result

End Function


Private Sub Extra_ResolveMissingIndicators( _
    ByVal ws As Worksheet, _
    ByVal sourceReference As String, _
    ByVal fallbackSection As String, _
    ByRef documentType As String, _
    ByRef rcmStatus As String)

    Dim referenceParts As Variant
    Dim partValue As Variant
    Dim partText As String

    Dim erpRows As String
    Dim getRows As String

    Dim erpDocumentType As String
    Dim getDocumentType As String

    Dim erpRCM As String
    Dim getRCM As String

    referenceParts = Split( _
        sourceReference, "|")

    For Each partValue In referenceParts

        partText = CStr(partValue)

        If InStr( _
            1, partText, "ERP", _
            vbTextCompare) > 0 Then

            erpRows = partText

        ElseIf InStr( _
            1, partText, "GET", _
            vbTextCompare) > 0 Then

            getRows = partText

        End If

    Next partValue

    'Invalid-source rows may contain only one row number.
    If Len(erpRows) = 0 _
        And Len(getRows) = 0 Then

        erpRows = sourceReference

    End If

    erpDocumentType = Extra_MissingRowsValue( _
        ws, erpRows, False)

    getDocumentType = Extra_MissingRowsValue( _
        ws, getRows, False)

    documentType = Extra_ResolvePair( _
        erpDocumentType, _
        getDocumentType, _
        "ERP", _
        "GET", _
        Extra_DocumentType( _
            fallbackSection, vbNullString))

    erpRCM = Extra_MissingRowsValue( _
        ws, erpRows, True)

    getRCM = Extra_MissingRowsValue( _
        ws, getRows, True)

    rcmStatus = Extra_ResolvePair( _
        erpRCM, _
        getRCM, _
        "ERP", _
        "GET", _
        "Not stated")

End Sub


Private Function Extra_MissingRowsValue( _
    ByVal ws As Worksheet, _
    ByVal rowReference As String, _
    ByVal returnRCM As Boolean) As String

    Dim expression As Object
    Dim matches As Object
    Dim rowMatch As Object

    Dim lastSourceRow As Long
    Dim sourceRow As Long

    Dim currentValue As String
    Dim combinedValue As String

    If Len(Trim$(rowReference)) = 0 Then
        Exit Function
    End If

    Set expression = CreateObject( _
        "VBScript.RegExp")

    expression.Global = True
    expression.Pattern = "\d+"

    Set matches = expression.Execute( _
        rowReference)

    lastSourceRow = LastUsedRow(ws)

    For Each rowMatch In matches

        sourceRow = CLng(rowMatch.value)

        If sourceRow >= 2 _
            And sourceRow <= lastSourceRow Then

            If returnRCM Then

                currentValue = Extra_NormalizeRCM( _
                    ws.Cells( _
                        sourceRow, 35).Value2)

            Else

                currentValue = Extra_DocumentType( _
                    ws.Cells( _
                        sourceRow, 5).Value2, _
                    ws.Cells( _
                        sourceRow, 28).Value2)

            End If

            combinedValue = Extra_CombineDistinct( _
                combinedValue, currentValue)

        End If

    Next rowMatch

    Extra_MissingRowsValue = combinedValue

End Function


Private Function Extra_DocumentType( _
    ByVal sectionValue As Variant, _
    ByVal noteTypeValue As Variant) As String

    Dim sectionText As String
    Dim noteTypeText As String

    sectionText = UCase$(Trim$( _
        SafeText(sectionValue)))

    noteTypeText = UCase$( _
        AlphaNumericOnly( _
            SafeText(noteTypeValue)))

    If Len(sectionText) = 0 _
        And Len(noteTypeText) = 0 Then

        Exit Function

    End If

    If IsCDNSection(sectionText) _
        Or InStr(1, sectionText, _
                 "CREDIT", vbTextCompare) > 0 _
        Or InStr(1, sectionText, _
                 "DEBIT", vbTextCompare) > 0 Then

        If noteTypeText = "C" _
            Or noteTypeText = "CR" _
            Or noteTypeText = "CN" _
            Or InStr(1, noteTypeText, _
                     "CREDIT", vbTextCompare) > 0 Then

            Extra_DocumentType = "CN"

        ElseIf noteTypeText = "D" _
            Or noteTypeText = "DR" _
            Or noteTypeText = "DN" _
            Or InStr(1, noteTypeText, _
                     "DEBIT", vbTextCompare) > 0 Then

            Extra_DocumentType = "DN"

        Else

            Extra_DocumentType = "CN/DN"

        End If

    ElseIf sectionText = "B2B" _
        Or sectionText = "B2BA" _
        Or InStr(1, sectionText, _
                 "INVOICE", vbTextCompare) > 0 Then

        Extra_DocumentType = "Regular"

    Else

        Extra_DocumentType = "Other"

    End If

End Function


Private Function Extra_NormalizeRCM( _
    ByVal inputValue As Variant) As String

    Dim rawValue As String

    rawValue = UCase$( _
        AlphaNumericOnly( _
            SafeText(inputValue)))

    Select Case rawValue

        Case vbNullString

            Extra_NormalizeRCM = vbNullString

        Case "Y", "YES", "TRUE", "1", _
             "RCM", "APPLICABLE"

            Extra_NormalizeRCM = "Yes"

        Case "N", "NO", "FALSE", "0", _
             "NA", "NOTAPPLICABLE"

            Extra_NormalizeRCM = "No"

        Case Else

            Extra_NormalizeRCM = _
                SafeText(inputValue)

    End Select

End Function


Private Function Extra_ResolvePair( _
    ByVal firstValue As String, _
    ByVal secondValue As String, _
    ByVal firstLabel As String, _
    ByVal secondLabel As String, _
    ByVal defaultValue As String) As String

    firstValue = Trim$(firstValue)
    secondValue = Trim$(secondValue)

    If Len(firstValue) = 0 _
        And Len(secondValue) = 0 Then

        Extra_ResolvePair = defaultValue

    ElseIf Len(firstValue) = 0 Then

        Extra_ResolvePair = secondValue

    ElseIf Len(secondValue) = 0 Then

        Extra_ResolvePair = firstValue

    ElseIf StrComp( _
        firstValue, secondValue, _
        vbTextCompare) = 0 Then

        Extra_ResolvePair = firstValue

    Else

        Extra_ResolvePair = _
            firstLabel & ": " & firstValue & _
            " | " & secondLabel & ": " & secondValue

    End If

End Function


Private Function Extra_CombineDistinct( _
    ByVal existingValue As String, _
    ByVal newValue As String) As String

    Dim paddedExisting As String
    Dim paddedNew As String

    existingValue = Trim$(existingValue)
    newValue = Trim$(newValue)

    If Len(newValue) = 0 Then

        Extra_CombineDistinct = existingValue
        Exit Function

    End If

    If Len(existingValue) = 0 Then

        Extra_CombineDistinct = newValue
        Exit Function

    End If

    paddedExisting = _
        " / " & existingValue & " / "

    paddedNew = _
        " / " & newValue & " / "

    If InStr( _
        1, paddedExisting, _
        paddedNew, vbTextCompare) > 0 Then

        Extra_CombineDistinct = existingValue

    Else

        Extra_CombineDistinct = _
            existingValue & " / " & newValue

    End If

End Function


Private Function Extra_FirstNumber( _
    ByVal inputText As String) As Long

    Dim expression As Object
    Dim matches As Object

    Set expression = CreateObject( _
        "VBScript.RegExp")

    expression.Global = False
    expression.Pattern = "\d+"

    Set matches = expression.Execute( _
        inputText)

    If matches.Count > 0 Then

        Extra_FirstNumber = _
            CLng(matches(0).value)

    End If

End Function






'===========================================================
' SAP/GSTR-2B audit output. One audit row per main output row.
' Uses the same aggregated records and exact key as matching.
' Return period is deliberately blank: it is not in the SAP key.
'===========================================================
Private Sub ClearSAPAggregationAudit(ByVal ws As Worksheet)
    Dim auditLastRow As Long
    auditLastRow = LastUsedRow(ws)
    If auditLastRow < 2 Then auditLastRow = 2
    ws.Range("AL2:BI" & auditLastRow).ClearContents
End Sub

Private Function SAPAuditRecord( _
    ByVal sapRecord As Variant, _
    ByVal gstRecord As Variant, _
    ByVal hasSAP As Boolean, _
    ByVal hasGST As Boolean, _
    ByVal matchingKey As String, _
    ByVal statusText As String, _
    ByVal basisText As String) As Variant

    Dim audit(1 To 24) As Variant
    Dim commonRecord As Variant
    Dim remarks As String

    If hasSAP Then
        commonRecord = sapRecord
    Else
        commonRecord = gstRecord
    End If

    audit(1) = statusText
    audit(2) = commonRecord(R_SELF_GSTIN)
    audit(3) = commonRecord(R_SECTION)
    audit(4) = commonRecord(R_SUPPLIER_GSTIN)
    audit(5) = AlphaNumericOnly(CStr(commonRecord(R_DOC_NO)))
    If CDbl(commonRecord(R_DOC_DATE)) > 0 Then
        audit(6) = CDate(commonRecord(R_DOC_DATE))
    End If
    audit(7) = vbNullString
    audit(8) = commonRecord(R_VENDOR)
    If hasSAP And hasGST Then
        'One clean name when both sides are the same vendor
        '(spelling / punctuation / Pvt-Private differences are ignored).
        audit(8) = MK_AuditVendor( _
            CStr(sapRecord(R_VENDOR)), CStr(gstRecord(R_VENDOR)), _
            CStr(sapRecord(R_SUPPLIER_GSTIN)), _
            CStr(gstRecord(R_SUPPLIER_GSTIN)))
    End If
    audit(9) = sapRecord(LR_ROW_COUNT)
    audit(10) = gstRecord(LR_ROW_COUNT)
    audit(11) = LocalRecordText(sapRecord, LR_SOURCE_ROWS)
    audit(12) = LocalRecordText(gstRecord, LR_SOURCE_ROWS)
    audit(13) = CDbl(sapRecord(R_INVOICE_VALUE))
    audit(14) = CDbl(gstRecord(R_INVOICE_VALUE))
    audit(15) = audit(13) - audit(14)
    audit(16) = CDbl(sapRecord(R_TAXABLE))
    audit(17) = CDbl(gstRecord(R_TAXABLE))
    audit(18) = audit(16) - audit(17)
    audit(19) = CDbl(sapRecord(R_IGST)) - CDbl(gstRecord(R_IGST))
    audit(20) = CDbl(sapRecord(R_CGST)) - CDbl(gstRecord(R_CGST))
    audit(21) = CDbl(sapRecord(R_SGST)) - CDbl(gstRecord(R_SGST))
    audit(22) = CDbl(sapRecord(R_CESS)) - CDbl(gstRecord(R_CESS))
    audit(23) = matchingKey

    If hasSAP And hasGST Then
        remarks = basisText
    ElseIf hasSAP Then
        remarks = "SAP aggregate has no corresponding GSTR-2B aggregate. " & basisText
    Else
        remarks = "GSTR-2B aggregate has no corresponding SAP aggregate. " & basisText
    End If
    remarks = AddText(remarks, _
        "Key: Self GSTIN | Section | Supplier GSTIN | normalized document | exact date serial")
    remarks = AddText(remarks, _
        "Return period is not part of this matching key; audit period is not populated")
    If hasSAP And NormalizeText(CStr(sapRecord(R_SECTION))) = "B2B" Then
        If CLng(sapRecord(LR_ROW_COUNT)) > 1 Then
            remarks = AddText(remarks, _
                "SAP B2B: largest absolute taxable/invoice value retained; taxes summed")
        End If
    End If
    If hasSAP And hasGST Then
        If MK_VendorCanon(CStr(sapRecord(R_VENDOR))) <> _
           MK_VendorCanon(CStr(gstRecord(R_VENDOR))) Then
            remarks = AddText(remarks, _
                "Vendor name differs (SAP: " & CStr(sapRecord(R_VENDOR)) & _
                " | GSTR-2B: " & CStr(gstRecord(R_VENDOR)) & ")")
        End If
    End If
    audit(24) = remarks
    SAPAuditRecord = audit
End Function

Private Sub WriteSAPAggregationAudit( _
    ByVal ws As Worksheet, _
    ByVal auditRows As Collection)

    Dim headers As Variant
    Dim values() As Variant
    Dim item As Variant
    Dim rowNumber As Long
    Dim columnNumber As Long

    headers = Array( _
        "Audit Status", "Audit Self GSTIN", "Audit Section", _
        "Audit Supplier GSTIN", "Audit Document No", "Audit Document Date", _
        "Audit Return Period", "Audit Vendor", "SAP Row Count", _
        "GSTR-2B Row Count", "SAP Source Rows", "GSTR-2B Source Rows", _
        "Audit Invoice Value - SAP", "Audit Invoice Value - GSTR-2B", _
        "Audit Invoice Value Diff", "Audit Taxable - SAP", _
        "Audit Taxable - GSTR-2B", "Audit Taxable Diff", "Audit IGST Diff", _
        "Audit CGST Diff", "Audit SGST Diff", "Audit Cess Diff", _
        "Aggregation Key", "Aggregation Remarks")

    ClearSAPAggregationAudit ws
    For columnNumber = 0 To UBound(headers)
        ws.Cells(1, 38 + columnNumber).Value2 = headers(columnNumber)
    Next columnNumber

    'Preserve long GSTINs, document numbers and source row lists as text.
    ws.Columns("AM:AP").numberFormat = "@"
    ws.Columns("AR:AS").numberFormat = "@"
    ws.Columns("AV:AW").numberFormat = "@"
    ws.Columns("BH:BI").numberFormat = "@"
    ws.Columns("AQ:AQ").numberFormat = "dd-mmm-yyyy"
    ws.Columns("AT:AU").numberFormat = "0"
    ws.Columns("AX:BG").numberFormat = "#,##0.00;[Red](#,##0.00);-"

    If auditRows.Count > 0 Then
        ReDim values(1 To auditRows.Count, 1 To 24)
        For rowNumber = 1 To auditRows.Count
            item = auditRows(rowNumber)
            For columnNumber = 1 To 24
                values(rowNumber, columnNumber) = item(columnNumber)
            Next columnNumber
        Next rowNumber
        ws.Range("AL2").Resize(auditRows.Count, 24).value = values
    End If

    With ws.Range("AL1:BI1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(29, 35, 48)
        .WrapText = True
    End With
    ws.Columns("AL:BG").columnWidth = 20
    ws.Columns("BH:BH").columnWidth = 65
    ws.Columns("BI:BI").columnWidth = 85
    ws.Range("BH1:BI" & CStr(auditRows.Count + 1)).WrapText = True
End Sub



'===========================================================
' Staged SAP matching. Exact keys are reserved before relaxed
' passes. Relaxed passes require the same recipient, supplier,
' section, document type, RCM and compatible signed amounts.
' Mutual best candidates and a margin on BOTH sides prevent
' arbitrary selection among equally plausible invoices.
'===========================================================
Private Function SAPNewDictionary() As Object
    Set SAPNewDictionary = CreateObject("Scripting.Dictionary")
    SAPNewDictionary.CompareMode = vbTextCompare
End Function

Private Function SAPFuzzySettings() As Worksheet
    Dim ws As Worksheet, labels As Variant, defaults As Variant
    Dim i As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("SAP_Match_Settings")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.name = "SAP_Match_Settings"
    End If
    labels = Array("Enable additional matching", "Exact document date window (days)", _
        "Fuzzy/normalized date window (days)", "Minimum fuzzy similarity (0-100)", _
        "Minimum candidate score gap", "Enable leading-zero normalization", _
        "Enable digits-only candidates", "Enable fuzzy document candidates", _
        "Enable amount/date-only candidates", "Amount/date-only window (days)", _
        "Maximum candidate comparisons per block", _
        "Reco period start date (optional)", "Reco period end date (optional)")
    defaults = Array(True, 31, 31, 80, 5, True, True, True, True, 3, 250000, "", "")
    ws.Cells(1, 1).value = "SAP additional matching setting"
    ws.Cells(1, 2).value = "Value"
    For i = 0 To UBound(labels)
        ws.Cells(i + 2, 1).value = labels(i)
        If Len(SafeText(ws.Cells(i + 2, 2).Value2)) = 0 Then
            ws.Cells(i + 2, 2).value = defaults(i)
        End If
    Next i
    ws.Columns("A:A").columnWidth = 51
    ws.Columns("B:B").columnWidth = 18
    ws.Range("D1").value = "Digits-only, leading-zero, fuzzy and amount-only pairs require review."
    ws.Range("D2").value = "Exact recipient/supplier GSTIN, section, document type and RCM are mandatory."
    ws.Range("D3").value = "Amounts use Control!B10; invoice-value setting uses Control!B13."
    ws.Range("D4").value = "Ambiguous candidates stay missing. Settings persist between runs."
    ws.Range("D5").value = "Oversized candidate blocks are skipped; see status bar during matching."
    Set SAPFuzzySettings = ws
End Function

Private Function SAPMatchBlock(ByVal rec As Variant) As String
    If Len(CStr(rec(R_ISSUE))) > 0 Then Exit Function
    If Not IsValidGSTIN(CStr(rec(R_SELF_GSTIN))) Then Exit Function
    If Not IsValidGSTIN(CStr(rec(R_SUPPLIER_GSTIN))) Then Exit Function
    If CDbl(rec(R_DOC_DATE)) <= 0 Then Exit Function
    SAPMatchBlock = NormalizeGSTIN(CStr(rec(R_SELF_GSTIN))) & "|" & _
        NormalizeGSTIN(CStr(rec(R_SUPPLIER_GSTIN))) & "|" & _
        NormalizeText(CStr(rec(R_SECTION))) & "|" & _
        NormalizeText(CStr(rec(LR_DOC_TYPE)))
End Function

Private Function SAPAmountsAgree(ByVal a As Variant, ByVal b As Variant, _
    ByVal tolerance As Double, ByVal ignoreInvoice As Boolean) As Boolean
    Dim alt As Variant
    If SAPAmountsAgreeCore(a, b, tolerance, ignoreInvoice) Then
        SAPAmountsAgree = True
        Exit Function
    End If
    If CLng(a(LR_ROW_COUNT)) > 1 Then
        alt = a
        alt(R_TAXABLE) = a(LR_SUM_TAXABLE)
        alt(R_INVOICE_VALUE) = a(LR_SUM_INVOICE)
        SAPAmountsAgree = SAPAmountsAgreeCore(alt, b, tolerance, ignoreInvoice)
    End If
End Function

Private Function SAPAmountsAgreeCore(ByVal a As Variant, ByVal b As Variant, _
    ByVal tolerance As Double, ByVal ignoreInvoice As Boolean) As Boolean
    Dim i As Long
    For i = R_TAXABLE To R_CESS
        'Opposite signs cannot be hidden by an amount tolerance.
        If CDbl(a(i)) * CDbl(b(i)) < 0 Then Exit Function
        If Abs(CDbl(a(i)) - CDbl(b(i))) > tolerance Then Exit Function
    Next i
    If Not ignoreInvoice Then
        If CDbl(a(R_INVOICE_VALUE)) * CDbl(b(R_INVOICE_VALUE)) < 0 Then Exit Function
        If Abs(CDbl(a(R_INVOICE_VALUE)) - CDbl(b(R_INVOICE_VALUE))) > tolerance Then Exit Function
    End If
    SAPAmountsAgreeCore = True
End Function

Private Function SAPZeroNormalized(ByVal value As String) As String
    Dim i As Long, ch As String, run As String, result As String
    value = AlphaNumericOnly(value)
    For i = 1 To Len(value) + 1
        ch = Mid$(value, i, 1)
        If Len(ch) > 0 And ch Like "#" Then
            run = run & ch
        Else
            Do While Len(run) > 1 And Left$(run, 1) = "0"
                run = Mid$(run, 2)
            Loop
            result = result & run & ch
            run = vbNullString
        End If
    Next i
    SAPZeroNormalized = result
End Function

Private Function SAPDocSimilarity(ByVal a As String, ByVal b As String) As Double
    Dim previous() As Long, current() As Long
    Dim i As Long, j As Long, cost As Long, best As Long, maxLen As Long
    a = AlphaNumericOnly(a): b = AlphaNumericOnly(b)
    maxLen = Len(a): If Len(b) > maxLen Then maxLen = Len(b)
    If maxLen = 0 Then Exit Function
    If a = b Then SAPDocSimilarity = 100#: Exit Function
    'Bound long malformed identifiers rather than allocating unbounded work.
    If maxLen > 256 Then Exit Function
    ReDim previous(0 To Len(b)): ReDim current(0 To Len(b))
    For j = 0 To Len(b): previous(j) = j: Next j
    For i = 1 To Len(a)
        current(0) = i
        For j = 1 To Len(b)
            cost = 1
            If Mid$(a, i, 1) = Mid$(b, j, 1) Then cost = 0
            best = previous(j) + 1
            If current(j - 1) + 1 < best Then best = current(j - 1) + 1
            If previous(j - 1) + cost < best Then best = previous(j - 1) + cost
            current(j) = best
        Next j
        For j = 0 To Len(b): previous(j) = current(j): Next j
    Next i
    SAPDocSimilarity = 100# * (1# - CDbl(previous(Len(b))) / CDbl(maxLen))
End Function

Private Function SAPCandidateScore(ByVal a As Variant, ByVal b As Variant, _
    ByVal stage As Long, ByVal ws As Worksheet, ByVal dateTolerance As Long, _
    ByRef similarity As Double) As Double
    Dim da As String, db As String, gap As Long, window As Long
    Dim minSimilarity As Double, fa As String, fb As String
    Dim shortDoc As String, longDoc As String
    SAPCandidateScore = -1#
    If Not SAPRcmCompatible(CStr(a(LR_RCM)), CStr(b(LR_RCM))) Then Exit Function
    da = AlphaNumericOnly(CStr(a(R_DOC_NO)))
    db = AlphaNumericOnly(CStr(b(R_DOC_NO)))
    If Len(da) = 0 Or Len(db) = 0 Then Exit Function
    gap = Abs(CLng(a(R_DOC_DATE)) - CLng(b(R_DOC_DATE)))
    window = Abs(CLng(ToNumber(ws.Range("B4").Value2)))
    similarity = SAPDocSimilarity(da, db)
    Select Case stage
        Case 1
            window = Abs(CLng(ToNumber(ws.Range("B3").Value2)))
            If dateTolerance > window Then window = dateTolerance
            If da <> db Then Exit Function
        Case 2
            If Not ToBoolean(ws.Range("B7").Value2, True) Then Exit Function
            If da = db Then Exit Function
            If SAPZeroNormalized(da) <> SAPZeroNormalized(db) Then
                If SAPZeroRunNorm(CStr(a(R_DOC_NO))) <> SAPZeroRunNorm(CStr(b(R_DOC_NO))) Then Exit Function
            End If
        Case 3
            If Not ToBoolean(ws.Range("B8").Value2, True) Then Exit Function
            If da = db Then Exit Function
            If Len(DigitsOnly(da)) < 3 Then Exit Function
            If DigitsOnly(da) <> DigitsOnly(db) Then Exit Function
        Case 4
            If Not ToBoolean(ws.Range("B9").Value2, True) Then Exit Function
            If da = db Then Exit Function
            If SAPConfusableNorm(da) <> SAPConfusableNorm(db) Then
                If Len(da) < 5 Or Len(db) < 5 Then Exit Function
                minSimilarity = ToNumber(ws.Range("B5").Value2)
                If minSimilarity < 50 Or minSimilarity > 100 Then
                    Err.Raise vbObjectError + 3201, , "SAP_Match_Settings!B5 must be between 50 and 100."
                End If
                If similarity < minSimilarity Then Exit Function
            End If
        Case 5
            If Not ToBoolean(ws.Range("B9").Value2, True) Then Exit Function
            If da = db Then Exit Function
            fa = SAPStripFY(da): fb = SAPStripFY(db)
            If Len(fa) = 0 Or Len(fb) = 0 Then Exit Function
            If SAPZeroNormalized(fa) <> SAPZeroNormalized(fb) Then Exit Function
        Case 6
            If Not ToBoolean(ws.Range("B9").Value2, True) Then Exit Function
            If da = db Then Exit Function
            If Len(da) <= Len(db) Then
                shortDoc = da: longDoc = db
            Else
                shortDoc = db: longDoc = da
            End If
            If Len(shortDoc) < 2 Or Len(longDoc) - Len(shortDoc) > 10 Then Exit Function
            If Len(DigitsOnly(shortDoc)) <> Len(shortDoc) Then Exit Function
            If Right$(longDoc, Len(shortDoc)) <> shortDoc Then Exit Function
        Case 7
            If Not ToBoolean(ws.Range("B10").Value2, True) Then Exit Function
            window = Abs(CLng(ToNumber(ws.Range("B11").Value2)))
    End Select
    If gap > window Then Exit Function
    SAPCandidateScore = 0.8 * similarity + 20# * (1# - CDbl(gap) / CDbl(window + 1))
End Function

'---------------- added helpers ----------------

Private Function SAPRcmCompatible(ByVal x As String, ByVal y As String) As Boolean
    Dim ux As String, uy As String
    ux = UCase$(Trim$(x)): uy = UCase$(Trim$(y))
    If Len(ux) = 0 Or Len(uy) = 0 Or InStr(ux, "NOT STATED") > 0 Or InStr(uy, "NOT STATED") > 0 Then
        SAPRcmCompatible = True
    Else
        SAPRcmCompatible = (AlphaNumericOnly(ux) = AlphaNumericOnly(uy))
    End If
End Function

Private Function SAPZeroRunNorm(ByVal value As String) As String
    'Separator-aware: strips leading zeros of each digit run BEFORE separators are removed.
    Dim i As Long, ch As String, run As String, result As String
    value = UCase$(Trim$(value))
    For i = 1 To Len(value) + 1
        ch = Mid$(value, i, 1)
        If Len(ch) > 0 And ch Like "#" Then
            run = run & ch
        Else
            Do While Len(run) > 1 And Left$(run, 1) = "0"
                run = Mid$(run, 2)
            Loop
            result = result & run
            run = vbNullString
            If Len(ch) > 0 Then
                If ch Like "[A-Z]" Then result = result & ch
            End If
        End If
    Next i
    SAPZeroRunNorm = result
End Function

Private Function SAPConfusableNorm(ByVal s As String) As String
    Dim i As Long, ch As String, result As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case ch
            Case "O", "Q", "D": ch = "0"
            Case "I", "L": ch = "1"
            Case "S": ch = "5"
            Case "B": ch = "8"
            Case "Z": ch = "2"
        End Select
        result = result & ch
    Next i
    SAPConfusableNorm = result
End Function

Private Function SAPStripFY(ByVal s As String) As String
    'Removes financial-year tokens: 2526, 202526, 20252026 (second year = first + 1).
    Dim i As Long, a As Long, b As Long, done As Boolean
    s = AlphaNumericOnly(s)
    i = 1
    Do While i <= Len(s) - 3
        done = False
        If i <= Len(s) - 7 Then
            If Mid$(s, i, 8) Like "20##20##" Then
                a = CLng(Mid$(s, i + 2, 2)): b = CLng(Mid$(s, i + 6, 2))
                If b = a + 1 Then s = Left$(s, i - 1) & Mid$(s, i + 8): done = True
            End If
        End If
        If Not done And i <= Len(s) - 5 Then
            If Mid$(s, i, 6) Like "20####" Then
                a = CLng(Mid$(s, i + 2, 2)): b = CLng(Mid$(s, i + 4, 2))
                If b = a + 1 Then s = Left$(s, i - 1) & Mid$(s, i + 6): done = True
            End If
        End If
        If Not done Then
            If Mid$(s, i, 4) Like "####" Then
                a = CLng(Mid$(s, i, 2)): b = CLng(Mid$(s, i + 2, 2))
                If b = a + 1 And a >= 15 And a <= 40 Then s = Left$(s, i - 1) & Mid$(s, i + 4): done = True
            End If
        End If
        If Not done Then i = i + 1
    Loop
    SAPStripFY = s
End Function

Private Function vendorKey(ByVal s As String) As String
    'Token based key (modRecoMatchKeys). The old version removed the
    'letters "AND"/"THE" from inside words (BRANDON -> BRON).
    vendorKey = MK_VendorCanon(s)
End Function

Private Function DateMonthToken(ByVal s As String) As String
    Dim p As Long
    If IsNumeric(s) Then
        DateMonthToken = s
        Exit Function
    End If
    p = InStr(1, "JANFEBMARAPRMAYJUNJULAUGSEPOCTNOVDEC", UCase$(Left$(Trim$(s), 3)))
    If p > 0 And Len(Trim$(s)) >= 3 And ((p - 1) Mod 3) = 0 Then
        DateMonthToken = CStr((p - 1) \ 3 + 1)
    Else
        DateMonthToken = s
    End If
End Function

Private Function SAPAltDocs(ByVal ws As Worksheet, ByVal rowNumber As Long, _
    ByVal primaryDoc As String) As String
    Dim cols As Variant, c As Variant, v As String, k As String, result As String
    cols = Array(SAP_DOC_NO, SAP_RAW_VENDOR_INVOICE, SAP_RAW_VENDOR_BILL, SAP_RAW_INVOICE_NO)
    For Each c In cols
        v = SafeText(ws.Cells(rowNumber, CLng(c)).Value2)
        k = AlphaNumericOnly(v)
        If Len(k) > 0 And k <> AlphaNumericOnly(primaryDoc) Then
            If InStr(1, "~" & result & "~", "~" & v & "~", vbTextCompare) = 0 Then
                If Len(result) > 0 Then result = result & "~"
                result = result & v
            End If
        End If
    Next c
    SAPAltDocs = result
End Function

Private Sub SAPBuildLookups(ByVal ws As Worksheet, ByVal lastRow As Long)
    Dim r As Long, nm As String, gs As String, st As String, sg As String
    Set gVendorGSTIN = SAPNewDictionary()
    Set gSelfGSTINMap = SAPNewDictionary()
    Set gAltNotes = SAPNewDictionary()
    For r = 2 To lastRow
        gs = NormalizeGSTIN(SafeText(ws.Cells(r, SAP_SUPPLIER_GSTIN).Value2))
        If Len(gs) = 0 Then gs = NormalizeGSTIN(SafeText(ws.Cells(r, SAP_RAW_SUPPLIER_GSTIN).Value2))
        nm = vendorKey(SafeText(ws.Cells(r, SAP_VENDOR).Value2))
        If Len(nm) = 0 Then nm = vendorKey(SafeText(ws.Cells(r, SAP_RAW_VENDOR).Value2))
        If IsValidGSTIN(gs) And Len(nm) > 0 Then
            If Not gVendorGSTIN.Exists(nm) Then
                gVendorGSTIN.Add nm, gs
            ElseIf CStr(gVendorGSTIN(nm)) <> gs Then
                gVendorGSTIN(nm) = "#AMBIGUOUS"
            End If
        End If
        sg = NormalizeGSTIN(SafeText(ws.Cells(r, SAP_SELF_GSTIN).Value2))
        If IsValidGSTIN(sg) Then
            st = UCase$(SafeText(ws.Cells(r, SAP_STATE).Value2)) & "|" & _
                 UCase$(SafeText(ws.Cells(r, SAP_LOCATION).Value2))
            If Not gSelfGSTINMap.Exists(st) Then
                gSelfGSTINMap.Add st, sg
            ElseIf CStr(gSelfGSTINMap(st)) <> sg Then
                gSelfGSTINMap(st) = "#AMBIGUOUS"
            End If
        End If
    Next r
End Sub

'Vendor name -> GSTIN pairs are also learnt from the GSTR-2B dump, so a
'SAP row that has a vendor name but no GSTIN can take the GSTIN the
'portal shows for that vendor (spelling differences are tolerated).
Private Sub SAPLearnVendorGSTINFromGST(ByVal wsGST As Worksheet)
    Dim r As Long, lastGst As Long, nm As String, gs As String
    If gVendorGSTIN Is Nothing Then Exit Sub
    lastGst = LastUsedRow(wsGST)
    For r = 2 To lastGst
        gs = NormalizeGSTIN(SafeText(wsGST.Cells(r, GST_SUPPLIER_GSTIN).Value2))
        nm = vendorKey(SafeText(wsGST.Cells(r, GST_VENDOR).Value2))
        If IsValidGSTIN(gs) And Len(nm) > 0 Then
            If Not gVendorGSTIN.Exists(nm) Then
                gVendorGSTIN.Add nm, gs
            ElseIf CStr(gVendorGSTIN(nm)) <> gs Then
                gVendorGSTIN(nm) = "#AMBIGUOUS"
            End If
        End If
    Next r
End Sub

Private Function SAPLookupSelfGSTIN(ByVal stateText As String, ByVal locationText As String, _
    ByVal fallbackGSTIN As String) As String
    Dim st As String
    SAPLookupSelfGSTIN = fallbackGSTIN
    If gSelfGSTINMap Is Nothing Then Exit Function
    st = UCase$(stateText) & "|" & UCase$(locationText)
    If gSelfGSTINMap.Exists(st) Then
        If CStr(gSelfGSTINMap(st)) <> "#AMBIGUOUS" Then SAPLookupSelfGSTIN = CStr(gSelfGSTINMap(st))
    End If
End Function

Private Sub SAPRekeyAlternateDocs( _
    ByVal sapData As Object, _
    ByVal gstData As Object)

    Dim k As Variant
    Dim rec As Variant
    Dim tmp As Variant
    Dim alts As Variant
    Dim i As Long
    Dim newKey As String
    Dim moves As Collection
    Dim mv As Variant

    Set moves = New Collection

    For Each k In sapData.keys

        If Not gstData.Exists(CStr(k)) Then

            rec = sapData(CStr(k))

            'Allow alternate document matching for both single-line
            'and aggregated SAP invoices.
            If Len(CStr(rec(LR_ALT_DOCS))) > 0 Then

                alts = Split(CStr(rec(LR_ALT_DOCS)), "~")

                For i = 0 To UBound(alts)

                    tmp = rec
                    tmp(R_DOC_NO) = CStr(alts(i))

                    newKey = LocalRecoKey(tmp)

                    If gstData.Exists(newKey) And _
                       Not sapData.Exists(newKey) Then

                        moves.Add Array( _
                            CStr(k), _
                            newKey, _
                            CStr(alts(i)))

                        Exit For

                    End If

                Next i

            End If

        End If

    Next k

    For Each mv In moves

        rec = sapData(CStr(mv(0)))
        rec(R_DOC_NO) = CStr(mv(2))

        sapData.Remove CStr(mv(0))
        sapData.Add CStr(mv(1)), rec

        gAltNotes("R" & CStr(rec(R_SOURCE_ROW))) = _
            "SAP document no taken from an alternate column: " & _
            CStr(mv(2))

    Next mv

End Sub

Private Function SAPChooseAggregation(ByVal a As Variant, ByVal b As Variant, _
    ByRef note As String) As Variant
    Dim alt As Variant, dMax As Double, dSum As Double
    SAPChooseAggregation = a
    If CLng(a(LR_ROW_COUNT)) <= 1 Then Exit Function
    If NormalizeText(CStr(a(R_SECTION))) <> "B2B" Then Exit Function
    dMax = Abs(CDbl(a(R_TAXABLE)) - CDbl(b(R_TAXABLE)))
    dSum = Abs(CDbl(a(LR_SUM_TAXABLE)) - CDbl(b(R_TAXABLE)))
    If dSum + 0.005 < dMax Then
        alt = a
        alt(R_TAXABLE) = a(LR_SUM_TAXABLE)
        alt(R_INVOICE_VALUE) = a(LR_SUM_INVOICE)
        SAPChooseAggregation = alt
        note = "SAP lines summed: the sum agrees better with GSTR-2B than the largest-line rule."
    End If
End Function

Private Function SAPOutsidePeriod(ByVal ws As Worksheet, ByVal docDate As Double) As Boolean
    Dim d1 As Double, d2 As Double
    If docDate <= 0 Then Exit Function
    d1 = ToNumber(ws.Range("B13").Value2)
    d2 = ToNumber(ws.Range("B14").Value2)
    If d1 > 0 And docDate < d1 Then SAPOutsidePeriod = True
    If d2 > 0 And docDate > d2 Then SAPOutsidePeriod = True
End Function

'---------------- end added helpers ----------------

Private Sub SAPOffer(ByVal scores As Object, ByVal key As String, _
    ByVal candidate As String, ByVal score As Double, ByVal similarity As Double)
    Dim v As Variant
    If Not scores.Exists(key) Then
        scores.Add key, Array(candidate, score, -1#, similarity)
    Else
        v = scores(key)
        If score > CDbl(v(1)) Then
            v(2) = v(1): v(1) = score: v(0) = candidate: v(3) = similarity
        ElseIf score > CDbl(v(2)) Then
            v(2) = score
        End If
        scores(key) = v
    End If
End Sub

Private Sub SAPBuildPairs(ByVal sap As Object, ByVal gst As Object, _
    ByRef pairs As Object, ByRef usedGST As Object, ByRef evidence As Object, _
    ByVal ws As Worksheet, ByVal tolerance As Double, _
    ByVal ignoreInvoice As Boolean, ByVal dateTolerance As Long)
    Dim sk As Variant, gk As Variant, block As String, stage As Long
    Dim buckets As Object, members As Collection, bs As Object, gs As Object
    Dim a As Variant, b As Variant, offer As Variant, reverse As Variant
    Dim score As Double, similarity As Double, margin As Double
    Dim cap As Double, names As Variant, detail As String
    Dim blockSizes As Object, skipped As Object
    Set pairs = SAPNewDictionary(): Set usedGST = SAPNewDictionary()
    Set evidence = SAPNewDictionary(): Set buckets = SAPNewDictionary()
    Set blockSizes = SAPNewDictionary(): Set skipped = SAPNewDictionary()
    'Reserve exact pairs globally so relaxed matching cannot steal them.
    For Each sk In sap.keys
        If gst.Exists(CStr(sk)) Then
            pairs.Add CStr(sk), CStr(sk): usedGST.Add CStr(sk), True
        End If
    Next sk
    If Not ToBoolean(ws.Range("B2").Value2, True) Then Exit Sub
    margin = ToNumber(ws.Range("B6").Value2)
    If margin <= 0 Or margin > 100 Then
        Err.Raise vbObjectError + 3202, , "SAP_Match_Settings!B6 must be greater than 0 and at most 100."
    End If
    cap = ToNumber(ws.Range("B12").Value2)
    If cap < 1 Then Err.Raise vbObjectError + 3203, , "SAP_Match_Settings!B12 must be positive."
    For Each gk In gst.keys
        If Not usedGST.Exists(CStr(gk)) Then
            b = gst(CStr(gk)): block = SAPMatchBlock(b)
            If Len(block) > 0 Then
                If Not buckets.Exists(block) Then
                    Set members = New Collection: buckets.Add block, members
                End If
                Set members = buckets(block): members.Add CStr(gk)
            End If
        End If
    Next gk
    For Each sk In sap.keys
        If Not pairs.Exists(CStr(sk)) Then
            a = sap(CStr(sk)): block = SAPMatchBlock(a)
            If Len(block) > 0 Then
                If Not blockSizes.Exists(block) Then blockSizes.Add block, 0&
                blockSizes(block) = CLng(blockSizes(block)) + 1
            End If
        End If
    Next sk
    For Each sk In blockSizes.keys
        If buckets.Exists(CStr(sk)) Then
            Set members = buckets(CStr(sk))
            If CDbl(blockSizes(sk)) * CDbl(members.Count) > cap Then skipped.Add CStr(sk), True
        End If
    Next sk
    names = Array("", "Same document / date tolerance", "Leading-zero normalized document", _
        "Digits-only document", "Fuzzy document (Levenshtein / look-alike characters)", _
        "Financial-year token removed", "Prefix/suffix-trimmed document", "Amount/date-only candidate")
    For stage = 1 To 7
        Application.StatusBar = "SAP matching pass " & stage & "/7: " & names(stage)
        Set bs = SAPNewDictionary(): Set gs = SAPNewDictionary()
        For Each sk In sap.keys
            If Not pairs.Exists(CStr(sk)) Then
                a = sap(CStr(sk)): block = SAPMatchBlock(a)
                If Len(block) > 0 And Not skipped.Exists(block) Then
                    If buckets.Exists(block) Then
                        Set members = buckets(block)
                        For Each gk In members
                            If Not usedGST.Exists(CStr(gk)) Then
                                b = gst(CStr(gk))
                                If SAPAmountsAgree(a, b, tolerance, ignoreInvoice) Then
                                    score = SAPCandidateScore(a, b, stage, ws, dateTolerance, similarity)
                                    If score >= 0 Then
                                        SAPOffer bs, CStr(sk), CStr(gk), score, similarity
                                        SAPOffer gs, CStr(gk), CStr(sk), score, similarity
                                    End If
                                End If
                            End If
                        Next gk
                    End If
                End If
            End If
        Next sk
        'Offers are computed before any assignment in this pass.
        For Each sk In bs.keys
            offer = bs(sk): gk = CStr(offer(0)): reverse = gs(gk)
            If CStr(reverse(0)) = CStr(sk) Then
                If CDbl(offer(1)) - CDbl(offer(2)) >= margin And _
                   CDbl(reverse(1)) - CDbl(reverse(2)) >= margin Then
                    pairs.Add CStr(sk), CStr(gk): usedGST.Add CStr(gk), True
                    detail = names(stage) & "; document similarity=" & Format$(offer(3), "0.0") & _
                        "%; candidate score=" & Format$(offer(1), "0.0") & _
                        "; mutual unique best; minimum gap=" & Format$(margin, "0.0")
                    detail = detail & "; SAP runner-up score=" & Format$(offer(2), "0.0") & _
                        "; GSTR-2B runner-up score=" & Format$(reverse(2), "0.0")
                    evidence(CStr(sk)) = Array(stage, detail)
                End If
            End If
        Next sk
        For Each sk In bs.keys
            If Not pairs.Exists(CStr(sk)) Then
                offer = bs(sk)
                evidence(CStr(sk)) = Array(-1, "Unresolved candidate: " & names(stage) & _
                    "; portal key=" & CStr(offer(0)) & "; best score=" & Format$(offer(1), "0.0") & _
                    "; runner-up=" & Format$(offer(2), "0.0") & _
                    "; mutual-best or ambiguity-gap requirement not met")
            End If
        Next sk
    Next stage
    For Each sk In sap.keys
        If Not pairs.Exists(CStr(sk)) Then
            a = sap(CStr(sk)): block = SAPMatchBlock(a)
            If skipped.Exists(block) Then
                evidence(CStr(sk)) = Array(-1, "Additional matching skipped: supplier block exceeds comparison cap")
            End If
        End If
    Next sk
    If skipped.Count > 0 Then
        MsgBox CStr(skipped.Count) & " large supplier blocks skipped additional matching. " & _
            "Exact matches remain available. Increase SAP_Match_Settings!B12 to process them.", _
            vbInformation, "SAP additional matching"
    End If
End Sub

'===========================================================
' GSTR-2A RECONCILIATION (separate macro)
'===========================================================
Public Sub TCSION_Reconcile_GSTR2A()

    Dim wsControl As Worksheet
    Dim wsOutput As Worksheet
    Dim wsSAP As Worksheet
    Dim wsGST As Worksheet

    Dim results As Collection
    Dim counts As Object
    Dim resultItem As Variant

    Dim fallbackGSTIN As String
    Dim valueTolerance As Double
    Dim dateTolerance As Long
    Dim normalizeSpecial As Boolean
    Dim ignoreInvoiceValue As Boolean
    Dim allowDigitsOnly As Boolean
    Dim ignoreVendorName As Boolean

    Dim baseLabel As String
    Dim incremental As Boolean

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEvents As Boolean
    Dim settingsStored As Boolean

    Dim messageText As String
    Dim messageStyle As VbMsgBoxStyle

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    settingsStored = True

    On Error GoTo ReconciliationError

    Set wsControl = RequiredSheet(ThisWorkbook, "Control")
    Set wsOutput = RequiredSheet(ThisWorkbook, "Reconciliation")
    Set wsSAP = RequiredSheet(ThisWorkbook, "SAP Dump")

    Set wsGST = TwoA_TryDumpSheet(TWOA_DUMP_SHEET)

    If wsGST Is Nothing Then

        messageText = "The sheet '" & TWOA_DUMP_SHEET & _
            "' was not found or has no data." & vbCrLf & _
            "Import the GSTR-2A file first."
        messageStyle = vbExclamation
        GoTo CleanExit

    End If

    valueTolerance = Abs(ToNumber(wsControl.Range("B10").Value2))
    dateTolerance = Abs(CLng(ToNumber(wsControl.Range("B11").Value2)))
    normalizeSpecial = ToBoolean(wsControl.Range("B12").value, True)
    ignoreInvoiceValue = ToBoolean(wsControl.Range("B13").value, True)
    allowDigitsOnly = ToBoolean(wsControl.Range("B14").value, False)
    ignoreVendorName = ToBoolean(wsControl.Range("B15").value, True)

    incremental = TwoA_IsReconciled(wsOutput, baseLabel)

    If incremental And baseLabel = TWOA_TAG Then

        messageText = "The Reconciliation sheet was already built " & _
            "from GSTR-2A." & vbCrLf & _
            "Nothing was changed. Use TCSION_Correct_Reconciliation " & _
            "for a GSTR-2B run."
        messageStyle = vbInformation
        GoTo CleanExit

    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Application.StatusBar = "Validating SAP Dump and GSTR2A Dump layouts..."

    GST_ApplyLayout wsGST
    ValidateLocalDumpLayouts wsSAP, wsGST

    fallbackGSTIN = UniqueGSTRRecipientGSTIN(wsGST)

    If incremental Then

        gPassMode = True
        gBaseLabel = baseLabel

    Else

        gPassMode = False
        gBaseLabel = TWOA_TAG
        ClearSAPAggregationAudit wsOutput
        TwoA_ClearPassBlocks wsOutput

    End If

    Set results = New Collection

    Application.StatusBar = "Reconciling SAP Dump against GSTR2A Dump..."

    ProcessSAPGSTR _
        wsSAP, wsGST, results, fallbackGSTIN, _
        valueTolerance, dateTolerance, normalizeSpecial, _
        ignoreInvoiceValue, allowDigitsOnly, ignoreVendorName

    If incremental Then

        Application.StatusBar = "Writing GSTR-2A columns..."

        messageText = TwoA_WritePass(wsOutput, wsGST, results, baseLabel)

    Else

        Application.StatusBar = "Writing reconciliation..."

        WriteResults wsOutput, results

        Set counts = CreateObject("Scripting.Dictionary")
        counts.CompareMode = vbTextCompare

        For Each resultItem In results
            IncrementCount counts, CStr(resultItem(3))
        Next resultItem

        UpdateRunSummary wsControl, "SAP Dump + GSTR2A Dump", _
            results.Count, counts

        Refresh_Dashboard_After_Run

        wsOutput.Activate

        messageText = _
            "GSTR-2A reconciliation completed (full run, " & _
            "sheet was empty)." & vbCrLf & vbCrLf & _
            "Output records: " & Format$(results.Count, "#,##0") & vbCrLf & _
            "Clean / acceptable: " & _
            Format$(CountStatus(counts, "CLEAN MATCH") + _
            CountStatus(counts, "ACCEPTABLE FORCED MATCH") + _
            CountStatus(counts, "MATCHED AFTER AGGREGATION"), "#,##0") & _
            vbCrLf & "Pending review: " & _
            Format$(CountStatus(counts, "REVIEW - MISMATCH"), "#,##0") & _
            vbCrLf & vbCrLf & _
            "Note: status names keep the 'GSTR-2B' wording so the " & _
            "later modules keep working."

    End If

    messageStyle = vbInformation

CleanExit:

    On Error Resume Next
    gPassMode = False
    If settingsStored Then
        Application.Calculation = oldCalculation
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEvents
    End If
    Application.StatusBar = False
    On Error GoTo 0

    If Len(messageText) > 0 Then
        MsgBox messageText, messageStyle, "GSTR-2A Reconciliation"
    End If

    Exit Sub

ReconciliationError:

    messageText = "GSTR-2A reconciliation stopped:" & vbCrLf & Err.Description
    messageStyle = vbCritical
    Resume CleanExit

End Sub

'===========================================================
' Writes the GSTR-2A block after the last filled column
'===========================================================
Private Function TwoA_WritePass( _
    ByVal ws As Worksheet, _
    ByVal wsGST As Worksheet, _
    ByVal results As Collection, _
    ByVal baseLabel As String) As String

    Dim lastRow As Long
    Dim dataRows As Long
    Dim colStatus As Long
    Dim colSAPRows As Long
    Dim colSourceRef As Long
    Dim readCol As Long

    Dim statusData As Variant
    Dim sapData As Variant
    Dim retry As Object
    Dim candidate As Object
    Dim outData() As Variant

    Dim i As Long
    Dim k As Long
    Dim idx As Long
    Dim statusText As String
    Dim sapText As String
    Dim ignoreText As String
    Dim parts As Variant

    Dim resultItem As Variant
    Dim sapRows As String
    Dim gstRows As String
    Dim newStatus As String

    Dim colGetPeriod As Long
    Dim col3B As Long
    Dim colCancel As Long

    Dim candidateCount As Long
    Dim processedCount As Long
    Dim foundCount As Long
    Dim reviewCount As Long
    Dim missingCount As Long

    Dim startCol As Long
    Dim headers As Variant
    Dim statusCol As Long
    Dim columnIndex As Long
    Dim tag As String
    Dim runStamp As Date
    Dim statusRange As Range

    tag = TWOA_TAG
    runStamp = Now

    lastRow = LastUsedRow(ws)

    If lastRow < 2 Then
        TwoA_WritePass = "The Reconciliation sheet has no data rows."
        Exit Function
    End If

    dataRows = lastRow - 1

    colStatus = TwoA_FindHeader(ws, "Corrected Status")
    colSAPRows = TwoA_FindHeader(ws, "SAP Source Rows")
    colSourceRef = TwoA_FindHeader(ws, "Source Row / Group ID")

    If colStatus = 0 Then
        Err.Raise vbObjectError + 3201, "TwoA_WritePass", _
            "Column 'Corrected Status' was not found on the Reconciliation sheet."
    End If

    If colSAPRows > 0 Then
        readCol = colSAPRows
    ElseIf colSourceRef > 0 Then
        readCol = colSourceRef
    Else
        Err.Raise vbObjectError + 3202, "TwoA_WritePass", _
            "Neither 'SAP Source Rows' nor 'Source Row / Group ID' " & _
            "was found on the Reconciliation sheet."
    End If

    statusData = TwoA_ReadColumn(ws, colStatus, 2, lastRow)
    sapData = TwoA_ReadColumn(ws, readCol, 2, lastRow)

    Set retry = TwoA_RetryStatuses()
    Set candidate = CreateObject("Scripting.Dictionary")

    ReDim outData(1 To dataRows, 1 To TWOA_BLOCK_COLS)

    '------------------------------------------------------
    ' Decide which rows are run (not matched in base reco)
    '------------------------------------------------------
    For i = 1 To dataRows

        statusText = UCase$(SafeText(statusData(i, 1)))
        sapText = SafeText(sapData(i, 1))

        If colSAPRows = 0 Then
            TwoA_SplitSourceRef sapText, sapText, ignoreText
        End If

        sapText = Replace(sapText, " ", "")

        outData(i, 24) = runStamp

        If Len(sapText) = 0 Then

            outData(i, 1) = "SKIPPED - No SAP (books) side"

        ElseIf Not retry.Exists(statusText) Then

            outData(i, 1) = "SKIPPED - Already matched / treated in base reconciliation"

        Else

            outData(i, 1) = "NOT FOUND IN SAP DUMP - base rows may have changed"
            candidateCount = candidateCount + 1

            parts = Split(sapText, ",")

            For k = LBound(parts) To UBound(parts)

                If IsNumeric(parts(k)) Then

                    If Not candidate.Exists(CStr(CLng(parts(k)))) Then
                        candidate.Add CStr(CLng(parts(k))), i
                    End If

                End If

            Next k

        End If

    Next i

    colGetPeriod = TwoA_FindHeader(wsGST, "Get In Period")
    col3B = TwoA_FindHeader(wsGST, "3B Status")
    colCancel = TwoA_FindHeader(wsGST, "Cancellation Effective Date")

    '------------------------------------------------------
    ' Attach engine results to the not-matched rows
    '------------------------------------------------------
    For Each resultItem In results

        TwoA_SplitSourceRef CStr(resultItem(1)), sapRows, gstRows

        If Len(sapRows) > 0 Then

            idx = 0
            parts = Split(Replace(sapRows, " ", ""), ",")

            For k = LBound(parts) To UBound(parts)

                If IsNumeric(parts(k)) Then

                    If candidate.Exists(CStr(CLng(parts(k)))) Then
                        idx = CLng(candidate(CStr(CLng(parts(k)))))
                        Exit For
                    End If

                End If

            Next k

            If idx > 0 Then

                If Left$(CStr(outData(idx, 1)), 9) <> "PROCESSED" Then

                    newStatus = TwoA_Relabel(CStr(resultItem(3)))

                    outData(idx, 1) = "PROCESSED"
                    outData(idx, 2) = newStatus
                    outData(idx, 3) = TwoA_Relabel(CStr(resultItem(4)))
                    outData(idx, 4) = resultItem(8)
                    outData(idx, 5) = resultItem(10)
                    outData(idx, 6) = resultItem(12)
                    outData(idx, 7) = resultItem(14)
                    outData(idx, 8) = resultItem(16)
                    outData(idx, 9) = resultItem(19)
                    outData(idx, 10) = resultItem(22)
                    outData(idx, 11) = resultItem(25)
                    outData(idx, 12) = resultItem(29)
                    outData(idx, 13) = resultItem(17)
                    outData(idx, 14) = resultItem(20)
                    outData(idx, 15) = resultItem(23)
                    outData(idx, 16) = resultItem(26)
                    outData(idx, 17) = resultItem(27)
                    outData(idx, 18) = resultItem(30)
                    outData(idx, 19) = TwoA_GstAttribute(wsGST, colGetPeriod, gstRows, False)
                    outData(idx, 20) = TwoA_GstAttribute(wsGST, col3B, gstRows, False)
                    outData(idx, 21) = TwoA_GstAttribute(wsGST, colCancel, gstRows, True)
                    outData(idx, 22) = TwoA_Relabel(CStr(resultItem(31)))
                    outData(idx, 23) = gstRows

                    processedCount = processedCount + 1

                    statusText = UCase$(newStatus)

                    If InStr(statusText, "MISSING IN") > 0 Then
                        missingCount = missingCount + 1
                    ElseIf Left$(statusText, 11) = "CLEAN MATCH" Or _
                           Left$(statusText, 6) = "ACCEPT" Or _
                           Left$(statusText, 7) = "MATCHED" Then
                        foundCount = foundCount + 1
                    Else
                        reviewCount = reviewCount + 1
                    End If

                End If

            End If

        End If

    Next resultItem

    '------------------------------------------------------
    ' Position: existing block is refreshed, otherwise the
    ' block starts after the last filled column
    '------------------------------------------------------
    startCol = TwoA_FindHeader(ws, tag & " Run Status")

    If startCol > 0 Then
        ws.Range(ws.Columns(startCol), _
                 ws.Columns(startCol + TWOA_BLOCK_COLS - 1)).Clear
    Else
        startCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
    End If

    statusCol = startCol + 1

    headers = Array( _
        tag & " Run Status", tag & " Status", tag & " Recommended Action", _
        tag & " Supplier GSTIN", tag & " Vendor", tag & " Document No", _
        tag & " Document Date", tag & " Taxable", tag & " IGST", _
        tag & " CGST", tag & " SGST", tag & " Invoice Value", _
        "Taxable Diff (BOA - " & tag & ")", "IGST Diff (BOA - " & tag & ")", _
        "CGST Diff (BOA - " & tag & ")", "SGST Diff (BOA - " & tag & ")", _
        "Cess Diff (BOA - " & tag & ")", "Invoice Value Diff (BOA - " & tag & ")", _
        tag & " Get In Period", tag & " 3B Status", _
        tag & " Supplier Cancellation Date", tag & " Basis / Remarks", _
        tag & " Source Rows", tag & " Run On")

    'Formats first so document numbers / periods stay text
    For columnIndex = 1 To TWOA_BLOCK_COLS

        Select Case columnIndex

            Case 1 To 6, 19 To 23
                ws.Columns(startCol + columnIndex - 1).numberFormat = "@"

            Case 7
                ws.Columns(startCol + columnIndex - 1).numberFormat = "dd-mmm-yyyy"

            Case 8 To 18
                ws.Columns(startCol + columnIndex - 1).numberFormat = _
                    "#,##0.00;[Red](#,##0.00);-"

            Case 24
                ws.Columns(startCol + columnIndex - 1).numberFormat = _
                    "dd-mmm-yyyy hh:mm"

        End Select

    Next columnIndex

    For columnIndex = 0 To TWOA_BLOCK_COLS - 1
        ws.Cells(1, startCol + columnIndex).Value2 = headers(columnIndex)
    Next columnIndex

    ws.Cells(2, startCol).Resize(dataRows, TWOA_BLOCK_COLS).Value2 = outData

    With ws.Range(ws.Cells(1, startCol), ws.Cells(1, startCol + TWOA_BLOCK_COLS - 1))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(0, 82, 102)
        .WrapText = True
        .VerticalAlignment = xlCenter
    End With

    ws.Columns(startCol).columnWidth = 34
    ws.Columns(startCol + 1).columnWidth = 28
    ws.Columns(startCol + 2).columnWidth = 48
    ws.Range(ws.Columns(startCol + 3), ws.Columns(startCol + 20)).columnWidth = 18
    ws.Columns(startCol + 21).columnWidth = 60
    ws.Columns(startCol + 22).columnWidth = 22
    ws.Columns(startCol + 23).columnWidth = 18

    'Status colours on the new status column
    Set statusRange = ws.Range(ws.Cells(2, statusCol), ws.Cells(lastRow, statusCol))
    statusRange.FormatConditions.Delete

    TwoA_AddStatusFormat statusRange, ws.Cells(2, statusCol), _
        "CLEAN MATCH", RGB(226, 239, 218), RGB(0, 97, 0)
    TwoA_AddStatusFormat statusRange, ws.Cells(2, statusCol), _
        "ACCEPTABLE FORCED MATCH", RGB(226, 239, 218), RGB(0, 97, 0)
    TwoA_AddStatusFormat statusRange, ws.Cells(2, statusCol), _
        "MATCHED AFTER AGGREGATION", RGB(226, 239, 218), RGB(0, 97, 0)
    TwoA_AddStatusFormat statusRange, ws.Cells(2, statusCol), _
        "ACCEPT - NORMALIZED / ROUNDING", RGB(255, 242, 204), RGB(127, 96, 0)
    TwoA_AddStatusFormat statusRange, ws.Cells(2, statusCol), _
        "MATCHED - INVOICE DIFFERENCE", RGB(255, 242, 204), RGB(127, 96, 0)
    TwoA_AddStatusFormat statusRange, ws.Cells(2, statusCol), _
        "REVIEW - MISMATCH", RGB(252, 228, 214), RGB(156, 87, 0)
    TwoA_AddStatusFormat statusRange, ws.Cells(2, statusCol), _
        "HIGH-RISK FORCED MATCH", RGB(255, 199, 206), RGB(156, 0, 6)
    TwoA_AddStatusFormat statusRange, ws.Cells(2, statusCol), _
        "MISSING IN " & tag, RGB(255, 199, 206), RGB(156, 0, 6)
    TwoA_AddStatusFormat statusRange, ws.Cells(2, statusCol), _
        "DATA ERROR", RGB(217, 217, 217), RGB(89, 89, 89)

    If ws.AutoFilterMode Then ws.AutoFilterMode = False

    ws.Range(ws.Cells(1, 1), _
             ws.Cells(lastRow, startCol + TWOA_BLOCK_COLS - 1)).AutoFilter

    TwoA_WritePass = _
        tag & " reconciliation completed (only rows not matched in the " & _
        baseLabel & " reconciliation were run)." & vbCrLf & vbCrLf & _
        "Rows run against " & tag & ": " & _
        Format$(candidateCount, "#,##0") & vbCrLf & _
        "   Found in " & tag & " (matched / accepted): " & _
        Format$(foundCount, "#,##0") & vbCrLf & _
        "   Found but needs review: " & Format$(reviewCount, "#,##0") & vbCrLf & _
        "   Still missing in " & tag & ": " & Format$(missingCount, "#,##0") & vbCrLf & _
        "   Not found in SAP Dump (rows changed?): " & _
        Format$(candidateCount - processedCount, "#,##0") & vbCrLf & _
        "Rows skipped (already matched / treated): " & _
        Format$(dataRows - candidateCount, "#,##0") & vbCrLf & vbCrLf & _
        "Output columns: " & TwoA_ColLetter(ws, startCol) & ":" & _
        TwoA_ColLetter(ws, startCol + TWOA_BLOCK_COLS - 1) & _
        " (existing columns were not changed)."

End Function

'===========================================================
' Helpers
'===========================================================
Private Function TwoA_BaseLabel() As String

    If Len(gBaseLabel) = 0 Then
        TwoA_BaseLabel = "GSTR-2B"
    Else
        TwoA_BaseLabel = gBaseLabel
    End If

End Function

Private Function TwoA_Relabel(ByVal textValue As String) As String

    TwoA_Relabel = Replace(textValue, "GSTR-2B", TWOA_TAG, 1, -1, vbTextCompare)

End Function

Private Function TwoA_ColLetter( _
    ByVal ws As Worksheet, _
    ByVal columnNumber As Long) As String

    TwoA_ColLetter = Split(ws.Cells(1, columnNumber).address(True, False), "$")(0)

End Function

Private Function TwoA_TryDumpSheet( _
    ByVal sheetName As String) As Worksheet

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then Exit Function

    If LastUsedRow(ws) < 2 Then Exit Function

    Set TwoA_TryDumpSheet = ws

End Function

'True when the Reconciliation sheet already holds results.
Private Function TwoA_IsReconciled( _
    ByVal ws As Worksheet, _
    ByRef baseLabel As String) As Boolean

    Dim lastRow As Long
    Dim colStatus As Long
    Dim colSource As Long
    Dim statusData As Variant
    Dim sourceData As Variant
    Dim i As Long
    Dim hasStatus As Boolean

    lastRow = LastUsedRow(ws)

    If lastRow < 2 Then Exit Function

    colStatus = TwoA_FindHeader(ws, "Corrected Status")

    If colStatus = 0 Then Exit Function

    statusData = TwoA_ReadColumn(ws, colStatus, 2, lastRow)

    For i = 1 To UBound(statusData, 1)

        If Len(SafeText(statusData(i, 1))) > 0 Then
            hasStatus = True
            Exit For
        End If

    Next i

    If Not hasStatus Then Exit Function

    baseLabel = "GSTR-2B"

    colSource = TwoA_FindHeader(ws, "Source")

    If colSource > 0 Then

        sourceData = TwoA_ReadColumn(ws, colSource, 2, lastRow)

        For i = 1 To UBound(sourceData, 1)

            If Len(SafeText(sourceData(i, 1))) > 0 Then

                If InStr(1, SafeText(sourceData(i, 1)), "2A", vbTextCompare) > 0 Then
                    baseLabel = TWOA_TAG
                End If

                Exit For

            End If

        Next i

    End If

    TwoA_IsReconciled = True

End Function

'Statuses that count as "not matched" and are run against GSTR-2A.
'Optional override: define the workbook name TwoA_RetryStatuses
'pointing to cell(s) that hold statuses separated by "|".
Private Function TwoA_RetryStatuses() As Object

    Dim result As Object
    Dim nm As name
    Dim rng As Range
    Dim cell As Range
    Dim item As Variant
    Dim customFound As Boolean

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare

    On Error Resume Next
    Set nm = ThisWorkbook.names("TwoA_RetryStatuses")
    If Not nm Is Nothing Then Set rng = nm.RefersToRange
    On Error GoTo 0

    If Not rng Is Nothing Then

        For Each cell In rng.Cells

            For Each item In Split(SafeText(cell.Value2), "|")

                If Len(Trim$(CStr(item))) > 0 Then
                    result(UCase$(Trim$(CStr(item)))) = True
                    customFound = True
                End If

            Next item

        Next cell

    End If

    If Not customFound Then

        result("MISSING IN GSTR-2B") = True
        result("REVIEW - MISMATCH") = True
        result("DATA ERROR") = True
        result("DUPLICATE / DATA ERROR") = True
        result("OUT OF PERIOD - NOT IN 2B SCOPE") = True

    End If

    Set TwoA_RetryStatuses = result

End Function

Private Sub TwoA_ClearPassBlocks(ByVal ws As Worksheet)

    Dim c As Long

    c = TwoA_FindHeader(ws, TWOA_TAG & " Run Status")

    If c > 0 Then
        ws.Range(ws.Columns(c), ws.Columns(c + TWOA_BLOCK_COLS - 1)).Clear
    End If

End Sub

Private Sub TwoA_AddStatusFormat( _
    ByVal targetRange As Range, _
    ByVal firstCell As Range, _
    ByVal statusText As String, _
    ByVal fillColor As Long, _
    ByVal fontColor As Long)

    Dim condition As FormatCondition

    Set condition = targetRange.FormatConditions.Add( _
        Type:=xlExpression, _
        Formula1:="=" & firstCell.address(False, True) & "=""" & statusText & """")

    condition.Interior.Color = fillColor
    condition.Font.Color = fontColor
    condition.StopIfTrue = True

End Sub

Private Function TwoA_ReadColumn( _
    ByVal ws As Worksheet, _
    ByVal columnNumber As Long, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long) As Variant

    Dim v As Variant
    Dim a() As Variant

    ReDim a(1 To 1, 1 To 1)

    If lastRow < firstRow Then
        TwoA_ReadColumn = a
        Exit Function
    End If

    v = ws.Range(ws.Cells(firstRow, columnNumber), _
                 ws.Cells(lastRow, columnNumber)).Value2

    If lastRow = firstRow Then
        a(1, 1) = v
        TwoA_ReadColumn = a
    Else
        TwoA_ReadColumn = v
    End If

End Function

'"SAP: 12, 13 | GSTR-2B: 40" -> sapRows "12, 13", gstRows "40"
Private Sub TwoA_SplitSourceRef( _
    ByVal sourceRef As String, _
    ByRef sapRows As String, _
    ByRef gstRows As String)

    Dim p As Long
    Dim marker As String

    sapRows = vbNullString
    gstRows = vbNullString

    marker = " | GSTR-2B:"
    p = InStr(1, sourceRef, marker, vbTextCompare)

    If p = 0 Then Exit Sub

    sapRows = Trim$(Replace(Left$(sourceRef, p - 1), "SAP:", "", 1, 1, vbTextCompare))
    gstRows = Trim$(Mid$(sourceRef, p + Len(marker)))

End Sub

'Get-in period / 3B status / cancellation date of the 2A rows used
Private Function TwoA_GstAttribute( _
    ByVal wsGST As Worksheet, _
    ByVal columnNumber As Long, _
    ByVal gstRows As String, _
    ByVal isDateColumn As Boolean) As String

    Dim parts As Variant
    Dim k As Long
    Dim v As Variant
    Dim textValue As String
    Dim result As String
    Dim used As Long

    If columnNumber = 0 Or Len(gstRows) = 0 Then Exit Function

    parts = Split(Replace(gstRows, " ", ""), ",")

    For k = LBound(parts) To UBound(parts)

        If IsNumeric(parts(k)) Then

            v = wsGST.Cells(CLng(parts(k)), columnNumber).Value2

            If isDateColumn And VarType(v) = vbDouble Then
                textValue = Format$(CDate(v), "dd-mmm-yyyy")
            Else
                textValue = SafeText(v)
            End If

            If Len(textValue) > 0 Then

                If InStr(1, "; " & result & ";", "; " & textValue & ";", vbTextCompare) = 0 Then

                    If Len(result) > 0 Then result = result & "; "
                    result = result & textValue

                End If

            End If

            used = used + 1
            If used >= 5 Then Exit For

        End If

    Next k

    TwoA_GstAttribute = result

End Function

'-----------------------------------------------------------
' Header based layout of the GSTR dump (2B or 2A)
'-----------------------------------------------------------
Private Function TwoA_HeaderMap( _
    ByVal ws As Worksheet) As Object

    Dim result As Object
    Dim lastColumn As Long
    Dim columnNumber As Long
    Dim headerKey As String

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare

    lastColumn = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    For columnNumber = 1 To lastColumn

        headerKey = AlphaNumericOnly(SafeText(ws.Cells(1, columnNumber).Value2))

        If Len(headerKey) > 0 Then

            If Not result.Exists(headerKey) Then
                result.Add headerKey, columnNumber
            End If

        End If

    Next columnNumber

    Set TwoA_HeaderMap = result

End Function

Private Function TwoA_FindHeader( _
    ByVal ws As Worksheet, _
    ByVal headerText As String) As Long

    Dim map As Object
    Dim key As String

    Set map = TwoA_HeaderMap(ws)
    key = AlphaNumericOnly(headerText)

    If map.Exists(key) Then TwoA_FindHeader = CLng(map(key))

End Function

Private Function TwoA_NeedCol( _
    ByVal map As Object, _
    ByVal ws As Worksheet, _
    ByVal headerText As String) As Long

    Dim key As String

    key = AlphaNumericOnly(headerText)

    If Not map.Exists(key) Then

        Err.Raise vbObjectError + 3101, "GST_ApplyLayout", _
            "Required column '" & headerText & "' was not found in row 1 of '" & _
            ws.name & "'."

    End If

    TwoA_NeedCol = CLng(map(key))

End Function

Private Function TwoA_OptCol( _
    ByVal map As Object, _
    ByVal headerText As String, _
    ByVal defaultColumn As Long) As Long

    Dim key As String

    key = AlphaNumericOnly(headerText)

    If map.Exists(key) Then
        TwoA_OptCol = CLng(map(key))
    Else
        TwoA_OptCol = defaultColumn
    End If

End Function

'Sets every GST_* column from the headers of the dump, so the same
'engine reads GSTR2B Dump and GSTR2A Dump whatever their column order.
Private Sub GST_ApplyLayout(ByVal ws As Worksheet)

    Dim map As Object

    Set map = TwoA_HeaderMap(ws)

    GST_STATE = TwoA_OptCol(map, "State", 1)
    GST_STATE_CODE = TwoA_OptCol(map, "State Code", 2)

    GST_SELF_GSTIN = TwoA_NeedCol(map, ws, "Recipient GSTIN")
    GST_CATEGORY = TwoA_NeedCol(map, ws, "Document Category")
    GST_INVOICE_TYPE = TwoA_NeedCol(map, ws, "Invoice Type")
    GST_VENDOR = TwoA_NeedCol(map, ws, "Supplier Name")
    GST_SUPPLIER_GSTIN = TwoA_NeedCol(map, ws, "Supplier GSTIN")
    GST_DOC_NO = TwoA_NeedCol(map, ws, "Document No")
    GST_DOC_DATE = TwoA_NeedCol(map, ws, "Document Date")
    GST_POS = TwoA_NeedCol(map, ws, "POS")
    GST_INVOICE_VALUE = TwoA_NeedCol(map, ws, "Signed Portal Value")
    GST_TAXABLE = TwoA_NeedCol(map, ws, "Signed Taxable Value")
    GST_IGST = TwoA_NeedCol(map, ws, "Signed IGST")
    GST_CGST = TwoA_NeedCol(map, ws, "Signed CGST")
    GST_SGST = TwoA_NeedCol(map, ws, "Signed SGST")
    GST_CESS = TwoA_NeedCol(map, ws, "Signed CESS")
    GST_RCM = TwoA_NeedCol(map, ws, "RCM Applicable")

End Sub
