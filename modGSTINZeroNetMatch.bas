Attribute VB_Name = "modGSTINZeroNetMatch"
Option Explicit

'Updated 28-Oct-2026
'
'Requires modRecoMatchKeys (import it first).
'
'Required run sequence:
'   1. TCSION_Correct_Reconciliation
'   2. RunLegacyBankVendorStatus         (bank only; aggregation is off)
'   3. SAP_Validate_CN_DN_Register       Optional
'   4. RunCreditNoteSignFlip
'   5. RunGSTINZeroNetMatch
'   6. TCSION_Reconcile_GSTR2A           Optional (GSTR-2A, separate macro)
'   7. RunCreditNoteSignFlip             Again, only if step 6 was run
'
'GSTR-2A (optional)
'   If the Reconciliation sheet carries the GSTR-2A columns written by
'   TCSION_Reconcile_GSTR2A, then for rows that were MISSING IN GSTR-2B
'   and were run against 2A ("GSTR-2A Run Status" = PROCESSED):
'     - rows already resolved in GSTR-2A (CLEAN MATCH / ACCEPT... /
'       MATCHED...) are left out of every missing-row pass;
'     - rows still open in GSTR-2A (MISSING IN GSTR-2A / REVIEW...) are
'       processed normally, but the RESULT (status, action, basis) is
'       written to the GSTR-2A columns ("GSTR-2A Status", "GSTR-2A
'       Recommended Action", "GSTR-2A Basis / Remarks"). Their Corrected
'       Status, Recommended Action, Basis and Notes in the main block
'       are NOT changed.
'   Switch: USE_GSTR2A_COLUMNS_IF_PRESENT (below). With no 2A columns on
'   the sheet this module behaves exactly as before.
'
'Changes in this version
'   - Eligibility no longer depends on the Source label (TCS v2 writes
'     "SAP / GSTR-2B"; older versions wrote "MISSING RECORDS - AGGREGATED").
'   - New keyed passes 1B2 / 1B3 / 1B4 (relaxed document no, GSTIN
'     inferred from vendor name, vendor/PAN + document no).
'   - Pass 2B state-code set-off now needs the SAME PAN or a SIMILAR vendor
'     name. Before, any two vendors in one state could be netted.
'   - Vendor-name comparison tolerates spelling / Pvt-Private / & -AND.
'
'This module performs:
'   Pass 1  - Bank vendor classification
'   Pass 1B - Invoice-number one-to-one matching
'   Pass 6  - RCM / previous-year invoices still missing
'   Pass 7  - Supplier-wise net position of what is still missing (last pass)
'   Pass 1B2- Same GSTIN + relaxed document number
'   Pass 1B3- GSTIN inferred from vendor name + relaxed document number
'   Pass 1B4- Vendor/PAN + relaxed document number
'   Pass 2  - Invoice/Credit Note one-to-one set-off
'   Pass 3  - GSTIN-wise residual aggregation
'   Pass 4  - Identify GSTINs within tolerance
'   Pass 5  - Update aggregation-matched rows
'
'Important safeguards:
'   - RCM rows are excluded.
'   - Positive Credit Notes stop the run.
'   - Both tax and invoice value must be within Rs 1.00
'     for a clean invoice-number match.
'   - Invoice/CN set-off requires opposite signs.
'   - BK is recalculated before the data is read.
'   - Dashboard is refreshed after a successful run.

Private Const SHEET_NAME As String = "Reconciliation"

'True  = use the GSTR-2A columns when they exist (see header note).
'False = ignore the GSTR-2A columns completely.
Private Const USE_GSTR2A_COLUMNS_IF_PRESENT As Boolean = True
Private Const STATUS_FOUND_IN_2A As String = "FOUND IN GSTR-2A"
Private Const LOG_SHEET_NAME As String = "Reco Automation Log"

'Run-time values, loaded from Control!H76 / H77 / H78 at the start
'of RunGSTINZeroNetMatch (defaults used when the cell is blank).
Private MATCH_TOLERANCE As Double
Private AMOUNT_TOLERANCE As Double
Private INVOICE_VALUE_TOLERANCE As Double
Private gEnableExactAgg As Boolean

'Vendor names at or above this similarity (0-1) are the same vendor.
Private Const FORCE_SAME_BOOK_SETOFF As Boolean = True
Private Const STATUS_SUBSET_NET As String = "MATCHED - NET SETOFF"
Private Const STATUS_INVOICE_SERIES As String = _
    "MATCHED - INVOICE SERIES NET"
'Pass 1E: largest number of distinct documents in one invoice family.
Private Const INVOICE_SERIES_MAX_DOCS As Long = 10
'Pass 1E: True only logs candidate families; False updates the sheet.
Private Const INVOICE_SERIES_AUDIT_ONLY As Boolean = True
'Largest number of rows per side searched for a combination.
Private Const SUBSET_MAX_SIDE As Long = 11
'Pass 7 (NETTED - NET DIFFERENCE). Set to False to switch it off.
Private Const RUN_NET_DIFFERENCE As Boolean = False
'Pass 6: True relabels RCM rows as RCM in column D. False leaves them as they are.
Private Const APPLY_RCM_STATUS As Boolean = True
Private Const VENDOR_SIMILARITY_MIN As Double = 0.85

'Pass 2B (state-code set-off) needs same PAN or similar vendor name.
Private Const REQUIRE_ENTITY_FOR_STATE_FALLBACK As Boolean = True

'VENDOR_DOC rule: maximum gap between document dates.
Private Const DATE_WINDOW_DAYS As Double = 45#

'False = rows qualify by Corrected Status (D) only.
Private Const REQUIRE_MISSING_SOURCE_LABEL As Boolean = False

'Pass 6 previous-year cut-off. 0 = automatic: the financial year (1-Apr)
'of the latest document date in the sheet. To force a year, enter the
'1-Apr date as a serial, e.g. DateSerial(2026,4,1) = 46113.
Private Const FY_START_OVERRIDE As Double = 0#

Private Const STATUS_RCM_CLASS As String = "RCM"
Private Const STATUS_NET_DIFFERENCE As String = "NETTED - NET DIFFERENCE"
Private Const STATUS_PREVIOUS_YEAR As String = "PREVIOUS YEAR INVOICE"

Private Const COL_DATE_BOA As Long = 14            'N
Private Const COL_DATE_GSTN As Long = 15           'O

'-----------------------------------------------------------
' Reconciliation sheet columns
'-----------------------------------------------------------
Private Const COL_SOURCE As Long = 1               'A
Private Const COL_STATUS As Long = 4               'D
Private Const COL_ACTION As Long = 5               'E

Private Const COL_SECTION As Long = 6              'F
Private Const COL_SELF_GSTIN As Long = 7           'G

Private Const COL_GSTIN_BOA As Long = 8             'H
Private Const COL_GSTIN_GSTN As Long = 9            'I

Private Const COL_VENDOR_BOA As Long = 10           'J
Private Const COL_VENDOR_GSTN As Long = 11          'K

Private Const COL_DOC_BOA As Long = 12              'L
Private Const COL_DOC_GSTN As Long = 13             'M

Private Const COL_INVVAL_BOA As Long = 29           'AC
Private Const COL_INVVAL_GSTN As Long = 30          'AD

Private Const COL_BASIS As Long = 32                'AF
Private Const COL_NOTES As Long = 34                'AH
Private Const COL_DOC_TYPE As Long = 35             'AI
Private Const COL_RCM As Long = 36                  'AJ

Private Const COL_TOTAL_TAX As Long = 63            'BK

Private Const COL_TAXABLE_DIFF As Long = 18        'R
Private Const COL_IGST_DIFF As Long = 21           'U
Private Const COL_CGST_DIFF As Long = 24           'X
Private Const COL_SGST_DIFF As Long = 27           'AA

Private Const COL_TOTAL_TAX_DIFF As Long = 64      'BL

'-----------------------------------------------------------
' Output statuses
'-----------------------------------------------------------
Private Const STATUS_SETOFF As String = _
    "MATCHED - INVOICE/CN SETOFF"

Private Const STATUS_AGGREGATE As String = _
    "MATCHED AFTER AGGREGATION"

Private Const STATUS_INVOICE_MATCH As String = _
    "MATCHED"

Private Const STATUS_INVOICE_MATCH_DIFF As String = _
    "INVOICE MATCHED - AMOUNT DIFFERENCE"

Private Const STATUS_SETOFF_VENDOR_DIFF As String = _
    "MATCHED - INVOICE/CN SETOFF (VENDOR NAME DIFFERENT)"

Private Const STATUS_SETOFF_SAME_BOOK As String = _
    "MATCHED - INVOICE/CN SETOFF (SAME BOOK)"

Private Const STATUS_SETOFF_INTER_BOOK As String = _
    "MATCHED - INVOICE/CN SETOFF (INTER BOOK)"

Private Const STATUS_AGGREGATE_FALLBACK As String = _
    "MATCHED AFTER AGGREGATION (GSTIN STATE/VENDOR FALLBACK)"

'-----------------------------------------------------------
' Log variables
'-----------------------------------------------------------
Private wsLog As Worksheet
Private logRow As Long


'===========================================================
' MAIN PROCEDURE
'===========================================================
Public Sub RunGSTINZeroNetMatch()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim dataValues As Variant

    Dim gstinTotals As Object
    Dim matchedGSTINs As Object

    Dim booksBuckets As Object
    Dim gstnBuckets As Object

    Dim invoiceBuckets As Object
    Dim creditNoteBuckets As Object

    Dim bCol As Collection
    Dim gCol As Collection
    Dim invoiceRows As Collection
    Dim creditNoteRows As Collection

    Dim key As Variant
    Dim totals As Variant

    Dim i As Long
    Dim sheetRow As Long

    Dim sourceText As String
    Dim statusText As String
    Dim rcmText As String

    Dim vendorName As String
    Dim supplierGSTIN As String
    Dim docNo As String
    Dim displayDocNo As String
    Dim docType As String
    Dim positiveDocType As String
    Dim positiveDocLabel As String
    
    Dim vendorBooks As String
    Dim vendorGstn As String
    Dim booksVendor As String
    Dim gstnVendor As String
    Dim vendorKeyBooks As String
    Dim vendorKeyGstn As String

    Dim totalTax As Double
    Dim difference As Double

    Dim bankRows As Long
    Dim invoiceMatchRows As Long
    Dim invoiceMatchDiffRows As Long
    Dim setoffRows As Long
    Dim setoffVendorDiffRows As Long
    Dim matchedRows As Long
    Dim aggregateFallbackRows As Long
    Dim gstinDifferentRows As Long
    Dim invoiceSeriesRows As Long
    Dim documentDifferentRows As Long
    Dim relaxedDocRows As Long
    Dim noGstinRows As Long
    Dim vendorDocRows As Long
    Dim rcmClassRows As Long
    Dim prevYearRows As Long
    Dim fyStartDate As Double
    Dim maxDocDate As Double
    Dim rowDate As Double
    Dim passStatus As String
    Dim passAction As String
    Dim passBasis As String
    Dim netTotals As Object
    Dim netArr As Variant
    Dim netGstin As String
    Dim netDiff As Double
    Dim netDiffRows As Long
    Dim netGstinCount As Long
    Dim vendorNamesMatch As Boolean
    Dim fallbackStatus As String

    Dim bucketKey As String
    Dim amountKey As String

    Dim booksRow As Long
    Dim gstnRow As Long

    Dim taxBooks As Double
    Dim taxGstn As Double

    Dim invValBooks As Double
    Dim invValGstn As Double
    
    Dim booksTax As Double
    Dim gstnTax As Double
    
    Dim booksInvoiceValue As Double
    Dim gstnInvoiceValue As Double
    
    Dim taxDifference As Double
    Dim invoiceDifference As Double
    
    Dim bIdx As Long
    Dim gIdx As Long
    Dim usedG() As Boolean

    Dim matchStatus As String
    Dim setoffTolerance As Double
    Dim candidateDifference As Double
    Dim bestDifference As Double
    Dim bestInvoiceIndex As Long
    Dim allowStateVendorFallback As Boolean
    Dim allowSameStatusSetoff As Boolean
    Dim allowInterBookSetoff As Boolean
    Dim allowAggregationFallback As Boolean
    Dim fallbackAggTotals As Object
    Dim matchedFallbackKeys As Object
    Dim stateCode As String
    Dim normVendorName As String
    Dim sameBookSetoff As Boolean
    Dim setoffStatusLabel As String

    Dim positiveSupplierGSTIN As String
    Dim creditSupplierGSTIN As String

    Dim positiveVendorName As String
    Dim creditVendorName As String

    Dim fallbackKey As String


    Dim invoiceRow As Long
    Dim creditNoteRow As Long

    Dim invoiceAmount As Double
    Dim creditNoteAmount As Double

    Dim oldStatusCN As String
    Dim oldStatusInv As String

    Dim colTreatment As Long

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean

    Dim settingsChanged As Boolean
    Dim runCompleted As Boolean
    Dim errorMessage As String
    
    Dim actionMsg As String
    Dim basisMsg As String
    Dim noteMsg As String
    Dim logMsg As String
    
    Dim nilTaxEnabled As Boolean
    Dim nilTaxThreshold As Double
    Dim nilTaxStatus As String
    Dim nilTaxRows As Long
    Dim foundIn2ARows As Long
    Dim moved2ARows As Long
    Dim scope2A As Object

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets(SHEET_NAME)

    lastRow = ws.Cells( _
        ws.rows.Count, COL_SOURCE).End(xlUp).Row

    If lastRow < 2 Then

        MsgBox _
            "No data was found on the Reconciliation sheet.", _
            vbInformation, _
            "GSTIN Zero-Net Match"

        Exit Sub

    End If

    ValidateReconciliationHeaders ws

    '-------------------------------------------------------
    ' Save existing Excel settings
    '-------------------------------------------------------
    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = _
        "Calculating Reconciliation Total Tax values..."

    settingsChanged = True

    '-------------------------------------------------------
    ' Recalculate BK before loading the data.
    ' This is critical after RunCreditNoteSignFlip.
    '-------------------------------------------------------
    ws.Range( _
        ws.Cells(2, COL_TOTAL_TAX), _
        ws.Cells(lastRow, COL_TOTAL_TAX_DIFF)).Calculate

    Application.StatusBar = _
        "Reading Reconciliation data..."

    dataValues = ws.Range( _
        ws.Cells(2, 1), _
        ws.Cells(lastRow, COL_TOTAL_TAX_DIFF)).Value2

    'Optional GSTR-2A: rows resolved in 2A leave the missing queue (in memory
    'only); rows still open in 2A are remembered so their result can be
    'written to the GSTR-2A columns after the passes.
    foundIn2ARows = 0
    moved2ARows = 0
    Set scope2A = CreateObject("Scripting.Dictionary")

    If USE_GSTR2A_COLUMNS_IF_PRESENT Then
        foundIn2ARows = Prepare2AScope(ws, dataValues, lastRow, scope2A)
    End If

    'BOA Register Treatment is normally in AK, but locate
    'it dynamically in case the layout changes.
    colTreatment = FindHeaderColumnLocal( _
        ws, "BOA Register Treatment")

    If colTreatment > COL_TOTAL_TAX Then
        colTreatment = 0
    End If
    
    '-------------------------------------------------------
    ' Read Invoice/DN against CN set-off tolerance.
    ' The editable tolerance is maintained in Control!H56.
    '-------------------------------------------------------
    setoffTolerance = SafeNumber( _
        ThisWorkbook.Worksheets("Control") _
            .Range("H56").Value2)

    If setoffTolerance < 0 Then
        setoffTolerance = 0
    End If
    
    'Allow fallback when GSTIN state code and vendor match.
    allowStateVendorFallback = ZeroNetControlBoolean( _
        "H57", False)

    'Allow set-off between rows sharing the SAME missing
    'status (v0 behaviour). Default False keeps v5's safer
    'cross-status-only rule; set Control!H58 to TRUE to
    'restore v0's same-side set-off.
    allowSameStatusSetoff = ZeroNetControlBoolean( _
        "H58", True)

    'Same-book Invoice/DN against CN set-off is always on, so a
    'CN and DN left over in the same books after other matches
    'still net off. Set the constant to False to obey H58.
    If FORCE_SAME_BOOK_SETOFF Then allowSameStatusSetoff = True

    'Allow set-off between rows on DIFFERENT missing-status
    'sides (the original baseline rule). Default True keeps
    'today's behaviour; set Control!H59 to FALSE to disable
    'inter-book set-off entirely.
    allowInterBookSetoff = ZeroNetControlBoolean( _
        "H74", True)

    'Allow GSTIN-wise aggregation to fall back to state code
    'plus normalized vendor name when exact-GSTIN aggregation
    '(Pass 3-5) leaves a residual on only one side. Default
    'False; set Control!H60 to TRUE to enable Pass 5B.
    allowAggregationFallback = ZeroNetControlBoolean( _
        "H75", False)

    'Exact GSTIN aggregation switch and tolerances (Control H76-H79).
    MATCH_TOLERANCE = ZeroNetControlNumber("H76", 5#)
    AMOUNT_TOLERANCE = ZeroNetControlNumber("H77", 1#)
    INVOICE_VALUE_TOLERANCE = ZeroNetControlNumber("H78", 1#)
    gEnableExactAgg = ZeroNetControlBoolean("H79", True)
        
     '-------------------------------------------------------
    ' Read NIL TAX classification controls.
    '-------------------------------------------------------
    nilTaxEnabled = ZeroNetControlBoolean( _
        "H70", True)
    
    nilTaxThreshold = SafeNumber( _
        ThisWorkbook.Worksheets("Control") _
            .Range("H71").Value2)
    
    If nilTaxThreshold <= 0 Then
        nilTaxThreshold = 1
    End If
    
    nilTaxStatus = SafeText( _
        ThisWorkbook.Worksheets("Control") _
            .Range("H72").Value2)
    
    If Len(nilTaxStatus) = 0 Then
        nilTaxStatus = "NIL TAX"
    End If

    '-------------------------------------------------------
    ' Stop if eligible Credit Notes still have positive tax.
    ' This prevents invalid aggregation and set-off results.
    '-------------------------------------------------------
    Set wsLog = Nothing
    logRow = 0
    
    Application.StatusBar = "Preparing automation log..."
    
    PrepareLogSheet
    
    '=======================================================
    ' PASS 0: NIL TAX CLASSIFICATION
    '
    ' Eligible residual rows with absolute BK Total Tax below
    ' the Control threshold are classified as NIL TAX before
    ' any invoice, document, GSTIN or CN set-off matching.
    '=======================================================
    If nilTaxEnabled Then
    
        Application.StatusBar = _
            "Classifying NIL TAX rows..."
    
        For i = 1 To UBound(dataValues, 1)
    
            sourceText = NormalizeText( _
                dataValues(i, COL_SOURCE))
    
            statusText = NormalizeText( _
                dataValues(i, COL_STATUS))
    
            rcmText = SafeText( _
                dataValues(i, COL_RCM))
    
            If IsEligibleMissingRow( _
                sourceText, _
                statusText, _
                rcmText) Then
    
                totalTax = SafeNumber( _
                    dataValues(i, COL_TOTAL_TAX))
    
                If Abs(totalTax) < nilTaxThreshold Then
    
                    sheetRow = i + 1
    
                    ws.Cells( _
                        sheetRow, COL_STATUS).value = _
                        nilTaxStatus
    
                    ws.Cells( _
                        sheetRow, COL_ACTION).value = _
                        "Remove from residual missing queue; " & _
                        "classified as NIL TAX"
    
                    ws.Cells( _
                        sheetRow, COL_BASIS).value = _
                        "Absolute BK Total Tax = " & _
                        Format$(Abs(totalTax), "0.00") & _
                        "; NIL TAX threshold = less than " & _
                        Format$(nilTaxThreshold, "0.00") & "."
    
                    ws.Cells( _
                        sheetRow, COL_NOTES).value = _
                        AddText( _
                            SafeText(ws.Cells( _
                                sheetRow, _
                                COL_NOTES).Value2), _
                            "Automatically classified as NIL TAX")
    
                    AddLogEntry _
                        "Pass 0 - NIL TAX", _
                        sheetRow, _
                        SupplierGSTINFromRow( _
                            dataValues, _
                            i, _
                            statusText), _
                        DocNoFromRow( _
                            dataValues, _
                            i, _
                            statusText), _
                        statusText, _
                        nilTaxStatus, _
                        "Absolute BK Total Tax = " & _
                        Format$(Abs(totalTax), "0.00") & _
                        "; threshold = less than " & _
                        Format$(nilTaxThreshold, "0.00")
    
                    dataValues( _
                        i, COL_STATUS) = _
                        nilTaxStatus
    
                    nilTaxRows = nilTaxRows + 1
    
                End If
    
            End If
    
        Next i
    
    End If
    
    'Run CN validation after NIL TAX rows are removed.
    ValidateCreditNoteSigns dataValues, colTreatment
    Set gstinTotals = CreateObject("Scripting.Dictionary")
    Set matchedGSTINs = CreateObject("Scripting.Dictionary")
    Set fallbackAggTotals = CreateObject("Scripting.Dictionary")
    Set matchedFallbackKeys = CreateObject("Scripting.Dictionary")

    gstinTotals.CompareMode = vbTextCompare
    matchedGSTINs.CompareMode = vbTextCompare
    fallbackAggTotals.CompareMode = vbTextCompare
    matchedFallbackKeys.CompareMode = vbTextCompare


    '=======================================================
    ' PASS 1: BANK VENDOR CLASSIFICATION
    '=======================================================
    Application.StatusBar = _
        "Classifying bank vendor rows..."

    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText( _
            dataValues(i, COL_SOURCE))

        statusText = NormalizeText( _
            dataValues(i, COL_STATUS))

        rcmText = SafeText( _
            dataValues(i, COL_RCM))

        If IsEligibleMissingRow( _
            sourceText, statusText, rcmText) Then

            vendorName = VendorFromRow( _
                dataValues, i, statusText)

            If IsBankVendor(vendorName) Then

                sheetRow = i + 1

                ws.Cells(sheetRow, COL_STATUS).value = _
                    "BANK"

                ws.Cells(sheetRow, COL_ACTION).value = _
                    "Classified as bank vendor; review under " & _
                    "bank-specific treatment"

                ws.Cells(sheetRow, COL_BASIS).value = _
                    "Vendor name qualifies as a bank: " & _
                    vendorName

                ws.Cells(sheetRow, COL_NOTES).value = AddText( _
                    SafeText(ws.Cells( _
                        sheetRow, COL_NOTES).Value2), _
                    "Automatically classified as BANK")

                AddLogEntry _
                    "Pass 1 - Bank Rule", _
                    sheetRow, _
                    SupplierGSTINFromRow( _
                        dataValues, i, statusText), _
                    DocNoFromRow( _
                        dataValues, i, statusText), _
                    statusText, _
                    "BANK", _
                    "Vendor name qualifies as a bank: " & _
                    vendorName

                dataValues(i, COL_STATUS) = "BANK"

                bankRows = bankRows + 1

            End If

        End If

    Next i


    '=======================================================
    ' PASS 1A: SAME-BOOK COMBINATION SET-OFF (runs before any
    ' cross-book matching)
    '
    ' Within one Supplier GSTIN and one book (Missing in
    ' GSTR-2B, or Missing in Books), whole Invoices / Debit
    ' Notes and Credit Notes that add up to zero (within
    ' Control!H56) are set off together, however many
    ' documents are needed. Whole documents only.
    '=======================================================

    '=======================================================
    ' PASS 1B: INVOICE NUMBER ONE-TO-ONE MATCH
    '
    ' Pair Missing in Books and Missing in GSTR-2B rows
    ' having the same normalized Supplier GSTIN and invoice
    ' number.
    '
    ' Clean MATCHED requires:
    '   Tax difference <= Rs 1.00
    '   AND
    '   Invoice Value difference <= Rs 1.00
    '
    ' Otherwise:
    '   INVOICE MATCHED - AMOUNT DIFFERENCE
    '=======================================================
    Application.StatusBar = _
        "Matching rows by Supplier GSTIN and invoice number..."

    Set booksBuckets = CreateObject("Scripting.Dictionary")
    Set gstnBuckets = CreateObject("Scripting.Dictionary")

    booksBuckets.CompareMode = vbTextCompare
    gstnBuckets.CompareMode = vbTextCompare

    '-------------------------------------------------------
    ' Build invoice-number buckets
    '-------------------------------------------------------
    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText( _
            dataValues(i, COL_SOURCE))

        statusText = NormalizeText( _
            dataValues(i, COL_STATUS))

        rcmText = SafeText( _
            dataValues(i, COL_RCM))

        If IsEligibleMissingRow( _
            sourceText, statusText, rcmText) Then

            supplierGSTIN = SupplierGSTINFromRow( _
                dataValues, i, statusText)

            docNo = NormalizeInvoiceNo( _
                DocNoFromRow(dataValues, i, statusText))

            If Len(supplierGSTIN) > 0 And _
               Len(docNo) > 0 Then

                bucketKey = supplierGSTIN & "|" & docNo

                If statusText = "MISSING IN BOOKS" Then

                    AddRowToBucket _
                        booksBuckets, bucketKey, i

                ElseIf statusText = _
                    "MISSING IN GSTR-2B" Then

                    AddRowToBucket _
                        gstnBuckets, bucketKey, i

                End If

            End If

        End If

    Next i

    '-------------------------------------------------------
    ' Pair rows within matching buckets
    '-------------------------------------------------------
    For Each key In booksBuckets.keys

        bucketKey = CStr(key)

        If gstnBuckets.Exists(bucketKey) Then

            Set bCol = booksBuckets(bucketKey)
            Set gCol = gstnBuckets(bucketKey)

            ReDim usedG(1 To gCol.Count)

            supplierGSTIN = Left$( _
                bucketKey, InStr(1, bucketKey, "|") - 1)

            For bIdx = 1 To bCol.Count

                booksRow = CLng(bCol.item(bIdx))
                booksVendor = VendorFromRow( _
                    dataValues, _
                    booksRow, _
                    "MISSING IN BOOKS")

                taxBooks = SafeNumber( _
                    dataValues( _
                        booksRow, COL_TOTAL_TAX))

                invValBooks = InvoiceValueFromRow( _
                    dataValues, _
                    booksRow, _
                    "MISSING IN BOOKS")

                For gIdx = 1 To gCol.Count

                    If Not usedG(gIdx) Then

                        gstnRow = CLng(gCol.item(gIdx))
                        
                        gstnVendor = VendorFromRow( _
                            dataValues, _
                            gstnRow, _
                            "MISSING IN GSTR-2B")

                        taxGstn = SafeNumber( _
                            dataValues( _
                                gstnRow, COL_TOTAL_TAX))

                        invValGstn = InvoiceValueFromRow( _
                            dataValues, _
                            gstnRow, _
                            "MISSING IN GSTR-2B")

                        taxDifference = Round2( _
                            Abs(taxBooks - taxGstn))

                        invoiceDifference = Round2( _
                            Abs(invValBooks - invValGstn))

                        If taxDifference <= _
                                AMOUNT_TOLERANCE And _
                           invoiceDifference <= _
                                INVOICE_VALUE_TOLERANCE Then

                            matchStatus = _
                                STATUS_INVOICE_MATCH

                            invoiceMatchRows = _
                                invoiceMatchRows + 2

                        Else

                            matchStatus = _
                                STATUS_INVOICE_MATCH_DIFF

                            invoiceMatchDiffRows = _
                                invoiceMatchDiffRows + 2

                        End If

                        usedG(gIdx) = True

                        displayDocNo = DocNoFromRow( _
                            dataValues, _
                            booksRow, _
                            "MISSING IN BOOKS")

                        If Len(displayDocNo) = 0 Then

                            displayDocNo = DocNoFromRow( _
                                dataValues, _
                                gstnRow, _
                                "MISSING IN GSTR-2B")

                        End If

                        '-----------------------------------
                        ' Update Missing in Books row
                        '-----------------------------------
                        sheetRow = booksRow + 1

                        ws.Cells( _
                            sheetRow, COL_STATUS).value = _
                            matchStatus

                        ws.Cells( _
                            sheetRow, COL_ACTION).value = _
                            "Remove from residual missing " & _
                            "queue; matched one-to-one by " & _
                            "invoice number against sheet row " & _
                            CStr(gstnRow + 1)

                        ws.Cells( _
                            sheetRow, COL_BASIS).value = _
                            "Supplier GSTIN " & supplierGSTIN & _
                            ": Invoice No '" & displayDocNo & _
                            "' matched against sheet row " & _
                            CStr(gstnRow + 1) & _
                            "; Tax diff = " & _
                            Format$(taxDifference, "0.00") & _
                            "; Invoice Value diff = " & _
                            Format$(invoiceDifference, "0.00") & _
                            "; tolerance = " & _
                            Format$(AMOUNT_TOLERANCE, "0.00") & "."

                        ws.Cells( _
                            sheetRow, COL_NOTES).value = AddText( _
                            SafeText(ws.Cells( _
                                sheetRow, COL_NOTES).Value2), _
                            "Automatically matched by invoice " & _
                            "number against sheet row " & _
                            CStr(gstnRow + 1))

                        AddLogEntry _
                            "Pass 1B - Invoice No Match", _
                            booksRow + 1, _
                            supplierGSTIN, _
                            displayDocNo, _
                            "MISSING IN BOOKS", _
                            matchStatus, _
                            "Matched against sheet row " & _
                            CStr(gstnRow + 1) & _
                            "; Tax diff = " & _
                            Format$(taxDifference, "0.00") & _
                            "; Invoice Value diff = " & _
                            Format$(invoiceDifference, "0.00")

                        '-----------------------------------
                        ' Update Missing in GSTR-2B row
                        '-----------------------------------
                        sheetRow = gstnRow + 1

                        ws.Cells( _
                            sheetRow, COL_STATUS).value = _
                            matchStatus

                        ws.Cells( _
                            sheetRow, COL_ACTION).value = _
                            "Remove from residual missing " & _
                            "queue; matched one-to-one by " & _
                            "invoice number against sheet row " & _
                            CStr(booksRow + 1)

                        ws.Cells( _
                            sheetRow, COL_BASIS).value = _
                            "Supplier GSTIN " & supplierGSTIN & _
                            ": Invoice No '" & displayDocNo & _
                            "' matched against sheet row " & _
                            CStr(booksRow + 1) & _
                            "; Tax diff = " & _
                            Format$(taxDifference, "0.00") & _
                            "; Invoice Value diff = " & _
                            Format$(invoiceDifference, "0.00") & _
                            "; tolerance = " & _
                            Format$(AMOUNT_TOLERANCE, "0.00") & "."

                        ws.Cells( _
                            sheetRow, COL_NOTES).value = AddText( _
                            SafeText(ws.Cells( _
                                sheetRow, COL_NOTES).Value2), _
                            "Automatically matched by invoice " & _
                            "number against sheet row " & _
                            CStr(booksRow + 1))

                        AddLogEntry _
                            "Pass 1B - Invoice No Match", _
                            gstnRow + 1, _
                            supplierGSTIN, _
                            displayDocNo, _
                            "MISSING IN GSTR-2B", _
                            matchStatus, _
                            "Matched against sheet row " & _
                            CStr(booksRow + 1) & _
                            "; Tax diff = " & _
                            Format$(taxDifference, "0.00") & _
                            "; Invoice Value diff = " & _
                            Format$(invoiceDifference, "0.00")

                        'Mark both rows as consumed.
                        dataValues( _
                            booksRow, COL_STATUS) = matchStatus

                        dataValues( _
                            gstnRow, COL_STATUS) = matchStatus

                        Exit For

                    End If

                Next gIdx

            Next bIdx

        End If

    Next key

    '=======================================================
    ' PASS 1B2 / 1B3 / 1B4: KEYED MATCHING
    '=======================================================
    Application.StatusBar = _
        "Matching on relaxed document, vendor and GSTIN keys..."

    RunKeyedMissingMatch _
        ws, dataValues, "DOC_RELAXED", relaxedDocRows

    RunKeyedMissingMatch _
        ws, dataValues, "NOGSTIN_VENDOR_DOC", noGstinRows

    RunKeyedMissingMatch _
        ws, dataValues, "VENDOR_DOC", vendorDocRows

    '=======================================================
    ' PASS 1C: SAME GSTIN, DIFFERENT DOCUMENT
    '=======================================================
    Application.StatusBar = _
        "Matching same GSTIN and amount with different documents..."

    RunAdditionalMissingMatch _
        ws, _
        dataValues, _
        "DOCUMENT_DIFFERENT", _
        documentDifferentRows


    '=======================================================
    ' PASS 1D: DIFFERENT GSTIN
    '=======================================================
    Application.StatusBar = _
        "Matching vendor and amount where GSTIN differs..."

    RunAdditionalMissingMatch _
        ws, _
        dataValues, _
        "GSTIN_DIFFERENT", _
        gstinDifferentRows


    '=======================================================
    ' PASS 1E: BASE INVOICE + SUFFIX INVOICE SERIES
    '
    ' Examples:
    '   17, 17-A, 17-B
    '   56, 56-A, 56-B
    '
    ' Requires:
    '   Same self GSTIN
    '   Same supplier GSTIN
    '   Same section
    '   Same normalized vendor
    '   Same document type
    '   Same document date
    '   At least one base document and one suffixed document
    '   Tax components and total tax residual within tolerance
    '=======================================================
    Application.StatusBar = _
        "Matching base invoices with invoice suffix series..."

    RunInvoiceSeriesResidualMatch _
        ws, _
        dataValues, _
        colTreatment, _
        invoiceSeriesRows


    '=======================================================
    ' PASS 2: INVOICE/DN AGAINST CREDIT NOTE SET-OFF
    '
    ' Requirements:
    '   Same Supplier GSTIN
    '   Regular Invoice or Debit Note has positive BK
    '   Credit Note has negative BK
    '   Absolute difference is within Control!H56
    '=======================================================
    Application.StatusBar = _
        "Matching Invoices and Debit Notes against Credit Notes..."

    Set invoiceBuckets = _
        CreateObject("Scripting.Dictionary")

    Set creditNoteBuckets = _
        CreateObject("Scripting.Dictionary")

    invoiceBuckets.CompareMode = vbTextCompare
    creditNoteBuckets.CompareMode = vbTextCompare

    '-------------------------------------------------------
    ' Build Invoice/DN and Credit Note buckets.
    '
    ' Amount is not included in the bucket key because the
    ' closest amount is selected using the manual tolerance.
    '-------------------------------------------------------
    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText( _
            dataValues(i, COL_SOURCE))

        statusText = NormalizeText( _
            dataValues(i, COL_STATUS))

        rcmText = SafeText( _
            dataValues(i, COL_RCM))

        If IsEligibleMissingRow( _
            sourceText, statusText, rcmText) Then

            supplierGSTIN = SupplierGSTINFromRow( _
                dataValues, i, statusText)

            docType = ResolveDocType( _
                dataValues, _
                i, _
                COL_DOC_TYPE, _
                colTreatment)

            If Len(supplierGSTIN) > 0 Then

                '-------------------------------------------
                ' Positive Invoice or Debit Note
                '-------------------------------------------
                If docType = "REGULAR" Or _
                   docType = "DN" Then

                    invoiceAmount = SafeNumber( _
                        dataValues( _
                            i, COL_TOTAL_TAX))

                    If invoiceAmount > 0 Then

                        bucketKey = supplierGSTIN

                        AddRowToBucket _
                            invoiceBuckets, _
                            bucketKey, _
                            i

                    End If

                '-------------------------------------------
                ' Negative Credit Note
                '-------------------------------------------
                ElseIf docType = "CN" Then
                
                    creditNoteAmount = SafeNumber( _
                        dataValues( _
                            i, COL_TOTAL_TAX))
                
                    If creditNoteAmount < 0 Then
                
                        bucketKey = supplierGSTIN
                
                        AddRowToBucket _
                            creditNoteBuckets, _
                            bucketKey, _
                            i
                
                    End If
                
                End If
                
            End If

        End If

    Next i

    '-------------------------------------------------------
    ' Match each Credit Note against the closest positive
    ' Invoice or Debit Note within the manual tolerance.
    '-------------------------------------------------------
    For Each key In creditNoteBuckets.keys

        bucketKey = CStr(key)

        If invoiceBuckets.Exists(bucketKey) Then

            Set creditNoteRows = _
                creditNoteBuckets(bucketKey)

            Set invoiceRows = _
                invoiceBuckets(bucketKey)

            Do While creditNoteRows.Count > 0 And _
                     invoiceRows.Count > 0

                '-------------------------------------------
                ' Take the next Credit Note.
                '-------------------------------------------
                creditNoteRow = CLng( _
                    creditNoteRows.item(1))

                creditNoteAmount = SafeNumber( _
                    dataValues( _
                        creditNoteRow, COL_TOTAL_TAX))
                        
                oldStatusCN = NormalizeText( _
                    dataValues( _
                        creditNoteRow, _
                        COL_STATUS))

                '-------------------------------------------
                ' Find the closest Invoice or Debit Note
                ' within the selected tolerance.
                '-------------------------------------------
                bestInvoiceIndex = 0
                bestDifference = _
                    setoffTolerance + 0.000001

                For bIdx = 1 To invoiceRows.Count

                    invoiceRow = CLng( _
                        invoiceRows.item(bIdx))
                        
                    oldStatusInv = NormalizeText( _
                        dataValues( _
                            invoiceRow, _
                            COL_STATUS))

                    invoiceAmount = SafeNumber( _
                        dataValues( _
                            invoiceRow, COL_TOTAL_TAX))

                    candidateDifference = Round2( _
                        Abs( _
                            invoiceAmount + _
                            creditNoteAmount))

                    If candidateDifference <= _
                            setoffTolerance And _
                       candidateDifference < _
                            bestDifference Then

                        bestDifference = _
                            candidateDifference

                        bestInvoiceIndex = bIdx

                    End If

                Next bIdx

                'The Credit Note has now been checked.
                creditNoteRows.Remove 1

                'If no qualifying positive document was
                'found, leave the row for later aggregation.
                If bestInvoiceIndex = 0 Then
                    GoTo NextCreditNote
                End If

                invoiceRow = CLng( _
                    invoiceRows.item( _
                        bestInvoiceIndex))

                invoiceRows.Remove _
                    bestInvoiceIndex

                supplierGSTIN = bucketKey
                
                invoiceAmount = SafeNumber( _
                    dataValues( _
                        invoiceRow, COL_TOTAL_TAX))

                creditNoteAmount = SafeNumber( _
                    dataValues( _
                        creditNoteRow, COL_TOTAL_TAX))

                positiveDocType = ResolveDocType( _
                    dataValues, _
                    invoiceRow, _
                    COL_DOC_TYPE, _
                    colTreatment)

                If positiveDocType = "DN" Then

                    positiveDocLabel = _
                        "Debit Note"

                Else

                    positiveDocLabel = _
                        "Invoice"

                End If
                
                oldStatusCN = NormalizeText( _
                    dataValues( _
                        creditNoteRow, _
                        COL_STATUS))
                
                oldStatusInv = NormalizeText( _
                    dataValues( _
                        invoiceRow, _
                        COL_STATUS))

                '-------------------------------------------
                ' Final type, sign and tolerance safeguard.
                '-------------------------------------------
                candidateDifference = Round2( _
                    Abs( _
                        invoiceAmount + _
                        creditNoteAmount))

                If ((oldStatusInv = oldStatusCN And _
                        allowSameStatusSetoff) Or _
                    (oldStatusInv <> oldStatusCN And _
                        allowInterBookSetoff)) And _
                   (positiveDocType = "REGULAR" Or _
                    positiveDocType = "DN") And _
                   invoiceAmount > 0 And _
                   creditNoteAmount < 0 And _
                   candidateDifference <= setoffTolerance Then
   
                    oldStatusCN = NormalizeText( _
                        dataValues( _
                            creditNoteRow, _
                            COL_STATUS))

                    oldStatusInv = NormalizeText( _
                        dataValues( _
                            invoiceRow, _
                            COL_STATUS))

                    sameBookSetoff = _
                        (StrComp(oldStatusInv, oldStatusCN, _
                            vbTextCompare) = 0)

                    If sameBookSetoff Then
                        setoffStatusLabel = STATUS_SETOFF_SAME_BOOK
                    Else
                        setoffStatusLabel = STATUS_SETOFF_INTER_BOOK
                    End If

                    '---------------------------------------
                    ' Update Credit Note row
                    '---------------------------------------
                    sheetRow = creditNoteRow + 1

                    ws.Cells( _
                        sheetRow, COL_STATUS).value = _
                        setoffStatusLabel

                    ws.Cells( _
                        sheetRow, COL_ACTION).value = _
                        "Remove from residual missing " & _
                        "queue; matched one-to-one " & _
                        "against a " & _
                        positiveDocLabel & _
                        " within the selected tax tolerance"

                    ws.Cells( _
                        sheetRow, COL_BASIS).value = _
                        "Supplier GSTIN " & _
                        supplierGSTIN & _
                        ": Credit Note at sheet row " & _
                        CStr(sheetRow) & _
                        " nets against " & _
                        positiveDocLabel & _
                        " at sheet row " & _
                        CStr(invoiceRow + 1) & _
                        "; " & positiveDocLabel & _
                        " BK Total Tax = " & _
                        Format$( _
                            invoiceAmount, "0.00") & _
                        "; Credit Note BK Total Tax = " & _
                        Format$( _
                            creditNoteAmount, "0.00") & _
                        "; absolute difference = " & _
                        Format$( _
                            candidateDifference, "0.00") & _
                        "; tolerance = " & _
                        Format$( _
                            setoffTolerance, "0.00") & "."

                    ws.Cells( _
                        sheetRow, COL_NOTES).value = _
                        AddText( _
                            SafeText( _
                                ws.Cells( _
                                    sheetRow, _
                                    COL_NOTES).Value2), _
                            "Automatically matched " & _
                            "one-to-one against " & _
                            positiveDocLabel & _
                            " at sheet row " & _
                            CStr(invoiceRow + 1))

                    AddLogEntry _
                        "Pass 2 - " & _
                        positiveDocLabel & _
                        "/CN Setoff", _
                        creditNoteRow + 1, _
                        supplierGSTIN, _
                        DocNoFromRow( _
                            dataValues, _
                            creditNoteRow, _
                            oldStatusCN), _
                        oldStatusCN, _
                        setoffStatusLabel, _
                        "Credit Note nets against " & _
                        positiveDocLabel & _
                        " at sheet row " & _
                        CStr(invoiceRow + 1) & _
                        "; BK Total Tax = " & _
                        Format$( _
                            creditNoteAmount, "0.00") & _
                        "; difference = " & _
                        Format$( _
                            candidateDifference, "0.00") & _
                        "; tolerance = " & _
                        Format$( _
                            setoffTolerance, "0.00")

                    '---------------------------------------
                    ' Update Invoice or Debit Note row
                    '---------------------------------------
                    sheetRow = invoiceRow + 1

                    ws.Cells( _
                        sheetRow, COL_STATUS).value = _
                        setoffStatusLabel

                    ws.Cells( _
                        sheetRow, COL_ACTION).value = _
                        "Remove from residual missing " & _
                        "queue; matched one-to-one " & _
                        "against a Credit Note within " & _
                        "the selected tax tolerance"

                    ws.Cells( _
                        sheetRow, COL_BASIS).value = _
                        "Supplier GSTIN " & _
                        supplierGSTIN & _
                        ": " & positiveDocLabel & _
                        " at sheet row " & _
                        CStr(sheetRow) & _
                        " nets against Credit Note at " & _
                        "sheet row " & _
                        CStr(creditNoteRow + 1) & _
                        "; " & positiveDocLabel & _
                        " BK Total Tax = " & _
                        Format$( _
                            invoiceAmount, "0.00") & _
                        "; Credit Note BK Total Tax = " & _
                        Format$( _
                            creditNoteAmount, "0.00") & _
                        "; absolute difference = " & _
                        Format$( _
                            candidateDifference, "0.00") & _
                        "; tolerance = " & _
                        Format$( _
                            setoffTolerance, "0.00") & "."

                    ws.Cells( _
                        sheetRow, COL_NOTES).value = _
                        AddText( _
                            SafeText( _
                                ws.Cells( _
                                    sheetRow, _
                                    COL_NOTES).Value2), _
                            "Automatically matched " & _
                            "one-to-one against Credit " & _
                            "Note at sheet row " & _
                            CStr(creditNoteRow + 1))

                    AddLogEntry _
                        "Pass 2 - " & _
                        positiveDocLabel & _
                        "/CN Setoff", _
                        invoiceRow + 1, _
                        supplierGSTIN, _
                        DocNoFromRow( _
                            dataValues, _
                            invoiceRow, _
                            oldStatusInv), _
                        oldStatusInv, _
                        setoffStatusLabel, _
                        positiveDocLabel & _
                        " nets against Credit Note at " & _
                        "sheet row " & _
                        CStr(creditNoteRow + 1) & _
                        "; BK Total Tax = " & _
                        Format$( _
                            invoiceAmount, "0.00") & _
                        "; difference = " & _
                        Format$( _
                            candidateDifference, "0.00") & _
                        "; tolerance = " & _
                        Format$( _
                            setoffTolerance, "0.00")

                    dataValues( _
                        creditNoteRow, COL_STATUS) = _
                        setoffStatusLabel

                    dataValues( _
                        invoiceRow, COL_STATUS) = _
                        setoffStatusLabel

                    setoffRows = setoffRows + 2

                End If

NextCreditNote:

            Loop

        End If

    Next key
    
        '=======================================================
    ' PASS 2B: STATE CODE AND VENDOR NAME FALLBACK
    '
    ' This pass runs only after exact Supplier GSTIN
    ' matching has been completed.
    '
    ' Requirements:
    '   Supplier GSTINs are different
    '   First two Supplier GSTIN digits are the same
    '   Normalized vendor names are the same
    '   Missing statuses are the same
    '   Invoice or Debit Note has positive BK tax
    '   Credit Note has negative BK tax
    '   Tax difference is within Control!H56
    '   Rule is enabled through Control!H57
    '=======================================================
    If allowStateVendorFallback Then

        Application.StatusBar = _
            "Matching by GSTIN state code and vendor name..."

        Set invoiceBuckets = _
            CreateObject("Scripting.Dictionary")

        Set creditNoteBuckets = _
            CreateObject("Scripting.Dictionary")

        invoiceBuckets.CompareMode = vbTextCompare
        creditNoteBuckets.CompareMode = vbTextCompare

        '---------------------------------------------------
        ' Build fallback buckets from rows that remain
        ' eligible after the exact-GSTIN set-off pass.
        '---------------------------------------------------
        For i = 1 To UBound(dataValues, 1)

            sourceText = NormalizeText( _
                dataValues(i, COL_SOURCE))

            statusText = NormalizeText( _
                dataValues(i, COL_STATUS))

            rcmText = SafeText( _
                dataValues(i, COL_RCM))

            If IsEligibleMissingRow( _
                sourceText, _
                statusText, _
                rcmText) Then

                supplierGSTIN = SupplierGSTINFromRow( _
                    dataValues, _
                    i, _
                    statusText)

                vendorName = VendorFromRow( _
                    dataValues, _
                    i, _
                    statusText)

                docType = ResolveDocType( _
                    dataValues, _
                    i, _
                    COL_DOC_TYPE, _
                    colTreatment)

                fallbackKey = StateSetoffKey( _
                    dataValues, _
                    i, _
                    statusText)

                If Len(fallbackKey) > 0 Then

                    '---------------------------------------
                    ' Positive Invoice or Debit Note
                    '---------------------------------------
                    If docType = "REGULAR" Or _
                       docType = "DN" Then

                        invoiceAmount = SafeNumber( _
                            dataValues( _
                                i, _
                                COL_TOTAL_TAX))

                        If invoiceAmount > 0 Then

                            AddRowToBucket _
                                invoiceBuckets, _
                                fallbackKey, _
                                i

                        End If

                    '---------------------------------------
                    ' Negative Credit Note
                    '---------------------------------------
                    ElseIf docType = "CN" Then

                        creditNoteAmount = SafeNumber( _
                            dataValues( _
                                i, _
                                COL_TOTAL_TAX))

                        If creditNoteAmount < 0 Then

                            AddRowToBucket _
                                creditNoteBuckets, _
                                fallbackKey, _
                                i

                        End If

                    End If

                End If

            End If

        Next i

        '---------------------------------------------------
        ' Match Credit Notes against the closest positive
        ' Invoice or Debit Note within the tolerance.
        '---------------------------------------------------
        For Each key In creditNoteBuckets.keys

            fallbackKey = CStr(key)

            If invoiceBuckets.Exists(fallbackKey) Then

                Set creditNoteRows = _
                    creditNoteBuckets(fallbackKey)

                Set invoiceRows = _
                    invoiceBuckets(fallbackKey)

                Do While creditNoteRows.Count > 0 And _
                         invoiceRows.Count > 0

                    creditNoteRow = CLng( _
                        creditNoteRows.item(1))

                    creditNoteAmount = SafeNumber( _
                        dataValues( _
                            creditNoteRow, _
                            COL_TOTAL_TAX))

                    creditSupplierGSTIN = _
                        SupplierGSTINFromRow( _
                            dataValues, _
                            creditNoteRow, _
                            NormalizeText( _
                                dataValues( _
                                    creditNoteRow, _
                                    COL_STATUS)))
                                    
                    oldStatusCN = NormalizeText( _
                        dataValues(creditNoteRow, COL_STATUS))

                    creditVendorName = VendorFromRow( _
                        dataValues, creditNoteRow, oldStatusCN)

                    bestInvoiceIndex = 0

                    bestDifference = _
                        setoffTolerance + 0.000001

                    '---------------------------------------
                    ' Locate the closest eligible positive
                    ' document having a different full GSTIN.
                    '---------------------------------------
                    For bIdx = 1 To invoiceRows.Count

                        invoiceRow = CLng( _
                            invoiceRows.item(bIdx))
                            
                        oldStatusInv = NormalizeText( _
                            dataValues(invoiceRow, COL_STATUS))

                        positiveVendorName = VendorFromRow( _
                            dataValues, invoiceRow, oldStatusInv)

                        invoiceAmount = SafeNumber( _
                            dataValues( _
                                invoiceRow, _
                                COL_TOTAL_TAX))

                        positiveSupplierGSTIN = _
                            SupplierGSTINFromRow( _
                                dataValues, _
                                invoiceRow, _
                                NormalizeText( _
                                    dataValues( _
                                        invoiceRow, _
                                        COL_STATUS)))

                        candidateDifference = Round2( _
                            Abs( _
                                invoiceAmount + _
                                creditNoteAmount))

                        If StrComp( _
                            positiveSupplierGSTIN, _
                            creditSupplierGSTIN, _
                            vbTextCompare) <> 0 Then

                        If ((oldStatusInv = oldStatusCN And _
                                allowSameStatusSetoff) Or _
                            (oldStatusInv <> oldStatusCN And _
                                allowInterBookSetoff)) And _
                           candidateDifference <= setoffTolerance And _
                           candidateDifference < bestDifference And _
                           FallbackEntityAgrees( _
                               positiveSupplierGSTIN, _
                               creditSupplierGSTIN, _
                               positiveVendorName, _
                               creditVendorName) Then
                           
                                bestDifference = _
                                    candidateDifference

                                bestInvoiceIndex = bIdx

                            End If

                        End If

                    Next bIdx

                    'The Credit Note has been evaluated.
                    creditNoteRows.Remove 1

                    If bestInvoiceIndex = 0 Then
                        GoTo NextFallbackCreditNote
                    End If

                    invoiceRow = CLng( _
                        invoiceRows.item( _
                            bestInvoiceIndex))

                    invoiceRows.Remove _
                        bestInvoiceIndex

                    invoiceAmount = SafeNumber( _
                        dataValues( _
                            invoiceRow, _
                            COL_TOTAL_TAX))

                    creditNoteAmount = SafeNumber( _
                        dataValues( _
                            creditNoteRow, _
                            COL_TOTAL_TAX))

                    candidateDifference = Round2( _
                        Abs( _
                            invoiceAmount + _
                            creditNoteAmount))

                    oldStatusInv = NormalizeText( _
                        dataValues( _
                            invoiceRow, _
                            COL_STATUS))

                    oldStatusCN = NormalizeText( _
                        dataValues( _
                            creditNoteRow, _
                            COL_STATUS))

                    positiveSupplierGSTIN = _
                        SupplierGSTINFromRow( _
                            dataValues, _
                            invoiceRow, _
                            oldStatusInv)

                    creditSupplierGSTIN = _
                        SupplierGSTINFromRow( _
                            dataValues, _
                            creditNoteRow, _
                            oldStatusCN)

                    positiveVendorName = VendorFromRow( _
                        dataValues, _
                        invoiceRow, _
                        oldStatusInv)

                    creditVendorName = VendorFromRow( _
                        dataValues, _
                        creditNoteRow, _
                        oldStatusCN)

                    positiveDocType = ResolveDocType( _
                        dataValues, _
                        invoiceRow, _
                        COL_DOC_TYPE, _
                        colTreatment)

                    If positiveDocType = "DN" Then

                        positiveDocLabel = _
                            "Debit Note"

                    Else

                        positiveDocLabel = _
                            "Invoice"

                    End If
                    '---------------------------------------
                    ' Final fallback safeguard.
                    ' Two different GSTINs may be netted only
                    ' when they belong to the same entity: same
                    ' PAN, or vendor names that are the same
                    ' after normalisation / spelling tolerance.
                    ' (Matching on state code + amount alone
                    ' paired unrelated vendors.)
                    '---------------------------------------
                    If Left$( _
                        positiveSupplierGSTIN, _
                        2) = _
                       Left$( _
                        creditSupplierGSTIN, _
                        2) And _
                       StrComp( _
                            positiveSupplierGSTIN, _
                            creditSupplierGSTIN, _
                            vbTextCompare) <> 0 And _
                       invoiceAmount > 0 And _
                       creditNoteAmount < 0 And _
                       candidateDifference <= _
                            setoffTolerance And _
                       FallbackEntityAgrees( _
                            positiveSupplierGSTIN, _
                            creditSupplierGSTIN, _
                            positiveVendorName, _
                            creditVendorName) Then

                        vendorNamesMatch = MK_VendorsAgree( _
                            positiveVendorName, _
                            creditVendorName, _
                            VENDOR_SIMILARITY_MIN)

                        sameBookSetoff = _
                            (StrComp(oldStatusInv, oldStatusCN, _
                                vbTextCompare) = 0)

                        If Not vendorNamesMatch Then
                            fallbackStatus = STATUS_SETOFF_VENDOR_DIFF
                        ElseIf sameBookSetoff Then
                            fallbackStatus = STATUS_SETOFF_SAME_BOOK
                        Else
                            fallbackStatus = STATUS_SETOFF_INTER_BOOK
                        End If

                        '-----------------------------------
                        ' Update Credit Note row
                        '-----------------------------------
                        sheetRow = creditNoteRow + 1

                        ws.Cells(sheetRow, COL_STATUS).value = fallbackStatus

                        actionMsg = "Remove from residual missing queue; matched by GSTIN state code"
                        If vendorNamesMatch Then
                            actionMsg = actionMsg & " and vendor name against " & positiveDocLabel
                        Else
                            actionMsg = actionMsg & " (vendor name differs - review) against " & positiveDocLabel
                        End If
                        actionMsg = actionMsg & " at sheet row " & CStr(invoiceRow + 1)

                        ws.Cells(sheetRow, COL_ACTION).value = actionMsg

                        basisMsg = "Fallback set-off: Supplier GSTIN " & creditSupplierGSTIN
                        basisMsg = basisMsg & " matched with Supplier GSTIN " & positiveSupplierGSTIN
                        basisMsg = basisMsg & " because state code '" & Left$(creditSupplierGSTIN, 2) & "' agrees;"
                        basisMsg = basisMsg & " Credit Note BK Tax = " & Format$(creditNoteAmount, "0.00")
                        basisMsg = basisMsg & "; " & positiveDocLabel & " BK Tax = " & Format$(invoiceAmount, "0.00")
                        basisMsg = basisMsg & "; difference = " & Format$(candidateDifference, "0.00")
                        basisMsg = basisMsg & "; tolerance = " & Format$(setoffTolerance, "0.00") & "."
                        If Not vendorNamesMatch Then
                            basisMsg = basisMsg & " NOTE: Vendor names differ ('" & _
                                creditVendorName & "' vs '" & positiveVendorName & _
                                "') - matched on state code and amount only; review recommended."
                        End If

                        ws.Cells(sheetRow, COL_BASIS).value = basisMsg

                        noteMsg = "Automatically matched using same GSTIN state code"
                        If vendorNamesMatch Then
                            noteMsg = noteMsg & " and normalized vendor name"
                        Else
                            noteMsg = noteMsg & " (vendor name differed)"
                        End If
                        noteMsg = noteMsg & " against sheet row " & CStr(invoiceRow + 1)

                        ws.Cells(sheetRow, COL_NOTES).value = AddText( _
                            SafeText(ws.Cells(sheetRow, COL_NOTES).Value2), _
                            noteMsg)

                        logMsg = "Matched against " & positiveDocLabel & " at sheet row " & CStr(invoiceRow + 1)
                        logMsg = logMsg & "; other GSTIN = " & positiveSupplierGSTIN
                        logMsg = logMsg & "; vendor (CN side) = " & creditVendorName
                        logMsg = logMsg & "; vendor (Invoice side) = " & positiveVendorName
                        logMsg = logMsg & "; vendor names match = " & CStr(vendorNamesMatch)
                        logMsg = logMsg & "; difference = " & Format$(candidateDifference, "0.00")

                        AddLogEntry _
                            "Pass 2B - State Setoff", _
                            creditNoteRow + 1, _
                            creditSupplierGSTIN, _
                            DocNoFromRow( _
                                dataValues, _
                                creditNoteRow, _
                                oldStatusCN), _
                            oldStatusCN, _
                            fallbackStatus, _
                            logMsg

                        '-----------------------------------
                        ' Update Invoice or Debit Note row
                        '-----------------------------------
                        sheetRow = invoiceRow + 1

                        ws.Cells(sheetRow, COL_STATUS).value = fallbackStatus

                        actionMsg = "Remove from residual missing queue; matched by GSTIN state code"
                        If vendorNamesMatch Then
                            actionMsg = actionMsg & " and vendor name against Credit Note at sheet row "
                        Else
                            actionMsg = actionMsg & " (vendor name differs - review) against Credit Note at sheet row "
                        End If
                        actionMsg = actionMsg & CStr(creditNoteRow + 1)

                        ws.Cells(sheetRow, COL_ACTION).value = actionMsg

                        basisMsg = "Fallback set-off: Supplier GSTIN " & positiveSupplierGSTIN
                        basisMsg = basisMsg & " matched with Supplier GSTIN " & creditSupplierGSTIN
                        basisMsg = basisMsg & " because state code '" & Left$(positiveSupplierGSTIN, 2) & "' agrees;"
                        basisMsg = basisMsg & " " & positiveDocLabel & " BK Tax = " & Format$(invoiceAmount, "0.00")
                        basisMsg = basisMsg & "; Credit Note BK Tax = " & Format$(creditNoteAmount, "0.00")
                        basisMsg = basisMsg & "; difference = " & Format$(candidateDifference, "0.00")
                        basisMsg = basisMsg & "; tolerance = " & Format$(setoffTolerance, "0.00") & "."
                        If Not vendorNamesMatch Then
                            basisMsg = basisMsg & " NOTE: Vendor names differ ('" & _
                                positiveVendorName & "' vs '" & creditVendorName & _
                                "') - matched on state code and amount only; review recommended."
                        End If

                        ws.Cells(sheetRow, COL_BASIS).value = basisMsg

                        noteMsg = "Automatically matched using same GSTIN state code"
                        If vendorNamesMatch Then
                            noteMsg = noteMsg & " and normalized vendor name"
                        Else
                            noteMsg = noteMsg & " (vendor name differed)"
                        End If
                        noteMsg = noteMsg & " against sheet row " & CStr(creditNoteRow + 1)

                        ws.Cells(sheetRow, COL_NOTES).value = AddText( _
                            SafeText(ws.Cells(sheetRow, COL_NOTES).Value2), _
                            noteMsg)

                        logMsg = "Matched against Credit Note at sheet row " & CStr(creditNoteRow + 1)
                        logMsg = logMsg & "; other GSTIN = " & creditSupplierGSTIN
                        logMsg = logMsg & "; vendor (Invoice side) = " & positiveVendorName
                        logMsg = logMsg & "; vendor (CN side) = " & creditVendorName
                        logMsg = logMsg & "; vendor names match = " & CStr(vendorNamesMatch)
                        logMsg = logMsg & "; difference = " & Format$(candidateDifference, "0.00")

                        AddLogEntry _
                            "Pass 2B - State Setoff", _
                            invoiceRow + 1, _
                            positiveSupplierGSTIN, _
                            DocNoFromRow( _
                                dataValues, _
                                invoiceRow, _
                                oldStatusInv), _
                            oldStatusInv, _
                            fallbackStatus, _
                            logMsg

                        dataValues(creditNoteRow, COL_STATUS) = fallbackStatus
                        dataValues(invoiceRow, COL_STATUS) = fallbackStatus

                        setoffRows = setoffRows + 2

                        If Not vendorNamesMatch Then
                            setoffVendorDiffRows = setoffVendorDiffRows + 2
                        End If

                    End If
NextFallbackCreditNote:

                Loop

            End If

        Next key

    End If


    '=======================================================
    ' PASS 3: GSTIN-WISE RESIDUAL TOTALS
    '
    ' totals(0) = Missing in Books total
    ' totals(1) = Missing in GSTR-2B total
    ' totals(2) = Missing in Books row count
    ' totals(3) = Missing in GSTR-2B row count
    '=======================================================
    Application.StatusBar = _
        "Aggregating residual Total Tax by Supplier GSTIN..."

    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText( _
            dataValues(i, COL_SOURCE))

        statusText = NormalizeText( _
            dataValues(i, COL_STATUS))

        rcmText = SafeText( _
            dataValues(i, COL_RCM))

        If IsEligibleMissingRow( _
            sourceText, statusText, rcmText) Then

            supplierGSTIN = SupplierGSTINFromRow( _
                dataValues, i, statusText)

            If Len(supplierGSTIN) > 0 Then

                totalTax = SafeNumber( _
                    dataValues( _
                        i, COL_TOTAL_TAX))

                If gstinTotals.Exists( _
                    supplierGSTIN) Then

                    totals = gstinTotals( _
                        supplierGSTIN)

                Else

                    totals = Array( _
                        0#, 0#, 0&, 0&)

                End If

                If statusText = _
                    "MISSING IN BOOKS" Then

                    totals(0) = _
                        CDbl(totals(0)) + totalTax

                    totals(2) = _
                        CLng(totals(2)) + 1

                Else

                    totals(1) = _
                        CDbl(totals(1)) + totalTax

                    totals(3) = _
                        CLng(totals(3)) + 1

                End If

                gstinTotals( _
                    supplierGSTIN) = totals

            End If

        End If

    Next i


    '=======================================================
    ' PASS 4: IDENTIFY GSTINS WITHIN RS 5.00
    '=======================================================
    For Each key In gstinTotals.keys

        totals = gstinTotals(CStr(key))

        If CLng(totals(2)) > 0 And _
           CLng(totals(3)) > 0 Then

            difference = Round2( _
                Abs( _
                    CDbl(totals(0)) - _
                    CDbl(totals(1))))

            If gEnableExactAgg And difference <= MATCH_TOLERANCE Then

                matchedGSTINs( _
                    CStr(key)) = True

            End If

        End If

    Next key


    '=======================================================
    ' PASS 5: UPDATE GSTIN AGGREGATION MATCHES
    '=======================================================
    Application.StatusBar = _
        "Updating GSTIN aggregation matches..."

    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText( _
            dataValues(i, COL_SOURCE))

        statusText = NormalizeText( _
            dataValues(i, COL_STATUS))

        rcmText = SafeText( _
            dataValues(i, COL_RCM))

        If IsEligibleMissingRow( _
            sourceText, statusText, rcmText) Then

            supplierGSTIN = SupplierGSTINFromRow( _
                dataValues, i, statusText)

            If Len(supplierGSTIN) > 0 And _
               matchedGSTINs.Exists( _
                    supplierGSTIN) Then

                totals = gstinTotals( _
                    supplierGSTIN)

                difference = Round2( _
                    Abs( _
                        CDbl(totals(0)) - _
                        CDbl(totals(1))))

                sheetRow = i + 1

                ws.Cells( _
                    sheetRow, COL_STATUS).value = _
                    STATUS_AGGREGATE

                ws.Cells( _
                    sheetRow, COL_ACTION).value = _
                    "Remove from residual missing queue; " & _
                    "retain Supplier GSTIN netting evidence"

                ws.Cells( _
                    sheetRow, COL_BASIS).value = _
                    "Supplier GSTIN " & supplierGSTIN & _
                    ": Missing in Books BK Total Tax = " & _
                    Format$(CDbl(totals(0)), "0.00") & _
                    "; Missing in GSTR-2B BK Total Tax = " & _
                    Format$(CDbl(totals(1)), "0.00") & _
                    "; absolute difference = " & _
                    Format$(difference, "0.00") & _
                    "; tolerance = " & _
                    Format$(MATCH_TOLERANCE, "0.00") & "."

                ws.Cells( _
                    sheetRow, COL_NOTES).value = AddText( _
                    SafeText(ws.Cells( _
                        sheetRow, COL_NOTES).Value2), _
                    "Automatically matched using GSTIN-wise " & _
                    "BK Total Tax aggregation")

                AddLogEntry _
                    "Pass 5 - Aggregation Match", _
                    sheetRow, _
                    supplierGSTIN, _
                    DocNoFromRow( _
                        dataValues, i, statusText), _
                    statusText, _
                    STATUS_AGGREGATE, _
                    "GSTIN-wise net: Books = " & _
                    Format$(CDbl(totals(0)), "0.00") & _
                    "; GSTR-2B = " & _
                    Format$(CDbl(totals(1)), "0.00") & _
                    "; difference = " & _
                    Format$(difference, "0.00") & _
                    "; tolerance = " & _
                    Format$(MATCH_TOLERANCE, "0.00")

                dataValues(i, COL_STATUS) = _
                    STATUS_AGGREGATE

                matchedRows = matchedRows + 1

            End If

        End If

    Next i

    '=======================================================
    ' PASS 5B: GSTIN STATE CODE + VENDOR NAME AGGREGATION
    ' FALLBACK
    '
    ' Runs only after exact-GSTIN aggregation (Pass 3-5) is
    ' complete, and only if Control!H60 = TRUE.
    '
    ' Requirements:
    '   Row is still eligible (not already aggregated)
    '   Supplier GSTIN state code (first 2 digits) present
    '   Normalized vendor name present
    '   Combined state+vendor group has rows on BOTH sides
    '   Absolute net difference is within MATCH_TOLERANCE
    '=======================================================
    If allowAggregationFallback Then

        Application.StatusBar = _
            "Aggregating residual Total Tax by GSTIN " & _
            "state code and vendor name..."

        '---------------------------------------------------
        ' Build fallback totals from rows still eligible
        ' after exact-GSTIN aggregation.
        '---------------------------------------------------
        For i = 1 To UBound(dataValues, 1)

            sourceText = NormalizeText( _
                dataValues(i, COL_SOURCE))

            statusText = NormalizeText( _
                dataValues(i, COL_STATUS))

            rcmText = SafeText( _
                dataValues(i, COL_RCM))

            If IsEligibleMissingRow( _
                sourceText, statusText, rcmText) Then

                supplierGSTIN = SupplierGSTINFromRow( _
                    dataValues, i, statusText)

                vendorName = VendorFromRow( _
                    dataValues, i, statusText)

                stateCode = Left$(supplierGSTIN, 2)

                normVendorName = NormalizeVendorKey( _
                    AlphaNumericOnly(vendorName))

                If Len(stateCode) = 2 And _
                   Len(normVendorName) > 0 Then

                    fallbackKey = stateCode & "|" & _
                        normVendorName

                    totalTax = SafeNumber( _
                        dataValues( _
                            i, COL_TOTAL_TAX))

                    If fallbackAggTotals.Exists( _
                        fallbackKey) Then

                        totals = fallbackAggTotals( _
                            fallbackKey)

                    Else

                        totals = Array( _
                            0#, 0#, 0&, 0&)

                    End If

                    If statusText = _
                        "MISSING IN BOOKS" Then

                        totals(0) = _
                            CDbl(totals(0)) + totalTax

                        totals(2) = _
                            CLng(totals(2)) + 1

                    Else

                        totals(1) = _
                            CDbl(totals(1)) + totalTax

                        totals(3) = _
                            CLng(totals(3)) + 1

                    End If

                    fallbackAggTotals( _
                        fallbackKey) = totals

                End If

            End If

        Next i

        '---------------------------------------------------
        ' Identify state+vendor groups within tolerance.
        '---------------------------------------------------
        For Each key In fallbackAggTotals.keys

            totals = fallbackAggTotals(CStr(key))

            If CLng(totals(2)) > 0 And _
               CLng(totals(3)) > 0 Then

                difference = Round2( _
                    Abs( _
                        CDbl(totals(0)) - _
                        CDbl(totals(1))))

                If difference <= MATCH_TOLERANCE Then

                    matchedFallbackKeys( _
                        CStr(key)) = True

                End If

            End If

        Next key

        '---------------------------------------------------
        ' Update rows belonging to a qualified state+vendor
        ' group.
        '---------------------------------------------------
        For i = 1 To UBound(dataValues, 1)

            sourceText = NormalizeText( _
                dataValues(i, COL_SOURCE))

            statusText = NormalizeText( _
                dataValues(i, COL_STATUS))

            rcmText = SafeText( _
                dataValues(i, COL_RCM))

            If IsEligibleMissingRow( _
                sourceText, statusText, rcmText) Then

                supplierGSTIN = SupplierGSTINFromRow( _
                    dataValues, i, statusText)

                vendorName = VendorFromRow( _
                    dataValues, i, statusText)

                stateCode = Left$(supplierGSTIN, 2)

                normVendorName = NormalizeVendorKey( _
                    AlphaNumericOnly(vendorName))

                fallbackKey = stateCode & "|" & _
                    normVendorName

                If Len(stateCode) = 2 And _
                   Len(normVendorName) > 0 And _
                   matchedFallbackKeys.Exists( _
                        fallbackKey) Then

                    totals = fallbackAggTotals( _
                        fallbackKey)

                    difference = Round2( _
                        Abs( _
                            CDbl(totals(0)) - _
                            CDbl(totals(1))))

                    sheetRow = i + 1

                    ws.Cells( _
                        sheetRow, COL_STATUS).value = _
                        STATUS_AGGREGATE_FALLBACK

                    ws.Cells( _
                        sheetRow, COL_ACTION).value = _
                        "Remove from residual missing " & _
                        "queue; retain GSTIN state code " & _
                        "and vendor name netting evidence"

                    ws.Cells( _
                        sheetRow, COL_BASIS).value = _
                        "GSTIN state code " & stateCode & _
                        ", vendor '" & vendorName & _
                        "': Missing in Books BK Total " & _
                        "Tax = " & _
                        Format$(CDbl(totals(0)), "0.00") & _
                        "; Missing in GSTR-2B BK Total " & _
                        "Tax = " & _
                        Format$(CDbl(totals(1)), "0.00") & _
                        "; absolute difference = " & _
                        Format$(difference, "0.00") & _
                        "; tolerance = " & _
                        Format$(MATCH_TOLERANCE, "0.00") & _
                        ". NOTE: Matched by GSTIN state " & _
                        "code and vendor name, not exact " & _
                        "GSTIN - review recommended."

                    ws.Cells( _
                        sheetRow, COL_NOTES).value = AddText( _
                        SafeText(ws.Cells( _
                            sheetRow, COL_NOTES).Value2), _
                        "Automatically matched using GSTIN " & _
                        "state code and vendor name " & _
                        "aggregation fallback")

                    AddLogEntry _
                        "Pass 5B - Aggregation Fallback", _
                        sheetRow, _
                        supplierGSTIN, _
                        DocNoFromRow( _
                            dataValues, i, statusText), _
                        statusText, _
                        STATUS_AGGREGATE_FALLBACK, _
                        "State/vendor net: Books = " & _
                        Format$(CDbl(totals(0)), "0.00") & _
                        "; GSTR-2B = " & _
                        Format$(CDbl(totals(1)), "0.00") & _
                        "; difference = " & _
                        Format$(difference, "0.00") & _
                        "; tolerance = " & _
                        Format$(MATCH_TOLERANCE, "0.00") & _
                        "; state code = " & stateCode & _
                        "; vendor = " & vendorName

                    dataValues(i, COL_STATUS) = _
                        STATUS_AGGREGATE_FALLBACK

                    aggregateFallbackRows = _
                        aggregateFallbackRows + 1

                End If

            End If

        Next i

    End If

    '=======================================================
    ' PASS 5C: GSTIN-WISE SUBSET NET SET-OFF
    '
    ' For each Supplier GSTIN that still has rows on both
    ' sides, pick the Books rows and GSTR-2B rows (any
    ' amounts) whose totals differ by no more than
    ' Control!H76. Only the picked rows are matched, and the
    ' row numbers are written to the Basis column as trace.
    '=======================================================
    Application.StatusBar = _
        "Finding invoice combinations that net off per GSTIN..."

    If gEnableExactAgg Then
        RunSubsetNetMatch ws, dataValues, matchedRows
    End If

    '=======================================================
    ' PASS 6: RCM AND PREVIOUS-YEAR INVOICES (column D)
    '
    ' Runs last, on rows that are STILL Missing in Books /
    ' Missing in GSTR-2B after every matching pass.
    '   RCM applicable = Yes                 -> RCM
    '   Document date before the FY start    -> PREVIOUS YEAR INVOICE
    ' RCM is tested first.
    '=======================================================
    Application.StatusBar = _
        "Classifying RCM and previous-year invoices..."

    fyStartDate = FY_START_OVERRIDE

    If fyStartDate <= 0 Then

        For i = 1 To UBound(dataValues, 1)

            rowDate = SafeNumber(dataValues(i, COL_DATE_BOA))
            If rowDate > maxDocDate And rowDate <= CDbl(Date) + 31 Then
                maxDocDate = rowDate
            End If

            rowDate = SafeNumber(dataValues(i, COL_DATE_GSTN))
            If rowDate > maxDocDate And rowDate <= CDbl(Date) + 31 Then
                maxDocDate = rowDate
            End If

        Next i

        If maxDocDate > 0 Then
            If Month(CDate(maxDocDate)) >= 4 Then
                fyStartDate = CDbl(DateSerial(Year(CDate(maxDocDate)), 4, 1))
            Else
                fyStartDate = CDbl(DateSerial(Year(CDate(maxDocDate)) - 1, 4, 1))
            End If
        End If

    End If

    For i = 1 To UBound(dataValues, 1)

        statusText = NormalizeText(dataValues(i, COL_STATUS))

        If statusText = "MISSING IN BOOKS" Or _
           statusText = "MISSING IN GSTR-2B" Then

            passStatus = vbNullString

            If ClassifyZeroNetRCM( _
                SafeText(dataValues(i, COL_RCM))) = "YES" Then

                'RCM rows keep their existing status unless
                'APPLY_RCM_STATUS is True. They are also left out
                'of the previous-year check.
                If APPLY_RCM_STATUS Then

                    passStatus = STATUS_RCM_CLASS

                    passAction = "Review under reverse-charge treatment; " & _
                        "not a regular GSTR-2B / books mismatch"

                    passBasis = "RCM Applicable = " & _
                        SafeText(dataValues(i, COL_RCM)) & "."

                End If

            ElseIf fyStartDate > 0 Then

                rowDate = DateFromRow(dataValues, i, statusText)

                If rowDate > 0 And rowDate < fyStartDate Then

                    passStatus = STATUS_PREVIOUS_YEAR

                    passAction = "Previous financial year invoice; " & _
                        "review under its own year / Section 16(4) time limit"

                    passBasis = "Document date " & _
                        Format$(CDate(rowDate), "dd-mmm-yyyy") & _
                        " is before the current financial year start " & _
                        Format$(CDate(fyStartDate), "dd-mmm-yyyy") & "."

                End If

            End If

            If Len(passStatus) > 0 Then

                sheetRow = i + 1

                ws.Cells(sheetRow, COL_STATUS).value = passStatus
                ws.Cells(sheetRow, COL_ACTION).value = passAction
                ws.Cells(sheetRow, COL_BASIS).value = passBasis

                ws.Cells(sheetRow, COL_NOTES).value = AddText( _
                    SafeText(ws.Cells(sheetRow, COL_NOTES).Value2), _
                    "Automatically classified as " & passStatus)

                AddLogEntry _
                    "Pass 6 - " & passStatus, _
                    sheetRow, _
                    SupplierGSTINFromRow(dataValues, i, statusText), _
                    DocNoFromRow(dataValues, i, statusText), _
                    statusText, _
                    passStatus, _
                    passBasis

                dataValues(i, COL_STATUS) = passStatus

                If passStatus = STATUS_RCM_CLASS Then
                    rcmClassRows = rcmClassRows + 1
                Else
                    prevYearRows = prevYearRows + 1
                End If

            End If

        End If

    Next i
    
    '=======================================================
    ' PASS 6A: SAME-BOOK COMBINATION SET-OFF
    '
    ' Runs after all regular matching and after RCM /
    ' previous-year classification. Only rows still carrying
    ' an eligible missing status are considered.
    '=======================================================
    Application.StatusBar = _
        "Running final same-book combination set-off..."

    If allowSameStatusSetoff Then

        RunSameBookComboSetoff _
            ws, _
            dataValues, _
            colTreatment, _
            setoffTolerance, _
            setoffRows

    End If

    '=======================================================
    ' PASS 7: SUPPLIER-WISE NET POSITION
    '
    ' For every Supplier GSTIN that still has rows on BOTH sides
    ' (invoice no / date / amount do not pair up), the two sides are
    ' netted. Rows are marked NETTED - NET DIFFERENCE and the Basis
    ' shows the NET amount that is really at stake instead of the
    ' gross missing amounts.
    '   Missing in GSTR-2B (Books) total  minus
    '   Missing in Books   (GSTR-2B) total  = net
    ' Runs after Pass 6, so RCM and previous-year rows are not netted.
    '=======================================================
    Application.StatusBar = _
        "Netting remaining rows by Supplier GSTIN..."

    If RUN_NET_DIFFERENCE Then

    Set netTotals = CreateObject("Scripting.Dictionary")
    netTotals.CompareMode = vbTextCompare

    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText(dataValues(i, COL_SOURCE))
        statusText = NormalizeText(dataValues(i, COL_STATUS))
        rcmText = SafeText(dataValues(i, COL_RCM))

        If IsEligibleMissingRow(sourceText, statusText, rcmText) Then

            netGstin = SupplierGSTINFromRow(dataValues, i, statusText)

            If MK_IsValidGSTIN(netGstin) Then

                totalTax = SafeNumber(dataValues(i, COL_TOTAL_TAX))

                If netTotals.Exists(netGstin) Then
                    netArr = netTotals(netGstin)
                Else
                    netArr = Array(0#, 0#, 0&, 0&)
                End If

                If statusText = "MISSING IN BOOKS" Then
                    netArr(0) = CDbl(netArr(0)) + totalTax
                    netArr(2) = CLng(netArr(2)) + 1
                Else
                    netArr(1) = CDbl(netArr(1)) + totalTax
                    netArr(3) = CLng(netArr(3)) + 1
                End If

                netTotals(netGstin) = netArr

            End If

        End If

    Next i

    For Each key In netTotals.keys

        netArr = netTotals(CStr(key))

        If CLng(netArr(2)) > 0 And CLng(netArr(3)) > 0 Then
            netGstinCount = netGstinCount + 1
        End If

    Next key

    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText(dataValues(i, COL_SOURCE))
        statusText = NormalizeText(dataValues(i, COL_STATUS))
        rcmText = SafeText(dataValues(i, COL_RCM))

        If IsEligibleMissingRow(sourceText, statusText, rcmText) Then

            netGstin = SupplierGSTINFromRow(dataValues, i, statusText)

            If netTotals.Exists(netGstin) Then

                netArr = netTotals(netGstin)

                If CLng(netArr(2)) > 0 And CLng(netArr(3)) > 0 Then

                    netDiff = Round2(CDbl(netArr(1)) - CDbl(netArr(0)))

                    passBasis = "Supplier GSTIN " & netGstin & _
                        ": Missing in GSTR-2B (Books) total tax = " & _
                        Format$(CDbl(netArr(1)), "0.00") & " (" & _
                        CStr(CLng(netArr(3))) & " row(s)); " & _
                        "Missing in Books (GSTR-2B) total tax = " & _
                        Format$(CDbl(netArr(0)), "0.00") & " (" & _
                        CStr(CLng(netArr(2))) & " row(s)); " & _
                        "NET difference = " & Format$(netDiff, "0.00")

                    If netDiff > 0 Then
                        passBasis = passBasis & _
                            " (Books exceed GSTR-2B: net ITC booked but " & _
                            "not in GSTR-2B)."
                    ElseIf netDiff < 0 Then
                        passBasis = passBasis & _
                            " (GSTR-2B exceeds Books: net amount not yet " & _
                            "booked)."
                    Else
                        passBasis = passBasis & "."
                    End If

                    passAction = "Invoice no / date / amount do not pair; " & _
                        "review only the NET difference of " & _
                        Format$(Abs(netDiff), "0.00") & " for this supplier"

                    sheetRow = i + 1

                    ws.Cells(sheetRow, COL_STATUS).value = _
                        STATUS_NET_DIFFERENCE
                    ws.Cells(sheetRow, COL_ACTION).value = passAction
                    ws.Cells(sheetRow, COL_BASIS).value = passBasis

                    ws.Cells(sheetRow, COL_NOTES).value = AddText( _
                        SafeText(ws.Cells(sheetRow, COL_NOTES).Value2), _
                        "Automatically netted by Supplier GSTIN; net " & _
                        "difference " & Format$(netDiff, "0.00"))

                    AddLogEntry _
                        "Pass 7 - Net Position", _
                        sheetRow, _
                        netGstin, _
                        DocNoFromRow(dataValues, i, statusText), _
                        statusText, _
                        STATUS_NET_DIFFERENCE, _
                        passBasis

                    dataValues(i, COL_STATUS) = STATUS_NET_DIFFERENCE

                    netDiffRows = netDiffRows + 1

                End If

            End If

        End If

    Next i

    End If

    'GSTR-2A: move the result of 2A-scope rows into the GSTR-2A columns
    'and restore their main-block status, action, basis and notes.
    If scope2A.Count > 0 Then
        moved2ARows = Move2AOutcomes(ws, dataValues, scope2A)
    End If

    '-------------------------------------------------------
    ' Complete log and refresh workbook outputs
    '-------------------------------------------------------
    If Not wsLog Is Nothing Then

        WriteLogSummary _
            bankRows, _
            invoiceMatchRows, _
            invoiceMatchDiffRows, _
            setoffRows, _
            setoffVendorDiffRows, _
            matchedRows, _
            matchedGSTINs.Count, _
            aggregateFallbackRows
            
    End If

    Application.StatusBar = _
        "Refreshing Dashboard and summaries..."

    Refresh_Dashboard_After_Run

    runCompleted = True


CleanExit:

    On Error Resume Next

    If settingsChanged Then

        Application.Calculation = oldCalculation
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEnableEvents

    End If

    Application.StatusBar = False

    On Error GoTo 0

        If runCompleted Then
        
        actionMsg = _
            CStr(nilTaxRows) & _
            " row(s) updated to NIL TAX." & vbCrLf

        If foundIn2ARows > 0 Then
            actionMsg = actionMsg & _
                CStr(foundIn2ARows) & _
                " row(s) left out because already resolved in GSTR-2A." & vbCrLf
        End If

        If moved2ARows > 0 Then
            actionMsg = actionMsg & _
                CStr(moved2ARows) & _
                " row(s) updated in the GSTR-2A Status field " & _
                "(Corrected Status unchanged)." & vbCrLf
        End If
    
        actionMsg = actionMsg & _
            CStr(bankRows) & _
            " row(s) updated to BANK." & vbCrLf
    
        actionMsg = actionMsg & _
            CStr(invoiceMatchRows) & _
            " row(s) updated to MATCHED." & vbCrLf
    
        actionMsg = actionMsg & _
            CStr(invoiceMatchDiffRows) & _
            " row(s) updated to INVOICE MATCHED - " & _
            "AMOUNT DIFFERENCE." & vbCrLf
    
        actionMsg = actionMsg & _
            CStr(documentDifferentRows) & _
            " row(s) updated to MATCHED - " & _
            "DOCUMENT DIFFERENT." & vbCrLf
    
        actionMsg = actionMsg & _
            CStr(gstinDifferentRows) & _
            " row(s) updated to MATCHED - " & _
            "GSTIN DIFFERENT." & vbCrLf

        actionMsg = actionMsg & _
            CStr(netDiffRows) & _
            " row(s) of " & CStr(netGstinCount) & _
            " Supplier GSTIN(s) marked NETTED - NET DIFFERENCE." & vbCrLf

        actionMsg = actionMsg & _
            CStr(rcmClassRows) & _
            " row(s) classified as RCM." & vbCrLf & _
            CStr(prevYearRows) & _
            " row(s) classified as PREVIOUS YEAR INVOICE." & vbCrLf

        actionMsg = actionMsg & _
            CStr(relaxedDocRows) & _
            " row(s) matched on GSTIN + relaxed document no." & _
            vbCrLf & _
            CStr(noGstinRows) & _
            " row(s) matched on GSTIN inferred from vendor name." & _
            vbCrLf & _
            CStr(vendorDocRows) & _
            " row(s) matched on vendor/PAN + document no." & vbCrLf
    
        actionMsg = actionMsg & _
            CStr(invoiceSeriesRows) & _
            " row(s) matched as base/suffix invoice series." & _
            vbCrLf

        actionMsg = actionMsg & _
            CStr(setoffRows) & _
            " row(s) updated to MATCHED - " & _
            "INVOICE/CN SETOFF."
    
        actionMsg = actionMsg & _
            " Of these, " & _
            CStr(setoffVendorDiffRows) & _
            " row(s) had different vendor names." & vbCrLf
    
        actionMsg = actionMsg & _
            CStr(matchedRows) & _
            " row(s) updated to MATCHED AFTER " & _
            "AGGREGATION." & vbCrLf
    
        actionMsg = actionMsg & _
            CStr(matchedGSTINs.Count) & _
            " Supplier GSTIN(s) qualified within " & _
            Format$(MATCH_TOLERANCE, "0.00") & "." & _
            vbCrLf & vbCrLf
    
        actionMsg = actionMsg & _
            "See the '" & LOG_SHEET_NAME & _
            "' sheet for the detailed log."
    
        MsgBox _
            actionMsg, _
            vbInformation, _
            "GSTIN Zero-Net Match"
    
    ElseIf Len(errorMessage) > 0 Then
    
        MsgBox _
            "GSTIN matching could not be completed:" & _
            vbCrLf & vbCrLf & errorMessage, _
            vbCritical, _
            "GSTIN Zero-Net Match"

    End If

    Exit Sub


ErrorHandler:

    errorMessage = Err.Description

    Resume CleanExit

End Sub

'===========================================================
' ADDITIONAL CONTROLLED MATCHING
'
' DOCUMENT_DIFFERENT:
'   Same Supplier GSTIN
'   Different normalized document numbers
'   Total tax within Control tolerance
'
' GSTIN_DIFFERENT:
'   Different Supplier GSTINs
'   Same normalized vendor
'   Optional same normalized document number
'   Total tax within Control tolerance
'===========================================================
Private Sub RunAdditionalMissingMatch( _
    ByVal ws As Worksheet, _
    ByRef dataValues As Variant, _
    ByVal ruleName As String, _
    ByRef matchedRowCount As Long)

    Dim wsControl As Worksheet

    Dim booksBuckets As Object
    Dim gstnBuckets As Object

    Dim booksRows As Collection
    Dim gstnRows As Collection

    Dim key As Variant
    Dim bucketKey As String

    Dim enabled As Boolean
    Dim basisText As String
    Dim newStatus As String
    Dim passName As String
    Dim actionText As String
    
    Dim docTypeBooks As String
    Dim docTypeGstn As String
    Dim colTreatment As Long

    Dim taxTolerance As Double
    Dim invoiceTolerance As Double

    Dim i As Long
    Dim bIdx As Long
    Dim gIdx As Long

    Dim booksRow As Long
    Dim gstnRow As Long

    Dim statusText As String
    Dim sourceText As String
    Dim rcmText As String

    Dim gstinBooks As String
    Dim gstinGstn As String

    Dim vendorBooks As String
    Dim vendorGstn As String
    Dim vendorKeyBooks As String
    Dim vendorKeyGstn As String

    Dim docBooks As String
    Dim docGstn As String

    Dim displayDocBooks As String
    Dim displayDocGstn As String

    Dim taxBooks As Double
    Dim taxGstn As Double

    Dim invoiceBooks As Double
    Dim invoiceGstn As Double

    Dim taxDifference As Double
    Dim invoiceDifference As Double

    Dim validPair As Boolean

    Dim usedG() As Boolean
    Dim bestGIndex As Long
    Dim bestScore As Double
    Dim candidateScore As Double

    Dim reasonText As String
    Dim normalizedRule As String

    Set wsControl = ThisWorkbook.Worksheets("Control")
    
    colTreatment = FindHeaderColumnLocal( _
                        ws, _
                        "BOA Register Treatment")

    normalizedRule = NormalizeText(ruleName)

    '-------------------------------------------------------
    ' Read applicable Control settings.
    '-------------------------------------------------------
    Select Case normalizedRule

        Case "GSTIN_DIFFERENT"
        
            enabled = ZeroNetControlBoolean( _
                            "H73", True)
        
            basisText = NormalizeText( _
                            wsControl.Range("H60").Value2)

            taxTolerance = SafeNumber( _
                                wsControl.Range("H61").value)

            invoiceTolerance = SafeNumber( _
                                    wsControl.Range("H62").value)

            newStatus = SafeText( _
                            wsControl.Range("H67").value)

            passName = "GSTIN_DIFFERENT"
            actionText = _
                "Controlled GSTIN-different match"

        Case "DOCUMENT_DIFFERENT"

            enabled = CBool(wsControl.Range("H63").value)
            basisText = NormalizeText( _
                            wsControl.Range("H64").value)

            taxTolerance = SafeNumber( _
                                wsControl.Range("H65").value)

            invoiceTolerance = SafeNumber( _
                                    wsControl.Range("H66").value)

            newStatus = SafeText( _
                            wsControl.Range("H68").value)

            passName = "DOCUMENT_DIFFERENT"
            actionText = _
                "Controlled document-different match"

        Case Else
            Exit Sub

    End Select

    If Not enabled Then Exit Sub

    If taxTolerance < 0 Then
        taxTolerance = 0
    End If

    If invoiceTolerance < 0 Then
        invoiceTolerance = 0
    End If

    Set booksBuckets = _
        CreateObject("Scripting.Dictionary")

    Set gstnBuckets = _
        CreateObject("Scripting.Dictionary")

    booksBuckets.CompareMode = vbTextCompare
    gstnBuckets.CompareMode = vbTextCompare

    '-------------------------------------------------------
    ' Build candidate buckets from residual missing rows.
    '
    ' Missing in GSTR-2B = BOA / Books row
    ' Missing in Books   = GSTN / GSTR-2B row
    '-------------------------------------------------------
    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText( _
                        dataValues(i, COL_SOURCE))

        statusText = NormalizeText( _
                        dataValues(i, COL_STATUS))

        rcmText = SafeText( _
                        dataValues(i, COL_RCM))

        If IsEligibleMissingRow( _
                sourceText, _
                statusText, _
                rcmText) Then

            bucketKey = vbNullString

            If statusText = "MISSING IN GSTR-2B" Then

                'BOA / Books record
                gstinBooks = SupplierGSTINFromRow( _
                                dataValues, _
                                i, _
                                "MISSING IN GSTR-2B")

                docBooks = NormalizeInvoiceNo( _
                                DocNoFromRow( _
                                    dataValues, _
                                    i, _
                                    "MISSING IN GSTR-2B"))

                vendorBooks = VendorFromRow( _
                                    dataValues, _
                                    i, _
                                    "MISSING IN GSTR-2B")

                vendorKeyBooks = NormalizeVendorKey( _
                                        vendorBooks)

                Select Case normalizedRule

                    Case "DOCUMENT_DIFFERENT"

                        If Len(gstinBooks) > 0 And _
                           Len(docBooks) > 0 Then

                            bucketKey = gstinBooks

                        End If

                    Case "GSTIN_DIFFERENT"

                        If Len(gstinBooks) > 0 And _
                           Len(vendorKeyBooks) > 0 Then

                            If basisText = _
                                "VENDOR + DOCUMENT + TAX" Then

                                If Len(docBooks) > 0 Then
                                    bucketKey = _
                                        vendorKeyBooks & "|" & _
                                        docBooks
                                End If

                            Else
                                bucketKey = vendorKeyBooks
                            End If

                        End If

                End Select

                If Len(bucketKey) > 0 Then
                    AddRowToBucket _
                        booksBuckets, _
                        bucketKey, _
                        i
                End If

            ElseIf statusText = "MISSING IN BOOKS" Then

                'GSTN / GSTR-2B record
                gstinGstn = SupplierGSTINFromRow( _
                                dataValues, _
                                i, _
                                "MISSING IN BOOKS")

                docGstn = NormalizeInvoiceNo( _
                                DocNoFromRow( _
                                    dataValues, _
                                    i, _
                                    "MISSING IN BOOKS"))

                vendorGstn = VendorFromRow( _
                                    dataValues, _
                                    i, _
                                    "MISSING IN BOOKS")

                vendorKeyGstn = NormalizeVendorKey( _
                                        vendorGstn)

                Select Case normalizedRule

                    Case "DOCUMENT_DIFFERENT"

                        If Len(gstinGstn) > 0 And _
                           Len(docGstn) > 0 Then

                            bucketKey = gstinGstn

                        End If

                    Case "GSTIN_DIFFERENT"

                        If Len(gstinGstn) > 0 And _
                           Len(vendorKeyGstn) > 0 Then

                            If basisText = _
                                "VENDOR + DOCUMENT + TAX" Then

                                If Len(docGstn) > 0 Then
                                    bucketKey = _
                                        vendorKeyGstn & "|" & _
                                        docGstn
                                End If

                            Else
                                bucketKey = vendorKeyGstn
                            End If

                        End If

                End Select

                If Len(bucketKey) > 0 Then
                    AddRowToBucket _
                        gstnBuckets, _
                        bucketKey, _
                        i
                End If

            End If

        End If

    Next i

    '-------------------------------------------------------
    ' Pair candidates one-to-one using the lowest combined
    ' tax and invoice-value difference.
    '-------------------------------------------------------
    For Each key In booksBuckets.keys

        bucketKey = CStr(key)

        If gstnBuckets.Exists(bucketKey) Then

            Set booksRows = booksBuckets(bucketKey)
            Set gstnRows = gstnBuckets(bucketKey)

            ReDim usedG(1 To gstnRows.Count)

            For bIdx = 1 To booksRows.Count

                booksRow = CLng(booksRows.item(bIdx))

                gstinBooks = SupplierGSTINFromRow( _
                                dataValues, _
                                booksRow, _
                                "MISSING IN GSTR-2B")

                vendorBooks = VendorFromRow( _
                                    dataValues, _
                                    booksRow, _
                                    "MISSING IN GSTR-2B")

                vendorKeyBooks = NormalizeVendorKey( _
                                        vendorBooks)

                docBooks = NormalizeInvoiceNo( _
                                DocNoFromRow( _
                                    dataValues, _
                                    booksRow, _
                                    "MISSING IN GSTR-2B"))

                taxBooks = SafeNumber( _
                                dataValues( _
                                    booksRow, _
                                    COL_TOTAL_TAX))

                invoiceBooks = InvoiceValueFromRow( _
                                    dataValues, _
                                    booksRow, _
                                    "MISSING IN GSTR-2B")

                bestGIndex = 0
                bestScore = 1E+100

                For gIdx = 1 To gstnRows.Count

                    If Not usedG(gIdx) Then

                        gstnRow = CLng( _
                                    gstnRows.item(gIdx))

                        gstinGstn = SupplierGSTINFromRow( _
                                        dataValues, _
                                        gstnRow, _
                                        "MISSING IN BOOKS")

                        vendorGstn = VendorFromRow( _
                                        dataValues, _
                                        gstnRow, _
                                        "MISSING IN BOOKS")

                        vendorKeyGstn = NormalizeVendorKey( _
                                                vendorGstn)

                        docGstn = NormalizeInvoiceNo( _
                                        DocNoFromRow( _
                                            dataValues, _
                                            gstnRow, _
                                            "MISSING IN BOOKS"))

                        taxGstn = SafeNumber( _
                                        dataValues( _
                                            gstnRow, _
                                            COL_TOTAL_TAX))

                        invoiceGstn = InvoiceValueFromRow( _
                                        dataValues, _
                                        gstnRow, _
                                        "MISSING IN BOOKS")

                        taxDifference = Round2( _
                            Abs( _
                                Abs(taxBooks) - _
                                Abs(taxGstn)))

                        invoiceDifference = Round2( _
                            Abs( _
                                Abs(invoiceBooks) - _
                                Abs(invoiceGstn)))

                        docTypeBooks = ResolveDocType( _
                                            dataValues, _
                                            booksRow, _
                                            COL_DOC_TYPE, _
                                            colTreatment)
                        
                        docTypeGstn = ResolveDocType( _
                                            dataValues, _
                                            gstnRow, _
                                            COL_DOC_TYPE, _
                                            colTreatment)
                        
                        validPair = False

                        Select Case normalizedRule

                            Case "DOCUMENT_DIFFERENT"

                                validPair = _
                                    Len(gstinBooks) > 0 And _
                                    Len(gstinGstn) > 0 And _
                                    Len(docBooks) > 0 And _
                                    Len(docGstn) > 0 And _
                                    StrComp( _
                                        gstinBooks, _
                                        gstinGstn, _
                                        vbTextCompare) = 0 And _
                                    StrComp( _
                                        docBooks, _
                                        docGstn, _
                                        vbTextCompare) <> 0

                            Case "GSTIN_DIFFERENT"

                                validPair = _
                                    Len(gstinBooks) > 0 And _
                                    Len(gstinGstn) > 0 And _
                                    Len(vendorKeyBooks) > 0 And _
                                    Len(vendorKeyGstn) > 0 And _
                                    StrComp( _
                                        gstinBooks, _
                                        gstinGstn, _
                                        vbTextCompare) <> 0 And _
                                    StrComp( _
                                        vendorKeyBooks, _
                                        vendorKeyGstn, _
                                        vbTextCompare) = 0

                                If validPair And _
                                   basisText = _
                                    "VENDOR + DOCUMENT + TAX" Then

                                    validPair = _
                                        Len(docBooks) > 0 And _
                                        Len(docGstn) > 0 And _
                                        StrComp( _
                                            docBooks, _
                                            docGstn, _
                                            vbTextCompare) = 0

                                End If

                        End Select
                        
                            'Additional matching is reconciliation matching,
                            'not Invoice/CN set-off. Both sides must have the
                            'same document type.
                            If validPair Then
                            
                                validPair = _
                                    StrComp( _
                                        docTypeBooks, _
                                        docTypeGstn, _
                                        vbTextCompare) = 0
                            
                            End If

                            If validPair And _
                               taxDifference <= taxTolerance Then
                            
                                candidateScore = taxDifference
                            If candidateScore < bestScore Then
                                bestScore = candidateScore
                                bestGIndex = gIdx
                            End If

                        End If

                    End If

                Next gIdx

                If bestGIndex > 0 Then

                    usedG(bestGIndex) = True

                    gstnRow = CLng( _
                                gstnRows.item(bestGIndex))

                    gstinGstn = SupplierGSTINFromRow( _
                                    dataValues, _
                                    gstnRow, _
                                    "MISSING IN BOOKS")

                    vendorGstn = VendorFromRow( _
                                    dataValues, _
                                    gstnRow, _
                                    "MISSING IN BOOKS")

                    displayDocBooks = DocNoFromRow( _
                                            dataValues, _
                                            booksRow, _
                                            "MISSING IN GSTR-2B")

                    displayDocGstn = DocNoFromRow( _
                                            dataValues, _
                                            gstnRow, _
                                            "MISSING IN BOOKS")

                    taxGstn = SafeNumber( _
                                    dataValues( _
                                        gstnRow, _
                                        COL_TOTAL_TAX))

                    invoiceGstn = InvoiceValueFromRow( _
                                    dataValues, _
                                    gstnRow, _
                                    "MISSING IN BOOKS")

                    taxDifference = Round2( _
                        Abs( _
                            Abs(taxBooks) - _
                            Abs(taxGstn)))

                    invoiceDifference = Round2( _
                        Abs( _
                            Abs(invoiceBooks) - _
                            Abs(invoiceGstn)))

                    If normalizedRule = _
                        "DOCUMENT_DIFFERENT" Then

                        reasonText = _
                            "Same Supplier GSTIN " & _
                            gstinBooks & _
                            "; BOA document = '" & _
                            displayDocBooks & _
                            "'; GSTR-2B document = '" & _
                            displayDocGstn & "'"

                    Else

                        reasonText = _
                            "Matching basis = " & _
                            basisText & _
                            "; normalized vendor agrees " & _
                            "('" & vendorBooks & _
                            "' / '" & vendorGstn & "')" & _
                            "; BOA GSTIN = " & _
                            gstinBooks & _
                            "; GSTR-2B GSTIN = " & _
                            gstinGstn & _
                            "; BOA document = '" & _
                            displayDocBooks & _
                            "'; GSTR-2B document = '" & _
                            displayDocGstn & "'"

                    End If

                    reasonText = _
                        reasonText & _
                        "; Tax diff = " & _
                        Format$(taxDifference, "0.00") & _
                        "; Invoice Value diff = " & _
                        Format$(invoiceDifference, "0.00") & _
                        "; tax tolerance = " & _
                        Format$(taxTolerance, "0.00") & _
                        "; invoice value tolerance = " & _
                        Format$(invoiceTolerance, "0.00") & "."

                    ApplyAdditionalMissingMatch _
                        ws, _
                        dataValues, _
                        booksRow, _
                        gstnRow, _
                        passName, _
                        newStatus, _
                        actionText, _
                        reasonText

                    matchedRowCount = _
                        matchedRowCount + 2

                End If

            Next bIdx

        End If

    Next key

End Sub


'===========================================================
' UPDATE BOTH SIDES OF AN ADDITIONAL MATCH
'===========================================================
Private Sub ApplyAdditionalMissingMatch( _
    ByVal ws As Worksheet, _
    ByRef dataValues As Variant, _
    ByVal booksRow As Long, _
    ByVal gstnRow As Long, _
    ByVal passName As String, _
    ByVal newStatus As String, _
    ByVal actionText As String, _
    ByVal reasonText As String)

    Dim sheetRow As Long
    Dim oldBooksStatus As String
    Dim oldGstnStatus As String

    oldBooksStatus = NormalizeText( _
        dataValues( _
            booksRow, COL_STATUS))

    oldGstnStatus = NormalizeText( _
        dataValues( _
            gstnRow, COL_STATUS))

    '-------------------------------------------------------
    ' Missing in Books row
    '-------------------------------------------------------
    sheetRow = booksRow + 1

    ws.Cells( _
        sheetRow, COL_STATUS).value = _
        newStatus

    ws.Cells( _
        sheetRow, COL_ACTION).value = _
        "Remove from residual missing queue; " & _
        actionText & _
        " against sheet row " & _
        CStr(gstnRow + 1)

    ws.Cells( _
        sheetRow, COL_BASIS).value = _
        reasonText & _
        " Paired with sheet row " & _
        CStr(gstnRow + 1) & "."

    ws.Cells( _
        sheetRow, COL_NOTES).value = AddText( _
        SafeText(ws.Cells( _
            sheetRow, COL_NOTES).Value2), _
        "Automatically " & actionText & _
        " against sheet row " & _
        CStr(gstnRow + 1))

    AddLogEntry _
        passName, _
        sheetRow, _
        SupplierGSTINFromRow( _
            dataValues, _
            booksRow, _
            oldBooksStatus), _
        DocNoFromRow( _
            dataValues, _
            booksRow, _
            oldBooksStatus), _
        oldBooksStatus, _
        newStatus, _
        reasonText & _
        " Paired with sheet row " & _
        CStr(gstnRow + 1)

    '-------------------------------------------------------
    ' Missing in GSTR-2B row
    '-------------------------------------------------------
    sheetRow = gstnRow + 1

    ws.Cells( _
        sheetRow, COL_STATUS).value = _
        newStatus

    ws.Cells( _
        sheetRow, COL_ACTION).value = _
        "Remove from residual missing queue; " & _
        actionText & _
        " against sheet row " & _
        CStr(booksRow + 1)

    ws.Cells( _
        sheetRow, COL_BASIS).value = _
        reasonText & _
        " Paired with sheet row " & _
        CStr(booksRow + 1) & "."

    ws.Cells( _
        sheetRow, COL_NOTES).value = AddText( _
        SafeText(ws.Cells( _
            sheetRow, COL_NOTES).Value2), _
        "Automatically " & actionText & _
        " against sheet row " & _
        CStr(booksRow + 1))

    AddLogEntry _
        passName, _
        sheetRow, _
        SupplierGSTINFromRow( _
            dataValues, _
            gstnRow, _
            oldGstnStatus), _
        DocNoFromRow( _
            dataValues, _
            gstnRow, _
            oldGstnStatus), _
        oldGstnStatus, _
        newStatus, _
        reasonText & _
        " Paired with sheet row " & _
        CStr(booksRow + 1)

    dataValues( _
        booksRow, COL_STATUS) = _
        newStatus

    dataValues( _
        gstnRow, COL_STATUS) = _
        newStatus

End Sub


'===========================================================
' HEADER VALIDATION
'===========================================================
Private Sub ValidateReconciliationHeaders( _
    ByVal ws As Worksheet)

    Dim missingHeaders As String

    If NormalizeText( _
        ws.Cells(1, COL_SOURCE).Value2) <> _
        "SOURCE" Then

        missingHeaders = AddText( _
            missingHeaders, "A: Source")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_STATUS).Value2) <> _
        "CORRECTED STATUS" Then

        missingHeaders = AddText( _
            missingHeaders, "D: Corrected Status")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_ACTION).Value2) <> _
        "RECOMMENDED ACTION" Then

        missingHeaders = AddText( _
            missingHeaders, "E: Recommended Action")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_GSTIN_BOA).Value2) <> _
        "SUPPLIER GSTIN - BOA" Then

        missingHeaders = AddText( _
            missingHeaders, "H: Supplier GSTIN - BOA")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_GSTIN_GSTN).Value2) <> _
        "SUPPLIER GSTIN - GSTN" Then

        missingHeaders = AddText( _
            missingHeaders, "I: Supplier GSTIN - GSTN")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_VENDOR_BOA).Value2) <> _
        "VENDOR - BOA" Then

        missingHeaders = AddText( _
            missingHeaders, "J: Vendor - BOA")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_VENDOR_GSTN).Value2) <> _
        "VENDOR - GSTN" Then

        missingHeaders = AddText( _
            missingHeaders, "K: Vendor - GSTN")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_DOC_BOA).Value2) <> _
        "DOCUMENT NO - BOA" Then

        missingHeaders = AddText( _
            missingHeaders, "L: Document No - BOA")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_DOC_GSTN).Value2) <> _
        "DOCUMENT NO - GSTN" Then

        missingHeaders = AddText( _
            missingHeaders, "M: Document No - GSTN")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_BASIS).Value2) <> _
        "MISMATCH / ADJUSTMENT BASIS" Then

        missingHeaders = AddText( _
            missingHeaders, _
            "AF: Mismatch / Adjustment Basis")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_NOTES).Value2) <> _
        "NOTES / SOURCE ROWS" Then

        missingHeaders = AddText( _
            missingHeaders, "AH: Notes / Source Rows")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_DOC_TYPE).Value2) <> _
        "DOCUMENT TYPE" Then

        missingHeaders = AddText( _
            missingHeaders, "AI: Document Type")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_RCM).Value2) <> _
        "RCM APPLICABLE" Then

        missingHeaders = AddText( _
            missingHeaders, "AJ: RCM Applicable")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_TOTAL_TAX).Value2) <> _
        "TOTAL TAX" Then

        missingHeaders = AddText( _
            missingHeaders, "BK: Total Tax")

    End If

    If NormalizeText( _
        ws.Cells(1, COL_TOTAL_TAX_DIFF).Value2) <> _
        "TOTAL TAX DIFFERENCE" Then

        missingHeaders = AddText( _
            missingHeaders, "BL: Total Tax Difference")

    End If

    If Len(missingHeaders) > 0 Then

        Err.Raise _
            vbObjectError + 9301, _
            "ValidateReconciliationHeaders", _
            "The following required Reconciliation " & _
            "headings were not found:" & vbCrLf & _
            missingHeaders

    End If

End Sub


'===========================================================
' CREDIT NOTE SIGN VALIDATION
'===========================================================
Private Sub ValidateCreditNoteSigns( _
    ByRef dataValues As Variant, _
    ByVal colTreatment As Long)

    Dim i As Long
    Dim sourceText As String
    Dim statusText As String
    Dim rcmText As String
    Dim docType As String

    Dim totalTax As Double
    Dim positiveCount As Long
    Dim firstPositiveRow As Long

    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText( _
            dataValues(i, COL_SOURCE))

        statusText = NormalizeText( _
            dataValues(i, COL_STATUS))

        rcmText = SafeText( _
            dataValues(i, COL_RCM))

        If IsEligibleMissingRow( _
            sourceText, statusText, rcmText) Then

            docType = ResolveDocType( _
                dataValues, _
                i, _
                COL_DOC_TYPE, _
                colTreatment)

            If docType = "CN" Then

                totalTax = SafeNumber( _
                    dataValues( _
                        i, COL_TOTAL_TAX))

                If totalTax > 0.000001 Then

                    positiveCount = positiveCount + 1

                    If firstPositiveRow = 0 Then
                        firstPositiveRow = i + 1
                    End If

                End If

            End If

        End If

    Next i

    If positiveCount > 0 Then

        Err.Raise _
            vbObjectError + 9302, _
            "ValidateCreditNoteSigns", _
            Format$(positiveCount, "#,##0") & _
            " eligible Credit Note row(s) still have " & _
            "positive BK Total Tax." & vbCrLf & vbCrLf & _
            "First affected Reconciliation row: " & _
            Format$(firstPositiveRow, "#,##0") & vbCrLf & vbCrLf & _
            "Run RunCreditNoteSignFlip before running " & _
            "RunGSTINZeroNetMatch."

    End If

End Sub


'===========================================================
' INVOICE SERIES STATUS
'===========================================================
Private Function InvoiceSeriesStatusAllowed( _
    ByVal statusText As String) As Boolean

    statusText = NormalizeText(statusText)

    InvoiceSeriesStatusAllowed = _
        statusText = "MISSING IN BOOKS" Or _
        statusText = "MISSING IN GSTR-2B" Or _
        statusText = "REVIEW - MISMATCH"

End Function


'===========================================================
' INVOICE SERIES RCM
'
' Do not use ZeroNetRCMAllowed here because a split invoice
' may have "No" on the paired base row and "Not stated" on
' the separate suffix rows.
'
' Confirmed RCM and mixed RCM groups remain excluded.
'===========================================================
Private Function InvoiceSeriesRCMAllowed( _
    ByVal rcmText As String) As Boolean

    Select Case ClassifyZeroNetRCM(rcmText)

        Case "NO", "NOT STATED"
            InvoiceSeriesRCMAllowed = True

        Case Else
            InvoiceSeriesRCMAllowed = False

    End Select

End Function


'===========================================================
' INVOICE SERIES BASE
'
' Examples:
'   17       -> 17
'   17-A     -> 17
'   17/B     -> 17
'   INV-17   -> INV17
'   INV-17-A -> INV17
'
' The suffix is removed only when separated by -, /, space
' or period. Therefore, unrelated numbers are not globally
' collapsed by NormalizeInvoiceNo.
'===========================================================
Private Function InvoiceSeriesBase( _
    ByVal documentNo As String, _
    ByRef hasSeriesSuffix As Boolean) As String

    Dim cleanText As String
    Dim suffixText As String
    Dim separatorText As String

    cleanText = UCase$(Trim$(documentNo))
    hasSeriesSuffix = False

    If Len(cleanText) >= 3 Then

        suffixText = Right$(cleanText, 1)

        separatorText = Mid$( _
            cleanText, _
            Len(cleanText) - 1, _
            1)

        If suffixText Like "[A-Z]" And _
           (separatorText = "-" Or _
            separatorText = "/" Or _
            separatorText = "." Or _
            separatorText = " ") Then

            cleanText = Left$( _
                cleanText, _
                Len(cleanText) - 2)

            cleanText = Trim$(cleanText)
            hasSeriesSuffix = True

        End If

    End If

    InvoiceSeriesBase = AlphaNumericOnly(cleanText)

End Function


'===========================================================
' PASS 1E: INVOICE SERIES RESIDUAL MATCH
'===========================================================
Private Sub RunInvoiceSeriesResidualMatch( _
    ByVal ws As Worksheet, _
    ByRef dataValues As Variant, _
    ByVal colTreatment As Long, _
    ByRef matchedRowCount As Long)

    Dim buckets As Object
    Dim blockedBuckets As Object
    Dim docSeen As Object
    Dim rows As Collection

    Dim key As Variant
    Dim bucketKey As String

    Dim i As Long
    Dim k As Long
    Dim sheetRow As Long

    Dim statusText As String
    Dim oldStatus As String
    Dim docType As String

    Dim selfGSTIN As String
    Dim supplierGSTIN As String
    Dim sectionText As String
    Dim vendorName As String
    Dim vendorKey As String

    Dim rawDoc As String
    Dim docKey As String
    Dim familyBase As String
    Dim hasSuffix As Boolean

    Dim rowDate As Double

    Dim taxResidual As Double
    Dim taxableResidual As Double
    Dim igstResidual As Double
    Dim cgstResidual As Double
    Dim sgstResidual As Double

    Dim hasBaseDocument As Boolean
    Dim hasSuffixDocument As Boolean
    Dim hasPositiveTax As Boolean
    Dim hasNegativeTax As Boolean

    Dim hasReviewRow As Boolean
    Dim hasMissingBooksRow As Boolean
    Dim hasMissingGSTR2BRow As Boolean

    Dim rowTrace As String
    Dim documentTrace As String
    Dim basisText As String

    Set buckets = CreateObject("Scripting.Dictionary")
    buckets.CompareMode = vbTextCompare

    Set blockedBuckets = CreateObject("Scripting.Dictionary")
    blockedBuckets.CompareMode = vbTextCompare

    '-------------------------------------------------------
    ' Build invoice-family buckets.
    '-------------------------------------------------------
    For i = 1 To UBound(dataValues, 1)

        statusText = NormalizeText( _
            dataValues(i, COL_STATUS))

        If InvoiceSeriesStatusAllowed(statusText) Then

            docType = ResolveDocType( _
                dataValues, _
                i, _
                COL_DOC_TYPE, _
                colTreatment)

            'This rule is for regular split invoices.
            If docType = "REGULAR" Then

                rawDoc = DocNoFromRow( _
                    dataValues, _
                    i, _
                    statusText)

                familyBase = InvoiceSeriesBase( _
                    rawDoc, _
                    hasSuffix)

                selfGSTIN = NormalizeGSTIN( _
                    SafeText(dataValues( _
                        i, COL_SELF_GSTIN)))

                supplierGSTIN = SupplierGSTINFromRow( _
                    dataValues, _
                    i, _
                    statusText)

                sectionText = NormalizeText( _
                    dataValues(i, COL_SECTION))

                vendorName = VendorFromRow( _
                    dataValues, _
                    i, _
                    statusText)

                vendorKey = NormalizeVendorKey( _
                    vendorName)

                rowDate = DateFromRow( _
                    dataValues, _
                    i, _
                    statusText)

                If Len(selfGSTIN) > 0 And _
                   MK_IsValidGSTIN(supplierGSTIN) And _
                   Len(sectionText) > 0 And _
                   Len(vendorKey) > 0 And _
                   Len(familyBase) > 0 And _
                   rowDate > 0 Then

                    bucketKey = _
                        selfGSTIN & "|" & _
                        sectionText & "|" & _
                        supplierGSTIN & "|" & _
                        vendorKey & "|" & _
                        docType & "|" & _
                        Format$(CLng(rowDate), "0") & "|" & _
                        familyBase

                    Select Case ClassifyZeroNetRCM( _
                        SafeText(dataValues(i, COL_RCM)))

                        Case "NO", "NOT STATED"

                            AddRowToBucket _
                                buckets, _
                                bucketKey, _
                                i

                        Case Else

                            'If one member is RCM/conflicting/unrecognized,
                            'reject the entire invoice family.
                            blockedBuckets(bucketKey) = True

                    End Select

                End If

            End If

        End If

    Next i

    '-------------------------------------------------------
    ' Evaluate each invoice family.
    '-------------------------------------------------------
    For Each key In buckets.keys

        'Reject the entire family if any member is RCM,
        'conflicting or unrecognized.
        If blockedBuckets.Exists(CStr(key)) Then
            GoTo NextInvoiceSeries
        End If

        Set rows = buckets(CStr(key))

        If rows.Count < 2 Then
            GoTo NextInvoiceSeries
        End If

        Set docSeen = CreateObject("Scripting.Dictionary")
        docSeen.CompareMode = vbTextCompare

        taxResidual = 0#
        taxableResidual = 0#
        igstResidual = 0#
        cgstResidual = 0#
        sgstResidual = 0#

        hasBaseDocument = False
        hasSuffixDocument = False
        hasPositiveTax = False
        hasNegativeTax = False

        hasReviewRow = False
        hasMissingBooksRow = False
        hasMissingGSTR2BRow = False

        rowTrace = vbNullString
        documentTrace = vbNullString
        familyBase = vbNullString

        For k = 1 To rows.Count

            i = CLng(rows.item(k))

            statusText = NormalizeText( _
                dataValues(i, COL_STATUS))

            Select Case statusText

                Case "REVIEW - MISMATCH"
                    hasReviewRow = True

                Case "MISSING IN BOOKS"
                    hasMissingBooksRow = True

                Case "MISSING IN GSTR-2B"
                    hasMissingGSTR2BRow = True

            End Select

            rawDoc = DocNoFromRow( _
                dataValues, _
                i, _
                statusText)

            familyBase = InvoiceSeriesBase( _
                rawDoc, _
                hasSuffix)

            If hasSuffix Then
                hasSuffixDocument = True
            Else
                hasBaseDocument = True
            End If

            docKey = NormalizeInvoiceNo(rawDoc)

            If Not docSeen.Exists(docKey) Then

                docSeen.Add docKey, True

                If Len(documentTrace) > 0 Then
                    documentTrace = documentTrace & ", "
                End If

                documentTrace = _
                    documentTrace & "'" & rawDoc & "'"

            End If

            If Len(rowTrace) > 0 Then
                rowTrace = rowTrace & ", "
            End If

            rowTrace = _
                rowTrace & CStr(i + 1)

            taxResidual = taxResidual + _
                SafeNumber(dataValues( _
                    i, COL_TOTAL_TAX_DIFF))

            taxableResidual = taxableResidual + _
                SafeNumber(dataValues( _
                    i, COL_TAXABLE_DIFF))

            igstResidual = igstResidual + _
                SafeNumber(dataValues( _
                    i, COL_IGST_DIFF))

            cgstResidual = cgstResidual + _
                SafeNumber(dataValues( _
                    i, COL_CGST_DIFF))

            sgstResidual = sgstResidual + _
                SafeNumber(dataValues( _
                    i, COL_SGST_DIFF))

            If SafeNumber(dataValues( _
                i, COL_TOTAL_TAX_DIFF)) > 0.000001 Then

                hasPositiveTax = True

            ElseIf SafeNumber(dataValues( _
                i, COL_TOTAL_TAX_DIFF)) < -0.000001 Then

                hasNegativeTax = True

            End If

        Next k

        'Must contain a base invoice and at least one suffix.
        If Not hasBaseDocument Or _
           Not hasSuffixDocument Then
            GoTo NextInvoiceSeries
        End If

        'Do not match duplicate representations of one number.
        If docSeen.Count < 2 Then
            GoTo NextInvoiceSeries
        End If

        'Very large families are left for manual review.
        If docSeen.Count > INVOICE_SERIES_MAX_DOCS Then
            GoTo NextInvoiceSeries
        End If

        'Require evidence across reconciliation categories.
        If Not ( _
            (hasMissingBooksRow And hasMissingGSTR2BRow) Or _
            (hasReviewRow And _
                (hasMissingBooksRow Or hasMissingGSTR2BRow)) _
            ) Then

            GoTo NextInvoiceSeries

        End If

        'There must be tax residuals on opposite sides.
        If Not hasPositiveTax Or _
           Not hasNegativeTax Then
            GoTo NextInvoiceSeries
        End If

        'Taxable value must also be substantially netted.
        If Abs(taxableResidual) > INVOICE_VALUE_TOLERANCE Then
            GoTo NextInvoiceSeries
        End If

        'Prevent one tax head from offsetting another.
        If Abs(igstResidual) > AMOUNT_TOLERANCE Or _
           Abs(cgstResidual) > AMOUNT_TOLERANCE Or _
           Abs(sgstResidual) > AMOUNT_TOLERANCE Or _
           Abs(taxResidual) > AMOUNT_TOLERANCE Then

            GoTo NextInvoiceSeries

        End If

        basisText = _
            "Invoice series base '" & familyBase & _
            "' matched for documents " & _
            documentTrace & _
            "; sheet rows " & rowTrace & _
            "; Taxable Value residual = " & _
            Format$(Round2(taxableResidual), "0.00") & _
            "; IGST residual = " & _
            Format$(Round2(igstResidual), "0.00") & _
            "; CGST residual = " & _
            Format$(Round2(cgstResidual), "0.00") & _
            "; SGST residual = " & _
            Format$(Round2(sgstResidual), "0.00") & _
            "; Total Tax residual = " & _
            Format$(Round2(taxResidual), "0.00") & _
            "; tax tolerance = " & _
            Format$(AMOUNT_TOLERANCE, "0.00") & "."

        '---------------------------------------------------
        ' Apply the match to all rows in the invoice family.
        '---------------------------------------------------
        For k = 1 To rows.Count

            i = CLng(rows.item(k))
            sheetRow = i + 1

            oldStatus = NormalizeText( _
                dataValues(i, COL_STATUS))

            If INVOICE_SERIES_AUDIT_ONLY Then

                'Candidate only: log it, change nothing.
                AddLogEntry _
                    "Pass 1E - Invoice Series Candidate", _
                    sheetRow, _
                    SupplierGSTINFromRow( _
                        dataValues, i, oldStatus), _
                    DocNoFromRow( _
                        dataValues, i, oldStatus), _
                    oldStatus, _
                    oldStatus, _
                    basisText

            Else

                ws.Cells( _
                    sheetRow, COL_STATUS).value = _
                    STATUS_INVOICE_SERIES

                ws.Cells( _
                    sheetRow, COL_ACTION).value = _
                    "Remove from residual/review queue; " & _
                    "base invoice and suffix invoices net " & _
                    "within tolerance"

                ws.Cells( _
                    sheetRow, COL_BASIS).value = _
                    basisText

                ws.Cells( _
                    sheetRow, COL_NOTES).value = AddText( _
                    SafeText(ws.Cells( _
                        sheetRow, COL_NOTES).Value2), _
                    "Matched as one base/suffix invoice series")

                AddLogEntry _
                    "Pass 1E - Invoice Series Residual", _
                    sheetRow, _
                    SupplierGSTINFromRow( _
                        dataValues, i, oldStatus), _
                    DocNoFromRow( _
                        dataValues, i, oldStatus), _
                    oldStatus, _
                    STATUS_INVOICE_SERIES, _
                    basisText

                dataValues(i, COL_STATUS) = _
                    STATUS_INVOICE_SERIES

                matchedRowCount = _
                    matchedRowCount + 1

            End If

        Next k

NextInvoiceSeries:
    Next key

End Sub


'===========================================================
' ELIGIBILITY AND RCM
'===========================================================
Private Function IsEligibleMissingRow( _
    ByVal sourceText As String, _
    ByVal statusText As String, _
    ByVal rcmText As String) As Boolean

    If REQUIRE_MISSING_SOURCE_LABEL Then
        If sourceText <> "MISSING RECORDS - AGGREGATED" Then
            Exit Function
        End If
    End If

    If statusText <> "MISSING IN BOOKS" And _
       statusText <> "MISSING IN GSTR-2B" Then
        Exit Function
    End If

    IsEligibleMissingRow = ZeroNetRCMAllowed(rcmText)

End Function


Private Function ZeroNetRCMAllowed( _
    ByVal rcmText As String) As Boolean

    Dim modeText As String
    Dim rcmClass As String
    Dim detailAllowed As Boolean

    modeText = UCase$(Trim$(CStr( _
        ThisWorkbook.Worksheets("Control") _
            .Range("I47").Value2)))

    rcmClass = ClassifyZeroNetRCM(rcmText)

    Select Case rcmClass

        Case "YES"
            detailAllowed = ZeroNetControlBoolean( _
                "I48", False)

        Case "NO"
            detailAllowed = ZeroNetControlBoolean( _
                "I49", True)

        Case "MIXED"
            detailAllowed = ZeroNetControlBoolean( _
                "I50", False)

        Case "NOT STATED"
            detailAllowed = ZeroNetControlBoolean( _
                "I51", True)

        Case Else
            detailAllowed = ZeroNetControlBoolean( _
                "I52", False)

    End Select

    Select Case modeText

        Case "EXCLUDE ALL RCM"

            'RCM Yes and Mixed/Conflict are always excluded.
            ZeroNetRCMAllowed = detailAllowed And _
                rcmClass <> "YES" And _
                rcmClass <> "MIXED"

        Case "ONLY RCM"

            'Only confirmed RCM or Mixed/Conflict rows
            'can qualify, subject to their detail switches.
            ZeroNetRCMAllowed = detailAllowed And _
                (rcmClass = "YES" Or _
                 rcmClass = "MIXED")

        Case Else

            'USE DETAILED RULES, or an invalid/blank mode.
            ZeroNetRCMAllowed = detailAllowed

    End Select

End Function


Private Function ClassifyZeroNetRCM( _
    ByVal inputText As String) As String

    Dim cleanText As String
    Dim hasYes As Boolean
    Dim hasNo As Boolean

    cleanText = UCase$(Trim$(inputText))

    If Len(cleanText) = 0 Then
        ClassifyZeroNetRCM = "NOT STATED"
        Exit Function
    End If

    cleanText = Replace(cleanText, "|", " ")
    cleanText = Replace(cleanText, ":", " ")
    cleanText = Replace(cleanText, ";", " ")
    cleanText = Replace(cleanText, "/", " ")
    cleanText = Replace(cleanText, "\", " ")
    cleanText = Replace(cleanText, "-", " ")
    cleanText = Replace(cleanText, "(", " ")
    cleanText = Replace(cleanText, ")", " ")
    cleanText = Replace(cleanText, "=", " ")

    Do While InStr(cleanText, "  ") > 0
        cleanText = Replace(cleanText, "  ", " ")
    Loop

    cleanText = Trim$(cleanText)

    If InStr(1, cleanText, _
        "NOT STATED", vbTextCompare) > 0 Then

        ClassifyZeroNetRCM = "NOT STATED"
        Exit Function
    End If

    If InStr(1, cleanText, _
        "NOT APPLICABLE", vbTextCompare) > 0 Then

        ClassifyZeroNetRCM = "NO"
        Exit Function
    End If

    hasYes = _
        ZeroNetHasWord(cleanText, "YES") Or _
        ZeroNetHasWord(cleanText, "Y") Or _
        ZeroNetHasWord(cleanText, "TRUE") Or _
        ZeroNetHasWord(cleanText, "1") Or _
        ZeroNetHasWord(cleanText, "RCM") Or _
        ZeroNetHasWord(cleanText, "APPLICABLE")

    hasNo = _
        ZeroNetHasWord(cleanText, "NO") Or _
        ZeroNetHasWord(cleanText, "N") Or _
        ZeroNetHasWord(cleanText, "FALSE") Or _
        ZeroNetHasWord(cleanText, "0") Or _
        ZeroNetHasWord(cleanText, "NA")

    If hasYes And hasNo Then

        ClassifyZeroNetRCM = "MIXED"

    ElseIf hasYes Then

        ClassifyZeroNetRCM = "YES"

    ElseIf hasNo Then

        ClassifyZeroNetRCM = "NO"

    Else

        ClassifyZeroNetRCM = "UNRECOGNIZED"

    End If

End Function


Private Function ZeroNetHasWord( _
    ByVal sourceText As String, _
    ByVal targetWord As String) As Boolean

    ZeroNetHasWord = InStr( _
        1, _
        " " & sourceText & " ", _
        " " & targetWord & " ", _
        vbTextCompare) > 0

End Function


'===========================================================
' PASS 5C HELPER: SUBSET NET SET-OFF (per Supplier GSTIN)
'===========================================================
Private Sub RunSubsetNetMatch( _
    ByVal ws As Worksheet, _
    ByRef dataValues As Variant, _
    ByRef matchedRows As Long)

    Dim bookRows As Object
    Dim gstnRows As Object
    Dim i As Long
    Dim sourceText As String
    Dim statusText As String
    Dim rcmText As String
    Dim gstin As String
    Dim key As Variant
    Dim iter As Long
    Dim nA As Long
    Dim nG As Long
    Dim aRows() As String
    Dim gRows() As String
    Dim aDoc() As String
    Dim gDoc() As String
    Dim unitDict As Object
    Dim docKey As String
    Dim idx As Long
    Dim parts() As String
    Dim p As Long
    Dim aAmt() As Double
    Dim gAmt() As Double
    Dim sumA() As Double
    Dim sumG() As Double
    Dim popA() As Long
    Dim popG() As Long
    Dim m As Long
    Dim n As Long
    Dim low As Long
    Dim bitIdx As Long
    Dim d As Double
    Dim cnt As Long
    Dim bestCnt As Long
    Dim bestDiff As Double
    Dim bestA As Long
    Dim bestG As Long
    Dim k As Long
    Dim col As Collection
    Dim rowsA As String
    Dim rowsG As String
    Dim totA As Double
    Dim totG As Double
    Dim basisText As String
    Dim oldStatus As String
    Dim sheetRow As Long

    Set bookRows = CreateObject("Scripting.Dictionary")
    Set gstnRows = CreateObject("Scripting.Dictionary")
    bookRows.CompareMode = vbTextCompare
    gstnRows.CompareMode = vbTextCompare

    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText(dataValues(i, COL_SOURCE))
        statusText = NormalizeText(dataValues(i, COL_STATUS))
        rcmText = SafeText(dataValues(i, COL_RCM))

        If IsEligibleMissingRow(sourceText, statusText, rcmText) Then

            gstin = SupplierGSTINFromRow(dataValues, i, statusText)

            If Len(gstin) > 0 Then

                If statusText = "MISSING IN GSTR-2B" Then
                    AddRowToBucket bookRows, gstin, i
                Else
                    AddRowToBucket gstnRows, gstin, i
                End If

            End If

        End If

    Next i

    For Each key In bookRows.keys

        If Not gstnRows.Exists(CStr(key)) Then GoTo NextSubsetGSTIN

        gstin = CStr(key)

        For iter = 1 To 25

            'Collect rows of this GSTIN that are still unmatched.
            nA = 0
            nG = 0
            ReDim aAmt(1 To bookRows(gstin).Count)
            ReDim gAmt(1 To gstnRows(gstin).Count)

            'An invoice is picked as a whole: all its rows on that side
            'are grouped under the same document number.
            ReDim aRows(1 To bookRows(gstin).Count)
            ReDim aDoc(1 To bookRows(gstin).Count)
            ReDim gRows(1 To gstnRows(gstin).Count)
            ReDim gDoc(1 To gstnRows(gstin).Count)

            Set unitDict = CreateObject("Scripting.Dictionary")
            Set col = bookRows(gstin)
            For k = 1 To col.Count
                i = CLng(col.item(k))
                If NormalizeText(dataValues(i, COL_STATUS)) = _
                        "MISSING IN GSTR-2B" Then
                    docKey = NormalizeInvoiceNo(DocNoFromRow( _
                        dataValues, i, "MISSING IN GSTR-2B"))
                    If Len(docKey) = 0 Then docKey = "ROW" & CStr(i)
                    If unitDict.Exists(docKey) Then
                        idx = unitDict(docKey)
                        aRows(idx) = aRows(idx) & "," & CStr(i)
                    Else
                        nA = nA + 1
                        idx = nA
                        unitDict.Add docKey, idx
                        aRows(idx) = CStr(i)
                        aDoc(idx) = DocNoFromRow(dataValues, i, _
                            "MISSING IN GSTR-2B")
                        aAmt(idx) = 0#
                    End If
                    aAmt(idx) = aAmt(idx) + _
                        SafeNumber(dataValues(i, COL_TOTAL_TAX))
                End If
            Next k

            Set unitDict = CreateObject("Scripting.Dictionary")
            Set col = gstnRows(gstin)
            For k = 1 To col.Count
                i = CLng(col.item(k))
                If NormalizeText(dataValues(i, COL_STATUS)) = _
                        "MISSING IN BOOKS" Then
                    docKey = NormalizeInvoiceNo(DocNoFromRow( _
                        dataValues, i, "MISSING IN BOOKS"))
                    If Len(docKey) = 0 Then docKey = "ROW" & CStr(i)
                    If unitDict.Exists(docKey) Then
                        idx = unitDict(docKey)
                        gRows(idx) = gRows(idx) & "," & CStr(i)
                    Else
                        nG = nG + 1
                        idx = nG
                        unitDict.Add docKey, idx
                        gRows(idx) = CStr(i)
                        gDoc(idx) = DocNoFromRow(dataValues, i, _
                            "MISSING IN BOOKS")
                        gAmt(idx) = 0#
                    End If
                    gAmt(idx) = gAmt(idx) + _
                        SafeNumber(dataValues(i, COL_TOTAL_TAX))
                End If
            Next k

            If nA = 0 Or nG = 0 Then Exit For
            If nA > SUBSET_MAX_SIDE Or nG > SUBSET_MAX_SIDE Then Exit For

            'Subset totals for each side.
            ReDim sumA(0 To (2 ^ nA) - 1)
            ReDim popA(0 To (2 ^ nA) - 1)
            ReDim sumG(0 To (2 ^ nG) - 1)
            ReDim popG(0 To (2 ^ nG) - 1)

            For m = 1 To (2 ^ nA) - 1
                low = m And (-m)
                bitIdx = Int(Log(low) / Log(2#) + 0.5) + 1
                sumA(m) = sumA(m And (m - 1)) + aAmt(bitIdx)
                popA(m) = popA(m And (m - 1)) + 1
            Next m

            For m = 1 To (2 ^ nG) - 1
                low = m And (-m)
                bitIdx = Int(Log(low) / Log(2#) + 0.5) + 1
                sumG(m) = sumG(m And (m - 1)) + gAmt(bitIdx)
                popG(m) = popG(m And (m - 1)) + 1
            Next m

            'Best combination: most rows covered, then smallest gap.
            bestCnt = 0
            bestDiff = 0#
            bestA = 0
            bestG = 0

            For m = 1 To (2 ^ nA) - 1
                For n = 1 To (2 ^ nG) - 1

                    d = Abs(sumA(m) - sumG(n))

                    If d <= MATCH_TOLERANCE + 0.000001 Then
                        cnt = popA(m) + popG(n)
                        If cnt > bestCnt Or _
                           (cnt = bestCnt And d < bestDiff) Then
                            bestCnt = cnt
                            bestDiff = d
                            bestA = m
                            bestG = n
                        End If
                    End If

                Next n
            Next m

            If bestCnt = 0 Then Exit For

            'Build the trace text for the chosen rows.
            rowsA = ""
            rowsG = ""
            totA = sumA(bestA)
            totG = sumG(bestG)

            For k = 1 To nA
                If (bestA And (2 ^ (k - 1))) <> 0 Then
                    If Len(rowsA) > 0 Then rowsA = rowsA & "; "
                    rowsA = rowsA & "sheet row(s) " & _
                        SheetRowList(aRows(k)) & " [" & aDoc(k) & _
                        " = " & Format$(aAmt(k), "0.00") & "]"
                End If
            Next k

            For k = 1 To nG
                If (bestG And (2 ^ (k - 1))) <> 0 Then
                    If Len(rowsG) > 0 Then rowsG = rowsG & "; "
                    rowsG = rowsG & "sheet row(s) " & _
                        SheetRowList(gRows(k)) & " [" & gDoc(k) & _
                        " = " & Format$(gAmt(k), "0.00") & "]"
                End If
            Next k

            basisText = "Supplier GSTIN " & gstin & _
                ": Books (Missing in GSTR-2B) " & rowsA & _
                " total " & Format$(totA, "0.00") & _
                " net off against GSTR-2B (Missing in Books) " & _
                rowsG & " total " & Format$(totG, "0.00") & _
                "; absolute difference = " & _
                Format$(Round2(bestDiff), "0.00") & _
                "; tolerance = " & Format$(MATCH_TOLERANCE, "0.00") & "."

            'Apply to every row of every chosen invoice, both sides.
            For k = 1 To nA + nG

                If k <= nA Then
                    If (bestA And (2 ^ (k - 1))) = 0 Then GoTo NextSubsetUnit
                    parts = Split(aRows(k), ",")
                    oldStatus = "MISSING IN GSTR-2B"
                Else
                    If (bestG And (2 ^ (k - nA - 1))) = 0 Then GoTo NextSubsetUnit
                    parts = Split(gRows(k - nA), ",")
                    oldStatus = "MISSING IN BOOKS"
                End If

                For p = LBound(parts) To UBound(parts)

                    i = CLng(parts(p))
                    sheetRow = i + 1

                    ws.Cells(sheetRow, COL_STATUS).value = STATUS_SUBSET_NET

                    ws.Cells(sheetRow, COL_ACTION).value = _
                        "Remove from residual missing queue; " & _
                        "whole invoices net off within tolerance " & _
                        "- see Basis for the matched rows"

                    ws.Cells(sheetRow, COL_BASIS).value = basisText

                    ws.Cells(sheetRow, COL_NOTES).value = AddText( _
                        SafeText(ws.Cells(sheetRow, COL_NOTES).Value2), _
                        "Matched by GSTIN-wise combination net set-off")

                    AddLogEntry "Pass 5C - Combination Net Setoff", _
                        sheetRow, gstin, _
                        DocNoFromRow(dataValues, i, oldStatus), _
                        oldStatus, STATUS_SUBSET_NET, _
                        "Books " & rowsA & " vs GSTR-2B " & _
                        rowsG & "; difference = " & _
                        Format$(Round2(bestDiff), "0.00")

                    dataValues(i, COL_STATUS) = STATUS_SUBSET_NET
                    matchedRows = matchedRows + 1

                Next p

NextSubsetUnit:
            Next k

        Next iter

NextSubsetGSTIN:
    Next key

End Sub


'===========================================================
' PASS 1A HELPER: SAME-BOOK COMBINATION SET-OFF
'===========================================================
Private Sub RunSameBookComboSetoff( _
    ByVal ws As Worksheet, _
    ByRef dataValues As Variant, _
    ByVal colTreatment As Long, _
    ByVal tolerance As Double, _
    ByRef setoffRows As Long)

    Const MAX_UNITS As Long = 16

    Dim buckets As Object
    Dim i As Long
    Dim sourceText As String
    Dim statusText As String
    Dim rcmText As String
    Dim gstin As String
    Dim selfGSTIN As String
    Dim docType As String
    Dim key As Variant
    Dim col As Collection
    Dim unitDict As Object
    Dim docKey As String
    Dim idx As Long
    Dim k As Long
    Dim n As Long
    Dim m As Long
    Dim low As Long
    Dim bitIdx As Long
    Dim iter As Long
    Dim uRows() As String
    Dim uDoc() As String
    Dim uAmt() As Double
    Dim sums() As Double
    Dim pops() As Long
    Dim hasNeg() As Boolean
    Dim hasPos() As Boolean
    Dim d As Double
    Dim cnt As Long
    Dim bestCnt As Long
    Dim bestDiff As Double
    Dim bestMask As Long
    Dim parts() As String
    Dim p As Long
    Dim unitList As String
    Dim basisText As String
    Dim oldStatus As String
    Dim sheetRow As Long

    Set buckets = CreateObject("Scripting.Dictionary")
    buckets.CompareMode = vbTextCompare

    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText(dataValues(i, COL_SOURCE))
        statusText = NormalizeText(dataValues(i, COL_STATUS))
        rcmText = SafeText(dataValues(i, COL_RCM))

        If IsEligibleMissingRow(sourceText, statusText, rcmText) Then

            gstin = SupplierGSTINFromRow( _
                dataValues, _
                i, _
                statusText)

            selfGSTIN = NormalizeGSTIN( _
                SafeText(dataValues(i, COL_SELF_GSTIN)))

            docType = ResolveDocType( _
                dataValues, _
                i, _
                COL_DOC_TYPE, _
                colTreatment)

            If MK_IsValidGSTIN(selfGSTIN) And _
               MK_IsValidGSTIN(gstin) And _
               (docType = "REGULAR" Or _
                docType = "DN" Or _
                docType = "CN") Then

                AddRowToBucket _
                    buckets, _
                    statusText & "|" & _
                    gstin & "|" & _
                    selfGSTIN, _
                    i

            End If

        End If

    Next i

    For Each key In buckets.keys

        For iter = 1 To 25

            Set col = buckets(CStr(key))
            Set unitDict = CreateObject("Scripting.Dictionary")
            ReDim uRows(1 To col.Count)
            ReDim uDoc(1 To col.Count)
            ReDim uAmt(1 To col.Count)
            n = 0

            For k = 1 To col.Count

                i = CLng(col.item(k))
                statusText = NormalizeText(dataValues(i, COL_STATUS))

                If statusText = "MISSING IN GSTR-2B" Or _
                   statusText = "MISSING IN BOOKS" Then

                    docType = ResolveDocType( _
                        dataValues, i, COL_DOC_TYPE, colTreatment)

                    docKey = docType & "|" & NormalizeInvoiceNo( _
                        DocNoFromRow(dataValues, i, statusText))

                    If Right$(docKey, 1) = "|" Then
                        docKey = docKey & "ROW" & CStr(i)
                    End If

                    If unitDict.Exists(docKey) Then
                        idx = unitDict(docKey)
                        uRows(idx) = uRows(idx) & "," & CStr(i)
                    Else
                        n = n + 1
                        idx = n
                        unitDict.Add docKey, idx
                        uRows(idx) = CStr(i)
                        uDoc(idx) = DocNoFromRow(dataValues, i, statusText)
                        uAmt(idx) = 0#
                    End If

                    uAmt(idx) = uAmt(idx) + _
                        SafeNumber(dataValues(i, COL_TOTAL_TAX))

                End If

            Next k

            If n < 2 Or n > MAX_UNITS Then Exit For

            ReDim sums(0 To (2 ^ n) - 1)
            ReDim pops(0 To (2 ^ n) - 1)
            ReDim hasNeg(0 To (2 ^ n) - 1)
            ReDim hasPos(0 To (2 ^ n) - 1)

            For m = 1 To (2 ^ n) - 1
                low = m And (-m)
                bitIdx = Int(Log(low) / Log(2#) + 0.5) + 1
                sums(m) = sums(m And (m - 1)) + uAmt(bitIdx)
                pops(m) = pops(m And (m - 1)) + 1
                hasNeg(m) = hasNeg(m And (m - 1)) Or (uAmt(bitIdx) < 0)
                hasPos(m) = hasPos(m And (m - 1)) Or (uAmt(bitIdx) > 0)
            Next m

            bestCnt = 0
            bestDiff = 0#
            bestMask = 0

            For m = 1 To (2 ^ n) - 1

                If hasNeg(m) And hasPos(m) Then

                    d = Abs(sums(m))

                    If d <= tolerance + 0.000001 Then
                        cnt = pops(m)
                        If cnt > bestCnt Or _
                           (cnt = bestCnt And d < bestDiff) Then
                            bestCnt = cnt
                            bestDiff = d
                            bestMask = m
                        End If
                    End If

                End If

            Next m

            If bestCnt = 0 Then Exit For

            unitList = ""

            For k = 1 To n
                If (bestMask And (2 ^ (k - 1))) <> 0 Then
                    If Len(unitList) > 0 Then unitList = unitList & "; "
                    unitList = unitList & "sheet row(s) " & _
                        SheetRowList(uRows(k)) & " [" & uDoc(k) & _
                        " = " & Format$(uAmt(k), "0.00") & "]"
                End If
            Next k

            basisText = "Supplier GSTIN " & Split(CStr(key), "|")(1) & _
                " (" & Split(CStr(key), "|")(0) & "): " & _
                "Invoices/Debit Notes and Credit Notes " & unitList & _
                " net to " & Format$(Round2(sums(bestMask)), "0.00") & _
                "; tolerance = " & Format$(tolerance, "0.00") & "."

            For k = 1 To n

                If (bestMask And (2 ^ (k - 1))) <> 0 Then

                    parts = Split(uRows(k), ",")

                    For p = LBound(parts) To UBound(parts)

                        i = CLng(parts(p))
                        sheetRow = i + 1
                        oldStatus = NormalizeText(dataValues(i, COL_STATUS))

                        ws.Cells(sheetRow, COL_STATUS).value = _
                            STATUS_SETOFF_SAME_BOOK

                        ws.Cells(sheetRow, COL_ACTION).value = _
                            "Remove from residual missing queue; whole " & _
                            "documents net to zero within tolerance " & _
                            "- see Basis for the matched rows"

                        ws.Cells(sheetRow, COL_BASIS).value = basisText

                        ws.Cells(sheetRow, COL_NOTES).value = AddText( _
                            SafeText(ws.Cells(sheetRow, COL_NOTES).Value2), _
                            "Set off in the same book against other documents")

                        AddLogEntry "Pass 1A - Same Book Combination Setoff", _
                            sheetRow, Split(CStr(key), "|")(1), _
                            DocNoFromRow(dataValues, i, oldStatus), _
                            oldStatus, STATUS_SETOFF_SAME_BOOK, _
                            unitList & "; net = " & _
                            Format$(Round2(sums(bestMask)), "0.00")

                        dataValues(i, COL_STATUS) = STATUS_SETOFF_SAME_BOOK
                        setoffRows = setoffRows + 1

                    Next p

                End If

            Next k

        Next iter

    Next key

End Sub


Private Function SheetRowList(ByVal indexList As String) As String

    Dim parts() As String
    Dim p As Long

    parts = Split(indexList, ",")

    For p = LBound(parts) To UBound(parts)
        If Len(SheetRowList) > 0 Then SheetRowList = SheetRowList & "+"
        SheetRowList = SheetRowList & CStr(CLng(parts(p)) + 1)
    Next p

End Function


Private Function ZeroNetControlNumber( _
    ByVal cellAddress As String, _
    ByVal defaultValue As Double) As Double

    Dim v As Variant

    v = ThisWorkbook.Worksheets("Control").Range(cellAddress).Value2

    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        ZeroNetControlNumber = defaultValue
    ElseIf IsNumeric(v) Then
        ZeroNetControlNumber = Abs(CDbl(v))
    Else
        ZeroNetControlNumber = defaultValue
    End If

End Function


Private Function ZeroNetControlBoolean( _
    ByVal cellAddress As String, _
    ByVal defaultValue As Boolean) As Boolean

    Dim inputValue As Variant
    Dim inputText As String

    inputValue = ThisWorkbook.Worksheets( _
        "Control").Range(cellAddress).Value2

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        ZeroNetControlBoolean = defaultValue
        Exit Function

    End If

    If VarType(inputValue) = vbBoolean Then

        ZeroNetControlBoolean = CBool(inputValue)
        Exit Function

    End If

    inputText = UCase$(Trim$(CStr(inputValue)))

    Select Case inputText

        Case "TRUE", "YES", "Y", "1"
            ZeroNetControlBoolean = True

        Case "FALSE", "NO", "N", "0"
            ZeroNetControlBoolean = False

        Case Else
            ZeroNetControlBoolean = defaultValue

    End Select

End Function


'===========================================================
' DICTIONARY BUCKET HELPER
'===========================================================
Private Sub AddRowToBucket( _
    ByVal dictionary As Object, _
    ByVal bucketKey As String, _
    ByVal rowIndex As Long)

    Dim rowCollection As Collection

    If dictionary.Exists(bucketKey) Then

        Set rowCollection = _
            dictionary(bucketKey)

    Else

        Set rowCollection = New Collection

        dictionary.Add _
            bucketKey, rowCollection

    End If

    rowCollection.Add rowIndex

End Sub


'===========================================================
' LOGGING
'===========================================================
Private Sub PrepareLogSheet()

    Dim currentSheet As Worksheet

    Set wsLog = Nothing

    For Each currentSheet In _
        ThisWorkbook.Worksheets

        If StrComp( _
            currentSheet.name, _
            LOG_SHEET_NAME, _
            vbTextCompare) = 0 Then

            Set wsLog = currentSheet
            Exit For

        End If

    Next currentSheet

    If wsLog Is Nothing Then

        Set wsLog = _
            ThisWorkbook.Worksheets.Add( _
                After:=ThisWorkbook.Worksheets( _
                    ThisWorkbook.Worksheets.Count))

        wsLog.name = LOG_SHEET_NAME

    End If

    wsLog.Cells.Clear

    wsLog.Cells(1, 1).value = _
        "Reco Automation Log - Run at " & _
        Format$(Now, "dd-mmm-yyyy hh:nn:ss")

    wsLog.Cells(1, 1).Font.Bold = True

    wsLog.Cells(2, 1).value = "Pass"
    wsLog.Cells(2, 2).value = "Sheet Row"
    wsLog.Cells(2, 3).value = "Supplier GSTIN"
    wsLog.Cells(2, 4).value = "Invoice No"
    wsLog.Cells(2, 5).value = "Old Status"
    wsLog.Cells(2, 6).value = "New Status"
    wsLog.Cells(2, 7).value = "Reason / Basis"

    wsLog.rows(2).Font.Bold = True

    logRow = 3

End Sub


Private Sub AddLogEntry( _
    ByVal passName As String, _
    ByVal sheetRow As Long, _
    ByVal gstin As String, _
    ByVal invoiceNo As String, _
    ByVal oldStatus As String, _
    ByVal newStatus As String, _
    ByVal reasonText As String)

    If wsLog Is Nothing Then Exit Sub

    wsLog.Cells(logRow, 1).value = passName
    wsLog.Cells(logRow, 2).value = sheetRow
    wsLog.Cells(logRow, 3).value = gstin
    wsLog.Cells(logRow, 4).value = invoiceNo
    wsLog.Cells(logRow, 5).value = oldStatus
    wsLog.Cells(logRow, 6).value = newStatus
    wsLog.Cells(logRow, 7).value = reasonText

    logRow = logRow + 1

End Sub


Private Sub WriteLogSummary( _
    ByVal bankRows As Long, _
    ByVal invoiceMatchRows As Long, _
    ByVal invoiceMatchDiffRows As Long, _
    ByVal setoffRows As Long, _
    ByVal setoffVendorDiffRows As Long, _
    ByVal matchedRows As Long, _
    ByVal qualifiedGSTINCount As Long, _
    ByVal aggregateFallbackRows As Long)

    If wsLog Is Nothing Then Exit Sub

    logRow = logRow + 1

    wsLog.Cells(logRow, 1).value = "SUMMARY"
    wsLog.Cells(logRow, 1).Font.Bold = True

    logRow = logRow + 1
    
    wsLog.Cells(logRow, 1).value = _
        "Rows updated to MATCHED - " & _
        "INVOICE/CN SETOFF:"

    wsLog.Cells(logRow, 2).value = _
        setoffRows

    logRow = logRow + 1

    wsLog.Cells(logRow, 1).value = _
        "  ...of which vendor name differed " & _
        "(Pass 2B fallback, review recommended):"

    wsLog.Cells(logRow, 2).value = _
        setoffVendorDiffRows

    logRow = logRow + 1

    wsLog.Cells(logRow, 1).value = _
        "Rows updated to MATCHED:"

    wsLog.Cells(logRow, 2).value = _
        invoiceMatchRows

    logRow = logRow + 1

    wsLog.Cells(logRow, 1).value = _
        "Rows updated to INVOICE MATCHED - " & _
        "AMOUNT DIFFERENCE:"

    wsLog.Cells(logRow, 2).value = _
        invoiceMatchDiffRows

    logRow = logRow + 1

    wsLog.Cells(logRow, 1).value = _
        "Rows updated to MATCHED - " & _
        "INVOICE/CN SETOFF:"

    wsLog.Cells(logRow, 2).value = _
        setoffRows

    logRow = logRow + 1

    wsLog.Cells(logRow, 1).value = _
        "Rows updated to MATCHED AFTER AGGREGATION:"

    wsLog.Cells(logRow, 2).value = matchedRows

    logRow = logRow + 1

    wsLog.Cells(logRow, 1).value = _
        "Supplier GSTIN(s) qualified within tolerance:"

    wsLog.Cells(logRow, 2).value = _
        qualifiedGSTINCount

    logRow = logRow + 1

    wsLog.Cells(logRow, 1).value = _
        "Rows updated to MATCHED AFTER AGGREGATION " & _
        "(GSTIN STATE/VENDOR FALLBACK):"

    wsLog.Cells(logRow, 2).value = _
        aggregateFallbackRows

    wsLog.Columns("A:G").AutoFit
    wsLog.Columns("G:G").columnWidth = 85
    wsLog.Columns("G:G").WrapText = True

End Sub


'===========================================================
' DOCUMENT TYPE
'===========================================================
Private Function ResolveDocType( _
    ByRef dataValues As Variant, _
    ByVal rowIndex As Long, _
    ByVal colDocType As Long, _
    ByVal colTreatment As Long) As String

    Dim treatmentText As String
    Dim finalType As String
    Dim typeKey As String

    finalType = SafeText( _
        dataValues(rowIndex, colDocType))

    If colTreatment > 0 Then

        treatmentText = SafeText( _
            dataValues(rowIndex, colTreatment))

        If InStr( _
            1, treatmentText, _
            "Treat as CN", vbTextCompare) > 0 Then

            finalType = "CN"

        ElseIf InStr( _
            1, treatmentText, _
            "Treat as DN", vbTextCompare) > 0 Then

            finalType = "DN"

        End If

    End If

    typeKey = AlphaNumericOnly(finalType)

    Select Case typeKey

        Case "REGULAR", _
             "REGULARINVOICE", _
             "INVOICE", _
             "TAXINVOICE", _
             "B2B", _
             "B2BA"

            ResolveDocType = "REGULAR"

        Case "CN", _
             "CREDIT", _
             "CREDITNOTE", _
             "CREDITMEMO"

            ResolveDocType = "CN"

        Case "DN", _
             "DEBIT", _
             "DEBITNOTE", _
             "DEBITMEMO"

            ResolveDocType = "DN"

        Case Else

            ResolveDocType = _
                UCase$(Trim$(finalType))

    End Select

End Function


Private Function FindHeaderColumnLocal( _
    ByVal ws As Worksheet, _
    ByVal headerText As String) As Long

    Dim lastCol As Long
    Dim col As Long
    Dim targetText As String

    targetText = NormalizeText(headerText)

    lastCol = ws.Cells( _
        1, ws.Columns.Count).End(xlToLeft).Column

    For col = 1 To lastCol

        If NormalizeText( _
            ws.Cells(1, col).Value2) = _
            targetText Then

            FindHeaderColumnLocal = col
            Exit Function

        End If

    Next col

End Function


'===========================================================
' ROW VALUE SELECTION
'===========================================================
Private Function SupplierGSTINFromRow( _
    ByRef dataValues As Variant, _
    ByVal rowIndex As Long, _
    ByVal statusText As String) As String

    Dim result As String

    If NormalizeText(statusText) = _
        "MISSING IN BOOKS" Then

        result = NormalizeGSTIN( _
            SafeText(dataValues( _
                rowIndex, COL_GSTIN_GSTN)))

        If Len(result) = 0 Then

            result = NormalizeGSTIN( _
                SafeText(dataValues( _
                    rowIndex, COL_GSTIN_BOA)))

        End If

    Else

        result = NormalizeGSTIN( _
            SafeText(dataValues( _
                rowIndex, COL_GSTIN_BOA)))

        If Len(result) = 0 Then

            result = NormalizeGSTIN( _
                SafeText(dataValues( _
                    rowIndex, COL_GSTIN_GSTN)))

        End If

    End If

    SupplierGSTINFromRow = result

End Function


Private Function DocNoFromRow( _
    ByRef dataValues As Variant, _
    ByVal rowIndex As Long, _
    ByVal statusText As String) As String

    Dim result As String

    If NormalizeText(statusText) = _
        "MISSING IN BOOKS" Then

        result = SafeText( _
            dataValues(rowIndex, COL_DOC_GSTN))

        If Len(result) = 0 Then

            result = SafeText( _
                dataValues(rowIndex, COL_DOC_BOA))

        End If

    Else

        result = SafeText( _
            dataValues(rowIndex, COL_DOC_BOA))

        If Len(result) = 0 Then

            result = SafeText( _
                dataValues(rowIndex, COL_DOC_GSTN))

        End If

    End If

    DocNoFromRow = result

End Function


Private Function InvoiceValueFromRow( _
    ByRef dataValues As Variant, _
    ByVal rowIndex As Long, _
    ByVal statusText As String) As Double

    Dim result As Double

    If NormalizeText(statusText) = _
        "MISSING IN BOOKS" Then

        result = SafeNumber( _
            dataValues( _
                rowIndex, COL_INVVAL_GSTN))

        If result = 0 Then

            result = SafeNumber( _
                dataValues( _
                    rowIndex, COL_INVVAL_BOA))

        End If

    Else

        result = SafeNumber( _
            dataValues( _
                rowIndex, COL_INVVAL_BOA))

        If result = 0 Then

            result = SafeNumber( _
                dataValues( _
                    rowIndex, COL_INVVAL_GSTN))

        End If

    End If

    InvoiceValueFromRow = result

End Function

Private Function StateSetoffKey( _
    ByRef dataValues As Variant, _
    ByVal rowIndex As Long, _
    ByVal statusText As String) As String

    Dim supplierGSTIN As String
    Dim stateCode As String

    supplierGSTIN = SupplierGSTINFromRow( _
        dataValues, _
        rowIndex, _
        statusText)

    If Len(supplierGSTIN) < 2 Then
        Exit Function
    End If

    stateCode = Left$( _
        supplierGSTIN, _
        2)

    StateSetoffKey = _
        stateCode & "|" & _
        NormalizeText(statusText)

End Function

Private Function VendorFromRow( _
    ByRef dataValues As Variant, _
    ByVal rowIndex As Long, _
    ByVal statusText As String) As String

    Dim result As String

    If NormalizeText(statusText) = _
        "MISSING IN BOOKS" Then

        result = SafeText( _
            dataValues( _
                rowIndex, COL_VENDOR_GSTN))

        If Len(result) = 0 Then

            result = SafeText( _
                dataValues( _
                    rowIndex, COL_VENDOR_BOA))

        End If

    Else

        result = SafeText( _
            dataValues( _
                rowIndex, COL_VENDOR_BOA))

        If Len(result) = 0 Then

            result = SafeText( _
                dataValues( _
                    rowIndex, COL_VENDOR_GSTN))

        End If

    End If
    
    

    VendorFromRow = result

End Function


'===========================================================
' BANK VENDOR
'===========================================================
Private Function IsBankVendor( _
    ByVal vendorName As String) As Boolean

    Dim expression As Object

    If Len(Trim$(vendorName)) = 0 Then
        Exit Function
    End If

    Set expression = CreateObject( _
        "VBScript.RegExp")

    expression.Global = False
    expression.IgnoreCase = True

    expression.Pattern = _
        "(^|[^A-Z0-9])BANK([^A-Z0-9]|$)"

    IsBankVendor = expression.Test( _
        UCase$(vendorName))

End Function


'===========================================================
' NORMALIZATION
'===========================================================
Private Function NormalizeGSTIN( _
    ByVal inputValue As String) As String

    NormalizeGSTIN = AlphaNumericOnly( _
        inputValue)

End Function


Private Function NormalizeInvoiceNo( _
    ByVal inputValue As String) As String

    'INV-001, INV/001 and INV 001 all become INV001.
    NormalizeInvoiceNo = AlphaNumericOnly( _
        inputValue)

End Function


Private Function NormalizeText( _
    ByVal inputValue As Variant) As String

    NormalizeText = UCase$( _
        Trim$(SafeText(inputValue)))

End Function


Private Function AlphaNumericOnly( _
    ByVal inputValue As String) As String

    Dim i As Long
    Dim characterValue As String
    Dim result As String

    inputValue = UCase$(Trim$(inputValue))

    For i = 1 To Len(inputValue)

        characterValue = Mid$(inputValue, i, 1)

        If characterValue Like "[A-Z0-9]" Then
            result = result & characterValue
        End If

    Next i

    AlphaNumericOnly = result

End Function


'===========================================================
' VENDOR NAME NORMALIZATION
'===========================================================
Private Function NormalizeVendorKey( _
    ByVal vendorName As String) As String

    'Case, punctuation, &/AND, Pvt/Private/Ltd/Limited, M/S,
    'plural/singular and ENGG. are ignored (modRecoMatchKeys).
    NormalizeVendorKey = MK_VendorCanon(vendorName)

End Function


'===========================================================
' NUMBER AND TEXT HELPERS
'===========================================================
Private Function SafeText( _
    ByVal inputValue As Variant) As String

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    SafeText = Trim$(CStr(inputValue))

End Function


Private Function SafeNumber( _
    ByVal inputValue As Variant) As Double

    Dim numberText As String
    Dim isNegative As Boolean

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    If IsNumeric(inputValue) Then

        SafeNumber = CDbl(inputValue)
        Exit Function

    End If

    numberText = Trim$(CStr(inputValue))

    If Len(numberText) = 0 Or _
       numberText = "-" Then

        Exit Function

    End If

    isNegative = _
        Left$(numberText, 1) = "(" And _
        Right$(numberText, 1) = ")"

    numberText = Replace(numberText, ",", "")
    numberText = Replace(numberText, ChrW(8377), "")
    numberText = Replace(numberText, ChrW(160), "")
    numberText = Replace( _
        numberText, "INR", "", _
        1, -1, vbTextCompare)

    numberText = Replace(numberText, "(", "")
    numberText = Replace(numberText, ")", "")
    numberText = Trim$(numberText)

    If IsNumeric(numberText) Then

        SafeNumber = CDbl(numberText)

        If isNegative Then
            SafeNumber = -Abs(SafeNumber)
        End If

    End If

End Function


Private Function Round2( _
    ByVal inputValue As Double) As Double

    Round2 = Application.WorksheetFunction.Round( _
        inputValue, 2)

End Function


Private Function AmountKey2( _
    ByVal inputValue As Double) As String

    AmountKey2 = Format$( _
        Round2(Abs(inputValue)), _
        "0.00")

End Function


Private Function AddText( _
    ByVal existingText As String, _
    ByVal newText As String) As String

    If Len(Trim$(newText)) = 0 Then

        AddText = existingText

    ElseIf Len(Trim$(existingText)) = 0 Then

        AddText = newText

    ElseIf InStr( _
        1, existingText, _
        newText, vbTextCompare) > 0 Then

        AddText = existingText

    Else

        AddText = _
            existingText & "; " & newText

    End If

End Function


'===========================================================
' KEYED MATCHING PASSES  (helpers in modRecoMatchKeys)
'
' All three rules pair one Missing-in-GSTR-2B (Books) row with
' one Missing-in-Books (GSTR-2B) row, one-to-one, best pair first.
' Both rows must have the same document type.
'
' DOC_RELAXED         Pass 1B2
'   Supplier GSTIN is equal AND relaxed document keys are equal
'   (financial-year segment and leading zeros ignored).
'   An amount difference is reported, not blocking.
'
' NOGSTIN_VENDOR_DOC  Pass 1B3
'   One side has the vendor name but no GSTIN. The GSTIN is taken
'   from the vendor master (same vendor on matched rows, only if
'   it maps to ONE GSTIN). Then GSTIN + relaxed document key must
'   agree and tax must be within Rs 1.00.
'
' VENDOR_DOC          Pass 1B4
'   GSTINs differ (or are blank): relaxed document key equal,
'   same PAN or vendor similarity >= VENDOR_SIMILARITY_MIN, tax
'   within Rs 1.00, document dates within DATE_WINDOW_DAYS.
'===========================================================
Private Function VendorOrPanAgree( _
    ByVal gstinA As String, _
    ByVal gstinB As String, _
    ByVal vendorA As String, _
    ByVal vendorB As String) As Boolean

    Dim keyA As String
    Dim keyB As String
    Dim shortKey As String
    Dim longKey As String

    If MK_SamePAN(gstinA, gstinB) Then
        VendorOrPanAgree = True
        Exit Function
    End If

    If MK_VendorsAgree( _
        vendorA, vendorB, _
        VENDOR_SIMILARITY_MIN) Then

        VendorOrPanAgree = True
        Exit Function
    End If

    keyA = MK_VendorCanon(vendorA)
    keyB = MK_VendorCanon(vendorB)

    If Len(keyA) <= Len(keyB) Then
        shortKey = keyA
        longKey = keyB
    Else
        shortKey = keyB
        longKey = keyA
    End If

    'Accept branch/location suffixes only for substantial names.
    If Len(shortKey) >= 15 Then
        VendorOrPanAgree = _
            Left$(longKey, Len(shortKey)) = shortKey
    End If

End Function


Private Function FallbackEntityAgrees( _
    ByVal gstinA As String, _
    ByVal gstinB As String, _
    ByVal vendorA As String, _
    ByVal vendorB As String) As Boolean

    If Not REQUIRE_ENTITY_FOR_STATE_FALLBACK Then
        FallbackEntityAgrees = True
        Exit Function
    End If

    FallbackEntityAgrees = VendorOrPanAgree( _
        gstinA, gstinB, vendorA, vendorB)

End Function


Private Function KeyedGSTIN( _
    ByRef dataValues As Variant, _
    ByVal rowIndex As Long, _
    ByVal statusText As String, _
    ByVal master As Object, _
    ByRef inferred As Boolean) As String

    Dim g As String

    inferred = False

    g = SupplierGSTINFromRow(dataValues, rowIndex, statusText)

    If Not MK_IsValidGSTIN(g) Then

        g = vbNullString

        If Not master Is Nothing Then

            g = MK_ResolveGSTIN( _
                master, _
                VendorFromRow(dataValues, rowIndex, statusText))

            inferred = (Len(g) > 0)

        End If

    End If

    KeyedGSTIN = g

End Function


Private Function DateFromRow( _
    ByRef dataValues As Variant, _
    ByVal rowIndex As Long, _
    ByVal statusText As String) As Double

    Dim result As Double

    If NormalizeText(statusText) = "MISSING IN BOOKS" Then

        result = SafeNumber(dataValues(rowIndex, COL_DATE_GSTN))
        If result = 0 Then
            result = SafeNumber(dataValues(rowIndex, COL_DATE_BOA))
        End If

    Else

        result = SafeNumber(dataValues(rowIndex, COL_DATE_BOA))
        If result = 0 Then
            result = SafeNumber(dataValues(rowIndex, COL_DATE_GSTN))
        End If

    End If

    DateFromRow = result

End Function


Private Function KeyedPairValid( _
    ByVal ruleName As String, _
    ByRef dataValues As Variant, _
    ByVal booksRow As Long, _
    ByVal gstnRow As Long, _
    ByVal colTreatment As Long, _
    ByVal master As Object, _
    ByRef score As Double) As Boolean

    Dim taxDiff As Double
    Dim invDiff As Double
    Dim gstinBooks As String
    Dim gstinGstn As String
    Dim inferredBooks As Boolean
    Dim inferredGstn As Boolean
    Dim dateBooks As Double
    Dim dateGstn As Double

    score = 0#

    If StrComp( _
        ResolveDocType(dataValues, booksRow, COL_DOC_TYPE, colTreatment), _
        ResolveDocType(dataValues, gstnRow, COL_DOC_TYPE, colTreatment), _
        vbTextCompare) <> 0 Then Exit Function

    taxDiff = Round2(Abs( _
        Abs(SafeNumber(dataValues(booksRow, COL_TOTAL_TAX))) - _
        Abs(SafeNumber(dataValues(gstnRow, COL_TOTAL_TAX)))))

    invDiff = Round2(Abs( _
        Abs(InvoiceValueFromRow( _
            dataValues, booksRow, "MISSING IN GSTR-2B")) - _
        Abs(InvoiceValueFromRow( _
            dataValues, gstnRow, "MISSING IN BOOKS"))))

    Select Case ruleName

        Case "DOC_RELAXED"

            'GSTIN and relaxed document key agree through the bucket.

        Case "NOGSTIN_VENDOR_DOC"

            gstinBooks = KeyedGSTIN( _
                dataValues, booksRow, "MISSING IN GSTR-2B", _
                master, inferredBooks)

            gstinGstn = KeyedGSTIN( _
                dataValues, gstnRow, "MISSING IN BOOKS", _
                master, inferredGstn)

            If Not (inferredBooks Or inferredGstn) Then Exit Function
            If taxDiff > AMOUNT_TOLERANCE Then Exit Function

        Case "VENDOR_DOC"

            gstinBooks = SupplierGSTINFromRow( _
                dataValues, booksRow, "MISSING IN GSTR-2B")

            gstinGstn = SupplierGSTINFromRow( _
                dataValues, gstnRow, "MISSING IN BOOKS")

            If Not VendorOrPanAgree( _
                gstinBooks, _
                gstinGstn, _
                VendorFromRow(dataValues, booksRow, "MISSING IN GSTR-2B"), _
                VendorFromRow(dataValues, gstnRow, "MISSING IN BOOKS")) Then
                Exit Function
            End If

            If taxDiff > AMOUNT_TOLERANCE Then Exit Function

            dateBooks = DateFromRow( _
                dataValues, booksRow, "MISSING IN GSTR-2B")
            dateGstn = DateFromRow( _
                dataValues, gstnRow, "MISSING IN BOOKS")

            'Short document numbers require an exact document date
            'and invoice value within tolerance.
            If Len(MK_DocKey( _
                DocNoFromRow(dataValues, booksRow, _
                "MISSING IN GSTR-2B"))) < 3 Then

                If dateBooks <= 0 Or dateGstn <= 0 Then
                    Exit Function
                End If

                If CLng(dateBooks) <> CLng(dateGstn) Then
                    Exit Function
                End If

                If invDiff > INVOICE_VALUE_TOLERANCE Then
                    Exit Function
                End If

            End If

            If dateBooks > 0 And dateGstn > 0 Then
                If Abs(dateBooks - dateGstn) > DATE_WINDOW_DAYS Then
                    Exit Function
                End If
            End If

        Case Else

            Exit Function

    End Select

    score = taxDiff + invDiff / 1000#
    KeyedPairValid = True

End Function


Private Function KeyedPairBasis( _
    ByVal ruleName As String, _
    ByRef dataValues As Variant, _
    ByVal booksRow As Long, _
    ByVal gstnRow As Long, _
    ByVal master As Object) As String

    Dim t As String
    Dim gstinBooks As String
    Dim gstinGstn As String
    Dim inferredBooks As Boolean
    Dim inferredGstn As Boolean
    Dim vendorBooks As String
    Dim vendorGstn As String
    Dim taxDiff As Double
    Dim invDiff As Double

    gstinBooks = KeyedGSTIN( _
        dataValues, booksRow, "MISSING IN GSTR-2B", master, inferredBooks)
    gstinGstn = KeyedGSTIN( _
        dataValues, gstnRow, "MISSING IN BOOKS", master, inferredGstn)

    vendorBooks = VendorFromRow(dataValues, booksRow, "MISSING IN GSTR-2B")
    vendorGstn = VendorFromRow(dataValues, gstnRow, "MISSING IN BOOKS")

    taxDiff = Round2(Abs( _
        Abs(SafeNumber(dataValues(booksRow, COL_TOTAL_TAX))) - _
        Abs(SafeNumber(dataValues(gstnRow, COL_TOTAL_TAX)))))

    invDiff = Round2(Abs( _
        Abs(InvoiceValueFromRow( _
            dataValues, booksRow, "MISSING IN GSTR-2B")) - _
        Abs(InvoiceValueFromRow( _
            dataValues, gstnRow, "MISSING IN BOOKS"))))

    Select Case ruleName

        Case "DOC_RELAXED"
            t = "Match key = Supplier GSTIN " & gstinBooks & _
                " + relaxed document no (financial-year segment " & _
                "and leading zeros ignored)"

        Case "NOGSTIN_VENDOR_DOC"
            t = "Match key = GSTIN inferred from vendor name + " & _
                "relaxed document no; BOA GSTIN used = " & gstinBooks & _
                IIf(inferredBooks, " (inferred)", "") & _
                "; GSTR-2B GSTIN used = " & gstinGstn & _
                IIf(inferredGstn, " (inferred)", "")

        Case Else
            t = "Match key = relaxed document no + " & _
                "(same PAN or vendor similarity >= " & _
                Format$(VENDOR_SIMILARITY_MIN, "0.00") & _
                "); BOA GSTIN = " & gstinBooks & _
                "; GSTR-2B GSTIN = " & gstinGstn

    End Select

    t = t & "; BOA vendor = '" & vendorBooks & _
        "'; GSTR-2B vendor = '" & vendorGstn & _
        "'; BOA document = '" & _
        DocNoFromRow(dataValues, booksRow, "MISSING IN GSTR-2B") & _
        "'; GSTR-2B document = '" & _
        DocNoFromRow(dataValues, gstnRow, "MISSING IN BOOKS") & _
        "'; vendor similarity = " & _
        Format$(MK_VendorSimilarity(vendorBooks, vendorGstn), "0.00") & _
        "; Tax diff = " & Format$(taxDiff, "0.00") & _
        "; Invoice Value diff = " & Format$(invDiff, "0.00") & "."

    KeyedPairBasis = t

End Function


Private Sub RunKeyedMissingMatch( _
    ByVal ws As Worksheet, _
    ByRef dataValues As Variant, _
    ByVal ruleName As String, _
    ByRef matchedRowCount As Long)

    Dim master As Object
    Dim booksBuckets As Object
    Dim gstnBuckets As Object
    Dim booksRows As Collection
    Dim gstnRows As Collection
    Dim key As Variant

    Dim i As Long
    Dim bIdx As Long
    Dim gIdx As Long
    Dim bestB As Long
    Dim bestG As Long
    Dim booksRow As Long
    Dim gstnRow As Long

    Dim usedB() As Boolean
    Dim usedG() As Boolean

    Dim bestScore As Double
    Dim candScore As Double
    Dim taxDiff As Double
    Dim invDiff As Double

    Dim colTreatment As Long
    Dim sourceText As String
    Dim statusText As String
    Dim rcmText As String
    Dim bucketKey As String
    Dim docKey As String
    Dim gstinText As String
    Dim inferred As Boolean

    Dim passName As String
    Dim actionText As String
    Dim newStatus As String
    Dim reasonText As String

    Select Case ruleName

        Case "DOC_RELAXED"
            passName = "Pass 1B2 - Relaxed Doc No"
            actionText = "relaxed document-number match on the same GSTIN"

        Case "NOGSTIN_VENDOR_DOC"
            passName = "Pass 1B3 - GSTIN From Vendor"
            actionText = "match on GSTIN inferred from vendor name"

        Case "VENDOR_DOC"
            passName = "Pass 1B4 - Vendor + Document"
            actionText = "vendor/PAN and document-number match"

        Case Else
            Exit Sub

    End Select

    colTreatment = FindHeaderColumnLocal(ws, "BOA Register Treatment")
    If colTreatment > COL_TOTAL_TAX Then colTreatment = 0

    If ruleName = "NOGSTIN_VENDOR_DOC" Then
        Set master = MK_BuildVendorMaster(ws)
    End If

    Set booksBuckets = CreateObject("Scripting.Dictionary")
    Set gstnBuckets = CreateObject("Scripting.Dictionary")

    booksBuckets.CompareMode = vbTextCompare
    gstnBuckets.CompareMode = vbTextCompare

    '-------------------------------------------------------
    ' Build buckets from residual missing rows
    '-------------------------------------------------------
    For i = 1 To UBound(dataValues, 1)

        sourceText = NormalizeText(dataValues(i, COL_SOURCE))
        statusText = NormalizeText(dataValues(i, COL_STATUS))
        rcmText = SafeText(dataValues(i, COL_RCM))

        If IsEligibleMissingRow(sourceText, statusText, rcmText) Then

            docKey = MK_DocKey(DocNoFromRow(dataValues, i, statusText))

            bucketKey = vbNullString

            If Len(docKey) > 0 Then

                If ruleName = "VENDOR_DOC" Then

                    'Allow two-character invoice numbers.
                    'Additional date, vendor, document-type and amount
                    'checks are performed in KeyedPairValid.
                    If Len(docKey) >= 2 Then bucketKey = docKey

                Else

                    gstinText = KeyedGSTIN( _
                        dataValues, i, statusText, master, inferred)

                    If Len(gstinText) > 0 Then
                        bucketKey = gstinText & "|" & docKey
                    End If

                End If

            End If

            If Len(bucketKey) > 0 Then

                If statusText = "MISSING IN GSTR-2B" Then
                    AddRowToBucket booksBuckets, bucketKey, i
                Else
                    AddRowToBucket gstnBuckets, bucketKey, i
                End If

            End If

        End If

    Next i

    '-------------------------------------------------------
    ' Pair inside each bucket, best (lowest score) pair first
    '-------------------------------------------------------
    For Each key In booksBuckets.keys

        bucketKey = CStr(key)

        If gstnBuckets.Exists(bucketKey) Then

            Set booksRows = booksBuckets(bucketKey)
            Set gstnRows = gstnBuckets(bucketKey)

            ReDim usedB(1 To booksRows.Count)
            ReDim usedG(1 To gstnRows.Count)

            Do

                bestB = 0
                bestG = 0
                bestScore = 1E+100

                For bIdx = 1 To booksRows.Count

                    If Not usedB(bIdx) Then

                        For gIdx = 1 To gstnRows.Count

                            If Not usedG(gIdx) Then

                                If KeyedPairValid( _
                                    ruleName, _
                                    dataValues, _
                                    CLng(booksRows.item(bIdx)), _
                                    CLng(gstnRows.item(gIdx)), _
                                    colTreatment, _
                                    master, _
                                    candScore) Then

                                    If candScore < bestScore Then
                                        bestScore = candScore
                                        bestB = bIdx
                                        bestG = gIdx
                                    End If

                                End If

                            End If

                        Next gIdx

                    End If

                Next bIdx

                If bestB = 0 Then Exit Do

                usedB(bestB) = True
                usedG(bestG) = True

                booksRow = CLng(booksRows.item(bestB))
                gstnRow = CLng(gstnRows.item(bestG))

                taxDiff = Round2(Abs( _
                    Abs(SafeNumber(dataValues(booksRow, COL_TOTAL_TAX))) - _
                    Abs(SafeNumber(dataValues(gstnRow, COL_TOTAL_TAX)))))

                invDiff = Round2(Abs( _
                    Abs(InvoiceValueFromRow( _
                        dataValues, booksRow, "MISSING IN GSTR-2B")) - _
                    Abs(InvoiceValueFromRow( _
                        dataValues, gstnRow, "MISSING IN BOOKS"))))

                If ruleName = "VENDOR_DOC" Then

                    newStatus = SafeText( _
                        ThisWorkbook.Worksheets("Control").Range("H67").value)

                    If Len(newStatus) = 0 Then
                        newStatus = "MATCHED - GSTIN DIFFERENT"
                    End If

                ElseIf taxDiff <= AMOUNT_TOLERANCE And _
                       invDiff <= INVOICE_VALUE_TOLERANCE Then

                    newStatus = STATUS_INVOICE_MATCH

                Else

                    newStatus = STATUS_INVOICE_MATCH_DIFF

                End If

                reasonText = KeyedPairBasis( _
                    ruleName, dataValues, booksRow, gstnRow, master)

                ApplyAdditionalMissingMatch _
                    ws, _
                    dataValues, _
                    booksRow, _
                    gstnRow, _
                    passName, _
                    newStatus, _
                    actionText, _
                    reasonText

                matchedRowCount = matchedRowCount + 2

            Loop

        End If

    Next key

End Sub

'===========================================================
' GSTR-2A: scope of rows and move of their result
'===========================================================
'Rows MISSING IN GSTR-2B that were run against 2A:
'  - resolved in 2A  -> status set to FOUND IN GSTR-2A in memory
'                       (left out of all passes), counted in the result;
'  - still open in 2A -> remembered in scope2A with their original
'                       status / action / basis / notes.
Private Function Prepare2AScope( _
    ByVal ws As Worksheet, _
    ByRef dataValues As Variant, _
    ByVal lastRow As Long, _
    ByVal scope2A As Object) As Long

    Dim colRun As Long
    Dim colStatus2A As Long
    Dim runData As Variant
    Dim statusData As Variant
    Dim i As Long
    Dim rowCount As Long
    Dim statusText As String
    Dim status2A As String

    colRun = FindHeaderColumnLocal(ws, "GSTR-2A Run Status")
    colStatus2A = FindHeaderColumnLocal(ws, "GSTR-2A Status")

    'No 2A columns on the sheet: behave exactly as before.
    If colRun = 0 Or colStatus2A = 0 Then Exit Function

    rowCount = lastRow - 1

    If rowCount < 1 Then Exit Function

    runData = ZeroNetColumn2D(ws, colRun, lastRow)
    statusData = ZeroNetColumn2D(ws, colStatus2A, lastRow)

    For i = 1 To rowCount

        statusText = UCase$(SafeText(dataValues(i, COL_STATUS)))

        If statusText = "MISSING IN GSTR-2B" Then

            If UCase$(SafeText(runData(i, 1))) = "PROCESSED" Then

                status2A = UCase$(SafeText(statusData(i, 1)))

                If Is2AStatusOpen(status2A) Then

                    scope2A.Add i, Array( _
                        dataValues(i, COL_STATUS), _
                        dataValues(i, COL_ACTION), _
                        dataValues(i, COL_BASIS), _
                        dataValues(i, COL_NOTES))

                Else

                    dataValues(i, COL_STATUS) = STATUS_FOUND_IN_2A
                    Prepare2AScope = Prepare2AScope + 1

                End If

            End If

        End If

    Next i

End Function

'A 2A status that still needs work. Anything else (CLEAN MATCH, ACCEPT...,
'MATCHED..., BANK, NIL TAX, RCM, PREVIOUS YEAR INVOICE ...) is resolved.
Private Function Is2AStatusOpen( _
    ByVal status2A As String) As Boolean

    Is2AStatusOpen = (Len(status2A) = 0) Or _
        (Left$(status2A, 10) = "MISSING IN") Or _
        (Left$(status2A, 6) = "REVIEW") Or _
        (Left$(status2A, 9) = "HIGH-RISK") Or _
        (Left$(status2A, 10) = "DATA ERROR") Or _
        (Left$(status2A, 9) = "DUPLICATE")

End Function

'Copies the result written by the passes into the GSTR-2A columns and
'restores the main-block cells, so Corrected Status stays the 2B status.
Private Function Move2AOutcomes( _
    ByVal ws As Worksheet, _
    ByRef dataValues As Variant, _
    ByVal scope2A As Object) As Long

    Dim colStatus2A As Long
    Dim colAction2A As Long
    Dim colBasis2A As Long

    Dim key As Variant
    Dim snap As Variant
    Dim i As Long
    Dim sheetRow As Long
    Dim newStatus As String

    colStatus2A = FindHeaderColumnLocal(ws, "GSTR-2A Status")
    colAction2A = FindHeaderColumnLocal(ws, "GSTR-2A Recommended Action")
    colBasis2A = FindHeaderColumnLocal(ws, "GSTR-2A Basis / Remarks")

    If colStatus2A = 0 Then Exit Function

    For Each key In scope2A.keys

        i = CLng(key)
        sheetRow = i + 1
        snap = scope2A(key)

        newStatus = SafeText(ws.Cells(sheetRow, COL_STATUS).Value2)

        'Only rows that a pass actually changed in this run.
        If StrComp(newStatus, SafeText(snap(0)), vbBinaryCompare) <> 0 Then

            ws.Cells(sheetRow, colStatus2A).Value2 = newStatus

            If colAction2A > 0 Then
                ws.Cells(sheetRow, colAction2A).Value2 = _
                    SafeText(ws.Cells(sheetRow, COL_ACTION).Value2)
            End If

            If colBasis2A > 0 Then
                ws.Cells(sheetRow, colBasis2A).Value2 = _
                    SafeText(ws.Cells(sheetRow, COL_BASIS).Value2)
            End If

            AddLogEntry _
                "GSTR-2A status update", _
                sheetRow, _
                SupplierGSTINFromRow(dataValues, i, "MISSING IN GSTR-2B"), _
                DocNoFromRow(dataValues, i, "MISSING IN GSTR-2B"), _
                SafeText(snap(0)), _
                newStatus, _
                "Result written to GSTR-2A Status; Corrected Status unchanged."

            'Restore the main (GSTR-2B) block.
            ws.Cells(sheetRow, COL_STATUS).Value2 = snap(0)
            ws.Cells(sheetRow, COL_ACTION).Value2 = snap(1)
            ws.Cells(sheetRow, COL_BASIS).Value2 = snap(2)
            ws.Cells(sheetRow, COL_NOTES).Value2 = snap(3)

            Move2AOutcomes = Move2AOutcomes + 1

        End If

    Next key

End Function

'Always returns a 2-D array, also when the sheet has a single data row.
Private Function ZeroNetColumn2D( _
    ByVal ws As Worksheet, _
    ByVal columnNumber As Long, _
    ByVal lastRow As Long) As Variant

    Dim v As Variant
    Dim a() As Variant

    ReDim a(1 To 1, 1 To 1)

    If lastRow < 2 Then
        ZeroNetColumn2D = a
        Exit Function
    End If

    v = ws.Range(ws.Cells(2, columnNumber), _
                 ws.Cells(lastRow, columnNumber)).Value2

    If lastRow = 2 Then
        a(1, 1) = v
        ZeroNetColumn2D = a
    Else
        ZeroNetColumn2D = v
    End If

End Function
