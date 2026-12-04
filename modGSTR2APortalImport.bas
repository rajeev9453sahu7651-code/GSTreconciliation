Attribute VB_Name = "modGSTR2APortalImport"
Option Explicit

'==========================================================
' GSTR-2A PORTAL IMPORT
' Reads state-wise GSTR-2A Reconciliation Summary files
' (sheets "invoice" and "note") and builds one combined,
' normalized sheet called "GSTR2A Dump".
'==========================================================

Private Const G2A_OUTPUT_SHEET As String = "GSTR2A Dump"
Private Const G2A_STAGE_SHEET As String = "~GSTR2A_Stage"

Private Const G2A_OUTPUT_COLUMNS As Long = 39
Private Const G2A_LAST_COL_LETTER As String = "AM"
Private Const G2A_COPY_CHUNK As Long = 10000

'Output column numbers used for control checks
Private Const G2A_COL_RAW_TAXABLE As Long = 19
Private Const G2A_COL_SIGNED_TAXABLE As Long = 25

'Run-level control totals (reset at the start of every run)
Private g2aRegularRows As Long
Private g2aNoteRows As Long
Private g2aUnclassifiedNotes As Long
Private g2aRawTaxable As Double
Private g2aSignedTaxable As Double
Private g2aSignedIGST As Double
Private g2aSignedCGST As Double
Private g2aSignedSGST As Double
Private g2aSignedCESS As Double
Private g2aFileLog As String

'==========================================================
' MAIN PROCEDURE
'==========================================================
Public Sub Import_GSTR2A_Portal_Files()

    Dim wbTarget As Workbook
    Dim wbSource As Workbook

    Dim wsStage As Worksheet
    Dim wsOutput As Worksheet

    Dim selectedFiles As Object
    Dim filePath As Variant
    Dim detectedSheets As Collection
    Dim sheetInfo As Variant

    Dim recipientGSTIN As String
    Dim financialYear As String
    Dim stateCode As String
    Dim stateName As String
    Dim batchID As String
    Dim fileName As String

    Dim invoiceSheetCount As Long
    Dim importedRows As Long
    Dim addedRows As Long
    Dim nextOutputRow As Long
    Dim importedFileCount As Long
    Dim regularBefore As Long
    Dim noteBefore As Long

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim oldStatusBar As Variant

    Dim settingsStored As Boolean
    Dim completedSuccessfully As Boolean
    Dim errorMessage As String
    Dim summaryText As String

    On Error GoTo ImportError

    Set wbTarget = ThisWorkbook

    '------------------------------------------------------
    ' Select one or more state-wise portal files
    '------------------------------------------------------
    Set selectedFiles = Application.FileDialog(3)

    With selectedFiles

        .Title = "Select State-wise GSTR-2A Portal Files"
        .AllowMultiSelect = True
        .Filters.Clear

        .Filters.Add _
            "Excel Workbooks", _
            "*.xlsx;*.xlsm;*.xlsb;*.xls"

        If .Show <> -1 Then Exit Sub

        If .SelectedItems.Count = 0 Then Exit Sub

    End With

    '------------------------------------------------------
    ' Store Excel settings
    '------------------------------------------------------
    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts
    oldStatusBar = Application.StatusBar

    settingsStored = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    G2A_ResetControlTotals

    batchID = "G2A_" & Format$(Now, "yyyymmdd_hhnnss")

    '------------------------------------------------------
    ' Create temporary staging sheet
    '------------------------------------------------------
    G2A_DeleteSheetIfExists wbTarget, G2A_STAGE_SHEET

    Set wsStage = wbTarget.Worksheets.Add( _
        After:=wbTarget.Worksheets(wbTarget.Worksheets.Count))

    wsStage.name = G2A_STAGE_SHEET

    G2A_ApplyColumnFormats wsStage
    G2A_WriteHeaders wsStage

    nextOutputRow = 2

    '------------------------------------------------------
    ' Process each selected portal workbook
    '------------------------------------------------------
    For Each filePath In selectedFiles.SelectedItems

        fileName = G2A_FileNameOnly(CStr(filePath))

        Application.StatusBar = "Reading GSTR-2A file: " & fileName

        If StrComp(CStr(filePath), wbTarget.FullName, vbTextCompare) = 0 Then

            Err.Raise vbObjectError + 13001, _
                "Import_GSTR2A_Portal_Files", _
                "The reconciliation workbook itself cannot " & _
                "be selected as a GSTR-2A source file."

        End If

        Set wbSource = Workbooks.Open( _
            fileName:=CStr(filePath), _
            UpdateLinks:=0, _
            ReadOnly:=True, _
            AddToMru:=False)

        Set detectedSheets = G2A_DetectPortalSheets(wbSource)

        invoiceSheetCount = 0

        For Each sheetInfo In detectedSheets

            If UCase$(CStr(sheetInfo(2))) = "INVOICE" Then
                invoiceSheetCount = invoiceSheetCount + 1
            End If

        Next sheetInfo

        If invoiceSheetCount = 0 Then

            Err.Raise vbObjectError + 13002, _
                "Import_GSTR2A_Portal_Files", _
                "No regular invoice sheet was detected in:" & _
                vbCrLf & CStr(filePath)

        End If

        'Recipient GSTIN and F.Y. are read from the title rows.
        recipientGSTIN = ""
        financialYear = ""

        G2A_ReadTitleInfo wbSource, detectedSheets, _
            recipientGSTIN, financialYear

        If Len(recipientGSTIN) <> 15 Then

            Err.Raise vbObjectError + 13003, _
                "Import_GSTR2A_Portal_Files", _
                "The recipient GSTIN could not be identified " & _
                "from the title rows in:" & vbCrLf & CStr(filePath)

        End If

        stateCode = Left$(recipientGSTIN, 2)
        stateName = G2A_StateName(stateCode)

        If Len(stateName) = 0 Then
            stateName = "Unknown State"
        End If

        regularBefore = g2aRegularRows
        noteBefore = g2aNoteRows

        '--------------------------------------------------
        ' Import each detected invoice/note sheet
        '--------------------------------------------------
        For Each sheetInfo In detectedSheets

            addedRows = G2A_AppendPortalSheet( _
                sourceWorkbook:=wbSource, _
                sourceSheetName:=CStr(sheetInfo(0)), _
                headerRow:=CLng(sheetInfo(1)), _
                sheetType:=CStr(sheetInfo(2)), _
                recipientGSTIN:=recipientGSTIN, _
                financialYear:=financialYear, _
                stateCode:=stateCode, _
                stateName:=stateName, _
                sourceFileName:=fileName, _
                batchID:=batchID, _
                wsStage:=wsStage, _
                nextOutputRow:=nextOutputRow)

            importedRows = importedRows + addedRows

        Next sheetInfo

        g2aFileLog = g2aFileLog & fileName & "  [" & recipientGSTIN & _
            ", " & stateName & "]  Invoices: " & _
            Format$(g2aRegularRows - regularBefore, "#,##0") & _
            "  Notes: " & _
            Format$(g2aNoteRows - noteBefore, "#,##0") & vbCrLf

        importedFileCount = importedFileCount + 1

        wbSource.Close SaveChanges:=False
        Set wbSource = Nothing

    Next filePath

    If importedRows = 0 Then

        Err.Raise vbObjectError + 13004, _
            "Import_GSTR2A_Portal_Files", _
            "No GSTR-2A transaction rows were imported."

    End If

    '------------------------------------------------------
    ' Validate the staging sheet against control totals
    '------------------------------------------------------
    G2A_ValidateStage wsStage, nextOutputRow - 1

    '------------------------------------------------------
    ' Replace permanent output only after full validation
    '------------------------------------------------------
    Application.StatusBar = "Creating combined GSTR-2A Dump..."

    Set wsOutput = G2A_TrySheet(wbTarget, G2A_OUTPUT_SHEET)

    If wsOutput Is Nothing Then

        Set wsOutput = wbTarget.Worksheets.Add( _
            After:=wbTarget.Worksheets(wbTarget.Worksheets.Count))

        wsOutput.name = G2A_OUTPUT_SHEET

    End If

    G2A_CopyStageToOutput wsStage, wsOutput, nextOutputRow - 1

    G2A_FormatOutput wsOutput, nextOutputRow - 1

    '------------------------------------------------------
    ' Delete staging sheet
    '------------------------------------------------------
    wsOutput.Activate

    wsStage.Delete
    Set wsStage = Nothing

    completedSuccessfully = True

SafeExit:

    On Error Resume Next

    If Not wbSource Is Nothing Then
        wbSource.Close SaveChanges:=False
    End If

    If Not wsStage Is Nothing Then
        wsStage.Delete
    End If

    If settingsStored Then

        Application.Calculation = oldCalculation
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEnableEvents
        Application.DisplayAlerts = oldDisplayAlerts
        Application.StatusBar = oldStatusBar

    End If

    Application.CutCopyMode = False

    On Error GoTo 0

    If completedSuccessfully Then

        summaryText = _
            "GSTR-2A portal data imported successfully." & _
            vbCrLf & vbCrLf & _
            g2aFileLog & vbCrLf & _
            "Files imported: " & Format$(importedFileCount, "#,##0") & vbCrLf & _
            "Rows imported: " & Format$(importedRows, "#,##0") & _
            "  (Invoices " & Format$(g2aRegularRows, "#,##0") & _
            ", Notes " & Format$(g2aNoteRows, "#,##0") & ")" & vbCrLf & vbCrLf & _
            "Control totals (notes netted):" & vbCrLf & _
            "Taxable: " & Format$(g2aSignedTaxable, "#,##0.00") & vbCrLf & _
            "IGST: " & Format$(g2aSignedIGST, "#,##0.00") & vbCrLf & _
            "CGST: " & Format$(g2aSignedCGST, "#,##0.00") & vbCrLf & _
            "SGST: " & Format$(g2aSignedSGST, "#,##0.00") & vbCrLf & _
            "CESS: " & Format$(g2aSignedCESS, "#,##0.00") & vbCrLf & vbCrLf & _
            "Output sheet: " & G2A_OUTPUT_SHEET & vbCrLf & _
            "Batch ID: " & batchID

        If g2aUnclassifiedNotes > 0 Then

            summaryText = summaryText & vbCrLf & vbCrLf & _
                "WARNING: " & Format$(g2aUnclassifiedNotes, "#,##0") & _
                " note row(s) have an unrecognised Note Type and " & _
                "were left unsigned. Filter 'Unclassified Note' in " & _
                "column F."

        End If

        MsgBox summaryText, vbInformation, "GSTR-2A Import Complete"

    ElseIf Len(errorMessage) > 0 Then

        MsgBox _
            "The GSTR-2A import could not be completed." & _
            vbCrLf & vbCrLf & errorMessage & vbCrLf & vbCrLf & _
            "The existing GSTR2A Dump was not replaced.", _
            vbCritical, _
            "GSTR-2A Import Error"

    End If

    Exit Sub

ImportError:

    errorMessage = Err.Description
    Resume SafeExit

End Sub

'==========================================================
' DETECT INVOICE AND NOTE SHEETS
'==========================================================
Private Function G2A_DetectPortalSheets( _
    ByVal wb As Workbook) As Collection

    Dim result As New Collection
    Dim ws As Worksheet
    Dim headerMap As Object

    Dim lastRowToCheck As Long
    Dim headerRow As Long
    Dim detectedType As String

    For Each ws In wb.Worksheets

        lastRowToCheck = Application.Min(10, G2A_LastUsedRow(ws))

        For headerRow = 1 To lastRowToCheck

            Set headerMap = G2A_CreateHeaderMap(ws, headerRow)

            detectedType = G2A_IdentifyHeaderType(headerMap)

            If Len(detectedType) > 0 Then

                result.Add Array(ws.name, headerRow, detectedType)

                Exit For

            End If

        Next headerRow

    Next ws

    Set G2A_DetectPortalSheets = result

End Function

Private Function G2A_IdentifyHeaderType( _
    ByVal headerMap As Object) As String

    'Check note first because note sheets also carry
    'Invoice No and Invoice Date reference columns.
    If G2A_MapHas(headerMap, "Supplier Name") And _
       G2A_MapHas(headerMap, "GSTIN") And _
       G2A_MapHas(headerMap, "Note No") And _
       G2A_MapHas(headerMap, "Note Date") And _
       G2A_MapHas(headerMap, "Note Type") And _
       G2A_MapHas(headerMap, "Note Value") And _
       G2A_MapHas(headerMap, "Taxable Value") Then

        G2A_IdentifyHeaderType = "NOTE"
        Exit Function

    End If

    If G2A_MapHas(headerMap, "Supplier Name") And _
       G2A_MapHas(headerMap, "GSTIN") And _
       G2A_MapHas(headerMap, "Invoice No") And _
       G2A_MapHas(headerMap, "Invoice Date") And _
       G2A_MapHas(headerMap, "Invoice Value") And _
       G2A_MapHas(headerMap, "Taxable Value") Then

        G2A_IdentifyHeaderType = "INVOICE"

    End If

End Function

'==========================================================
' IMPORT ONE PORTAL SHEET
'==========================================================
Private Function G2A_AppendPortalSheet( _
    ByVal sourceWorkbook As Workbook, _
    ByVal sourceSheetName As String, _
    ByVal headerRow As Long, _
    ByVal sheetType As String, _
    ByVal recipientGSTIN As String, _
    ByVal financialYear As String, _
    ByVal stateCode As String, _
    ByVal stateName As String, _
    ByVal sourceFileName As String, _
    ByVal batchID As String, _
    ByVal wsStage As Worksheet, _
    ByRef nextOutputRow As Long) As Long

    Dim ws As Worksheet
    Dim headerMap As Object

    Dim sourceData As Variant
    Dim outputData() As Variant
    Dim finalData() As Variant

    Dim lastRow As Long
    Dim lastColumn As Long
    Dim sourceRowCount As Long
    Dim outputCount As Long

    Dim dataRow As Long
    Dim outputRow As Long
    Dim outputColumn As Long

    Dim colSupplierName As Long
    Dim colSupplierGSTIN As Long
    Dim colSupplierState As Long
    Dim colGetPeriod As Long
    Dim colReconcilePeriod As Long
    Dim colDocumentNo As Long
    Dim colDocumentDate As Long
    Dim colNoteType As Long
    Dim colReferenceInvoiceNo As Long
    Dim colReferenceInvoiceDate As Long
    Dim colPOS As Long
    Dim colPortalValue As Long
    Dim colTaxable As Long
    Dim colIGST As Long
    Dim colCGST As Long
    Dim colSGST As Long
    Dim colCESS As Long
    Dim col3BStatus As Long
    Dim colR1Date As Long
    Dim colRCM As Long
    Dim colRemark As Long
    Dim colCancelDate As Long

    Dim documentCategory As String
    Dim invoiceType As String
    Dim supplierName As String
    Dim supplierGSTIN As String
    Dim documentNo As String
    Dim getPeriodText As String

    Dim portalValue As Double
    Dim taxableValue As Double
    Dim igstValue As Double
    Dim cgstValue As Double
    Dim sgstValue As Double
    Dim cessValue As Double

    Dim signMultiplier As Double
    Dim signKnown As Boolean
    Dim importedAt As Date

    Set ws = sourceWorkbook.Worksheets(sourceSheetName)

    lastRow = G2A_LastUsedRow(ws)
    lastColumn = G2A_LastUsedColumn(ws)

    If lastRow <= headerRow Then Exit Function

    Set headerMap = G2A_CreateHeaderMap(ws, headerRow)

    '------------------------------------------------------
    ' Common portal columns
    '------------------------------------------------------
    colSupplierName = G2A_RequireColumn( _
        headerMap, Array("Supplier Name"), sourceSheetName)

    colSupplierGSTIN = G2A_RequireColumn( _
        headerMap, Array("GSTIN"), sourceSheetName)

    colTaxable = G2A_RequireColumn( _
        headerMap, Array("Taxable Value"), sourceSheetName)

    colSupplierState = G2A_Column(headerMap, Array("State"))
    colGetPeriod = G2A_Column(headerMap, Array("Get in period"))
    colReconcilePeriod = G2A_Column(headerMap, Array("Reconcile in period"))
    colPOS = G2A_Column(headerMap, Array("POS"))

    colIGST = G2A_Column(headerMap, Array("IGST"))
    colCGST = G2A_Column(headerMap, Array("CGST"))
    colSGST = G2A_Column(headerMap, Array("SGST"))
    colCESS = G2A_Column(headerMap, Array("CESS"))

    col3BStatus = G2A_Column(headerMap, Array("3B Status"))
    colR1Date = G2A_Column(headerMap, Array("R1 Date"))
    colRCM = G2A_Column(headerMap, Array("RC"))
    colRemark = G2A_Column(headerMap, Array("Remark/Matching Criteria"))

    colCancelDate = G2A_Column(headerMap, _
        Array("Effective date of cancellation"))

    '------------------------------------------------------
    ' Sheet-specific columns
    '------------------------------------------------------
    If UCase$(sheetType) = "NOTE" Then

        documentCategory = "NOTE"

        colDocumentNo = G2A_RequireColumn( _
            headerMap, Array("Note No"), sourceSheetName)

        colDocumentDate = G2A_RequireColumn( _
            headerMap, Array("Note Date"), sourceSheetName)

        colNoteType = G2A_RequireColumn( _
            headerMap, Array("Note Type"), sourceSheetName)

        colReferenceInvoiceNo = G2A_Column(headerMap, Array("Invoice No"))
        colReferenceInvoiceDate = G2A_Column(headerMap, Array("Invoice Date"))

        colPortalValue = G2A_RequireColumn( _
            headerMap, Array("Note Value"), sourceSheetName)

    Else

        documentCategory = "REGULAR"

        colDocumentNo = G2A_RequireColumn( _
            headerMap, Array("Invoice No"), sourceSheetName)

        colDocumentDate = G2A_RequireColumn( _
            headerMap, Array("Invoice Date"), sourceSheetName)

        colPortalValue = G2A_RequireColumn( _
            headerMap, Array("Invoice Value"), sourceSheetName)

    End If

    sourceData = ws.Range( _
        ws.Cells(headerRow + 1, 1), _
        ws.Cells(lastRow, lastColumn)).Value2

    sourceRowCount = UBound(sourceData, 1)

    ReDim outputData(1 To sourceRowCount, 1 To G2A_OUTPUT_COLUMNS)

    importedAt = Now

    '------------------------------------------------------
    ' Build normalized output
    '------------------------------------------------------
    For dataRow = 1 To sourceRowCount

        supplierName = G2A_ArrayText(sourceData, dataRow, colSupplierName)

        supplierGSTIN = G2A_NormalizeGSTIN( _
            G2A_ArrayText(sourceData, dataRow, colSupplierGSTIN))

        documentNo = G2A_ArrayText(sourceData, dataRow, colDocumentNo)

        'Skip completely blank trailing rows.
        If Len(supplierName) = 0 And _
           Len(supplierGSTIN) = 0 And _
           Len(documentNo) = 0 Then

            GoTo ContinueRow

        End If

        portalValue = G2A_ArrayNumber(sourceData, dataRow, colPortalValue)
        taxableValue = G2A_ArrayNumber(sourceData, dataRow, colTaxable)
        igstValue = G2A_ArrayNumber(sourceData, dataRow, colIGST)
        cgstValue = G2A_ArrayNumber(sourceData, dataRow, colCGST)
        sgstValue = G2A_ArrayNumber(sourceData, dataRow, colSGST)
        cessValue = G2A_ArrayNumber(sourceData, dataRow, colCESS)

        signKnown = True

        If UCase$(sheetType) = "NOTE" Then

            invoiceType = G2A_NormalizeNoteType( _
                G2A_ArrayText(sourceData, dataRow, colNoteType), _
                signMultiplier, _
                signKnown)

            g2aNoteRows = g2aNoteRows + 1

            If Not signKnown Then
                g2aUnclassifiedNotes = g2aUnclassifiedNotes + 1
            End If

        Else

            invoiceType = "Regular Invoice"
            signMultiplier = 1

            g2aRegularRows = g2aRegularRows + 1

        End If

        outputCount = outputCount + 1

        getPeriodText = G2A_PeriodText( _
            G2A_ArrayText(sourceData, dataRow, colGetPeriod))

        '1-6: Classification
        outputData(outputCount, 1) = stateName
        outputData(outputCount, 2) = stateCode
        outputData(outputCount, 3) = recipientGSTIN
        outputData(outputCount, 4) = financialYear
        outputData(outputCount, 5) = documentCategory
        outputData(outputCount, 6) = invoiceType

        '7-9: Supplier
        outputData(outputCount, 7) = supplierName
        outputData(outputCount, 8) = supplierGSTIN
        outputData(outputCount, 9) = G2A_ArrayText( _
            sourceData, dataRow, colSupplierState)

        '10-12: Periods
        outputData(outputCount, 10) = getPeriodText

        outputData(outputCount, 11) = G2A_PeriodText( _
            G2A_ArrayText(sourceData, dataRow, colReconcilePeriod))

        outputData(outputCount, 12) = G2A_PeriodDate(getPeriodText)

        '13-17: Document
        outputData(outputCount, 13) = documentNo

        outputData(outputCount, 14) = G2A_ArrayDate( _
            sourceData, dataRow, colDocumentDate)

        outputData(outputCount, 15) = G2A_ArrayText( _
            sourceData, dataRow, colReferenceInvoiceNo)

        outputData(outputCount, 16) = G2A_ArrayDate( _
            sourceData, dataRow, colReferenceInvoiceDate)

        outputData(outputCount, 17) = G2A_ArrayText( _
            sourceData, dataRow, colPOS)

        '18-23: Raw portal values
        outputData(outputCount, 18) = portalValue
        outputData(outputCount, 19) = taxableValue
        outputData(outputCount, 20) = igstValue
        outputData(outputCount, 21) = cgstValue
        outputData(outputCount, 22) = sgstValue
        outputData(outputCount, 23) = cessValue

        g2aRawTaxable = g2aRawTaxable + taxableValue

        '24-29: Signed values (credit notes negative)
        If signKnown Then

            outputData(outputCount, 24) = portalValue * signMultiplier
            outputData(outputCount, 25) = taxableValue * signMultiplier
            outputData(outputCount, 26) = igstValue * signMultiplier
            outputData(outputCount, 27) = cgstValue * signMultiplier
            outputData(outputCount, 28) = sgstValue * signMultiplier
            outputData(outputCount, 29) = cessValue * signMultiplier

            g2aSignedTaxable = g2aSignedTaxable + taxableValue * signMultiplier
            g2aSignedIGST = g2aSignedIGST + igstValue * signMultiplier
            g2aSignedCGST = g2aSignedCGST + cgstValue * signMultiplier
            g2aSignedSGST = g2aSignedSGST + sgstValue * signMultiplier
            g2aSignedCESS = g2aSignedCESS + cessValue * signMultiplier

        End If

        '30-34: Portal status
        outputData(outputCount, 30) = G2A_ArrayText( _
            sourceData, dataRow, col3BStatus)

        outputData(outputCount, 31) = G2A_ArrayDate( _
            sourceData, dataRow, colR1Date)

        outputData(outputCount, 32) = G2A_NormalizeRCM( _
            G2A_ArrayText(sourceData, dataRow, colRCM))

        outputData(outputCount, 33) = G2A_ArrayText( _
            sourceData, dataRow, colRemark)

        outputData(outputCount, 34) = G2A_ArrayDate( _
            sourceData, dataRow, colCancelDate)

        '35-39: Audit data
        outputData(outputCount, 35) = sourceFileName
        outputData(outputCount, 36) = sourceSheetName
        outputData(outputCount, 37) = headerRow + dataRow
        outputData(outputCount, 38) = importedAt
        outputData(outputCount, 39) = batchID

ContinueRow:
    Next dataRow

    If outputCount = 0 Then Exit Function

    'Resize the array if blank source rows were skipped.
    If outputCount < sourceRowCount Then

        ReDim finalData(1 To outputCount, 1 To G2A_OUTPUT_COLUMNS)

        For outputRow = 1 To outputCount

            For outputColumn = 1 To G2A_OUTPUT_COLUMNS

                finalData(outputRow, outputColumn) = _
                    outputData(outputRow, outputColumn)

            Next outputColumn

        Next outputRow

        wsStage.Cells(nextOutputRow, 1).Resize( _
            outputCount, G2A_OUTPUT_COLUMNS).Value2 = finalData

    Else

        wsStage.Cells(nextOutputRow, 1).Resize( _
            outputCount, G2A_OUTPUT_COLUMNS).Value2 = outputData

    End If

    nextOutputRow = nextOutputRow + outputCount
    G2A_AppendPortalSheet = outputCount

End Function

'==========================================================
' CONTROL TOTALS
'==========================================================
Private Sub G2A_ResetControlTotals()

    g2aRegularRows = 0
    g2aNoteRows = 0
    g2aUnclassifiedNotes = 0
    g2aRawTaxable = 0
    g2aSignedTaxable = 0
    g2aSignedIGST = 0
    g2aSignedCGST = 0
    g2aSignedSGST = 0
    g2aSignedCESS = 0
    g2aFileLog = ""

End Sub

Private Sub G2A_ValidateStage( _
    ByVal wsStage As Worksheet, _
    ByVal lastStageRow As Long)

    Dim stageRaw As Double
    Dim stageSigned As Double

    If lastStageRow < 2 Then Exit Sub

    stageRaw = Application.WorksheetFunction.Sum( _
        wsStage.Range( _
            wsStage.Cells(2, G2A_COL_RAW_TAXABLE), _
            wsStage.Cells(lastStageRow, G2A_COL_RAW_TAXABLE)))

    stageSigned = Application.WorksheetFunction.Sum( _
        wsStage.Range( _
            wsStage.Cells(2, G2A_COL_SIGNED_TAXABLE), _
            wsStage.Cells(lastStageRow, G2A_COL_SIGNED_TAXABLE)))

    If Abs(stageRaw - g2aRawTaxable) > 0.05 Or _
       Abs(stageSigned - g2aSignedTaxable) > 0.05 Then

        Err.Raise vbObjectError + 13005, _
            "G2A_ValidateStage", _
            "Control total mismatch between the portal files and " & _
            "the staging sheet (Taxable Value). Nothing was replaced."

    End If

End Sub

'==========================================================
' OUTPUT HEADERS
'==========================================================
Private Sub G2A_WriteHeaders(ByVal ws As Worksheet)

    Dim headers As Variant
    Dim headerText As String
    Dim outputData() As Variant
    Dim columnNumber As Long

    headerText = "State|State Code|Recipient GSTIN|Financial Year|Document Category|Invoice Type|"
    headerText = headerText & "Supplier Name|Supplier GSTIN|Supplier State|"
    headerText = headerText & "Get In Period|Reconcile In Period|Get In Period (Date)|"
    headerText = headerText & "Document No|Document Date|Reference Invoice No|Reference Invoice Date|POS|"
    headerText = headerText & "Portal Value|Taxable Value|IGST|CGST|SGST|CESS|"
    headerText = headerText & "Signed Portal Value|Signed Taxable Value|Signed IGST|Signed CGST|Signed SGST|Signed CESS|"
    headerText = headerText & "3B Status|R1 Date|RCM Applicable|Remark / Matching Criteria|Cancellation Effective Date|"
    headerText = headerText & "Source File|Source Sheet|Source Row|Imported On|Batch ID"

    headers = Split(headerText, "|")

    ReDim outputData(1 To 1, 1 To G2A_OUTPUT_COLUMNS)

    For columnNumber = 0 To UBound(headers)
        outputData(1, columnNumber + 1) = headers(columnNumber)
    Next columnNumber

    ws.Range("A1").Resize(1, G2A_OUTPUT_COLUMNS).Value2 = outputData

End Sub

'==========================================================
' COLUMN FORMATS (applied BEFORE data is written so that
' invoice numbers and periods are never auto-converted)
'==========================================================
Private Sub G2A_ApplyColumnFormats(ByVal ws As Worksheet)

    'Text columns
    ws.Columns("B:D").numberFormat = "@"
    ws.Columns("H:H").numberFormat = "@"
    ws.Columns("J:K").numberFormat = "@"
    ws.Columns("M:M").numberFormat = "@"
    ws.Columns("O:O").numberFormat = "@"
    ws.Columns("Q:Q").numberFormat = "@"
    ws.Columns("AD:AD").numberFormat = "@"
    ws.Columns("AF:AG").numberFormat = "@"
    ws.Columns("AI:AJ").numberFormat = "@"
    ws.Columns("AM:AM").numberFormat = "@"

    'Date columns
    ws.Columns("L:L").numberFormat = "mmm-yyyy"
    ws.Columns("N:N").numberFormat = "dd-mmm-yyyy"
    ws.Columns("P:P").numberFormat = "dd-mmm-yyyy"
    ws.Columns("AE:AE").numberFormat = "dd-mmm-yyyy"
    ws.Columns("AH:AH").numberFormat = "dd-mmm-yyyy"
    ws.Columns("AL:AL").numberFormat = "dd-mmm-yyyy hh:mm"

    'Amount columns (raw and signed)
    ws.Columns("R:AC").numberFormat = "#,##0.00;[Red](#,##0.00);-"

End Sub

'==========================================================
' COPY STAGE TO PERMANENT OUTPUT
'==========================================================
Private Sub G2A_CopyStageToOutput( _
    ByVal wsStage As Worksheet, _
    ByVal wsOutput As Worksheet, _
    ByVal lastStageRow As Long)

    Dim chunkData As Variant
    Dim startRow As Long
    Dim endRow As Long
    Dim rowCount As Long

    If wsOutput.AutoFilterMode Then
        wsOutput.AutoFilterMode = False
    End If

    wsOutput.Cells.Clear

    'Formats first, otherwise text-like values get converted.
    G2A_ApplyColumnFormats wsOutput

    For startRow = 1 To lastStageRow Step G2A_COPY_CHUNK

        endRow = Application.Min( _
            startRow + G2A_COPY_CHUNK - 1, lastStageRow)

        rowCount = endRow - startRow + 1

        chunkData = wsStage.Cells(startRow, 1).Resize( _
            rowCount, G2A_OUTPUT_COLUMNS).Value2

        wsOutput.Cells(startRow, 1).Resize( _
            rowCount, G2A_OUTPUT_COLUMNS).Value2 = chunkData

    Next startRow

End Sub

'==========================================================
' FORMAT OUTPUT
'==========================================================
Private Sub G2A_FormatOutput( _
    ByVal ws As Worksheet, _
    ByVal lastRow As Long)

    With ws.Range("A1:" & G2A_LAST_COL_LETTER & "1")

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(29, 35, 48)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True

    End With

    ws.rows(1).RowHeight = 34

    ws.Columns("A:A").columnWidth = 22
    ws.Columns("B:B").columnWidth = 11
    ws.Columns("C:C").columnWidth = 20
    ws.Columns("D:D").columnWidth = 12
    ws.Columns("E:F").columnWidth = 19
    ws.Columns("G:G").columnWidth = 34
    ws.Columns("H:H").columnWidth = 20
    ws.Columns("I:I").columnWidth = 20
    ws.Columns("J:L").columnWidth = 16
    ws.Columns("M:M").columnWidth = 24
    ws.Columns("N:N").columnWidth = 15
    ws.Columns("O:O").columnWidth = 24
    ws.Columns("P:P").columnWidth = 15
    ws.Columns("Q:Q").columnWidth = 20
    ws.Columns("R:AC").columnWidth = 16
    ws.Columns("AD:AF").columnWidth = 16
    ws.Columns("AG:AG").columnWidth = 36
    ws.Columns("AH:AH").columnWidth = 17
    ws.Columns("AI:AJ").columnWidth = 28
    ws.Columns("AK:AK").columnWidth = 12
    ws.Columns("AL:AM").columnWidth = 22

    ws.Range("A1:" & G2A_LAST_COL_LETTER & lastRow).AutoFilter

    ws.Activate

    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitColumn = 0
    ActiveWindow.SplitRow = 1
    ActiveWindow.FreezePanes = True
    ActiveWindow.DisplayGridlines = True

End Sub

'==========================================================
' HEADER MAP
'==========================================================
Private Function G2A_CreateHeaderMap( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long) As Object

    Dim result As Object
    Dim lastColumn As Long
    Dim columnNumber As Long
    Dim headerKey As String

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare

    lastColumn = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    For columnNumber = 1 To lastColumn

        headerKey = G2A_CanonicalText( _
            ws.Cells(headerRow, columnNumber).Value2)

        If Len(headerKey) > 0 Then

            If Not result.Exists(headerKey) Then
                result.Add headerKey, columnNumber
            End If

        End If

    Next columnNumber

    Set G2A_CreateHeaderMap = result

End Function

Private Function G2A_MapHas( _
    ByVal headerMap As Object, _
    ByVal headerText As String) As Boolean

    G2A_MapHas = headerMap.Exists(G2A_CanonicalText(headerText))

End Function

Private Function G2A_Column( _
    ByVal headerMap As Object, _
    ByVal aliases As Variant) As Long

    Dim aliasValue As Variant
    Dim aliasKey As String

    For Each aliasValue In aliases

        aliasKey = G2A_CanonicalText(aliasValue)

        If headerMap.Exists(aliasKey) Then

            G2A_Column = CLng(headerMap(aliasKey))
            Exit Function

        End If

    Next aliasValue

End Function

Private Function G2A_RequireColumn( _
    ByVal headerMap As Object, _
    ByVal aliases As Variant, _
    ByVal sheetName As String) As Long

    G2A_RequireColumn = G2A_Column(headerMap, aliases)

    If G2A_RequireColumn = 0 Then

        Err.Raise vbObjectError + 13100, _
            "G2A_RequireColumn", _
            "Required column '" & CStr(aliases(LBound(aliases))) & _
            "' was not found on portal sheet '" & sheetName & "'."

    End If

End Function

'==========================================================
' TITLE ROWS: RECIPIENT GSTIN AND FINANCIAL YEAR
'==========================================================
Private Sub G2A_ReadTitleInfo( _
    ByVal wb As Workbook, _
    ByVal detectedSheets As Collection, _
    ByRef recipientGSTIN As String, _
    ByRef financialYear As String)

    Dim sheetInfo As Variant
    Dim ws As Worksheet

    Dim headerRow As Long
    Dim lastColumnToCheck As Long
    Dim rowNumber As Long
    Dim columnNumber As Long
    Dim cellText As String

    For Each sheetInfo In detectedSheets

        Set ws = wb.Worksheets(CStr(sheetInfo(0)))
        headerRow = CLng(sheetInfo(1))

        lastColumnToCheck = Application.Min(20, G2A_LastUsedColumn(ws))

        For rowNumber = 1 To headerRow - 1

            For columnNumber = 1 To lastColumnToCheck

                cellText = G2A_Text(ws.Cells(rowNumber, columnNumber).Value2)

                If Len(cellText) > 0 Then

                    If Len(recipientGSTIN) <> 15 Then
                        recipientGSTIN = G2A_ExtractGSTIN(cellText)
                    End If

                    If Len(financialYear) = 0 Then
                        financialYear = G2A_ExtractFinancialYear(cellText)
                    End If

                End If

                If Len(recipientGSTIN) = 15 And _
                   Len(financialYear) > 0 Then Exit Sub

            Next columnNumber

        Next rowNumber

        'The first detected sheet is enough for the title block.
        Exit Sub

    Next sheetInfo

End Sub

Private Function G2A_ExtractGSTIN( _
    ByVal inputText As String) As String

    Dim expression As Object
    Dim matches As Object

    If Len(inputText) = 0 Then Exit Function

    Set expression = CreateObject("VBScript.RegExp")

    expression.Global = False
    expression.IgnoreCase = True
    expression.Pattern = "[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][1-9A-Z]Z[0-9A-Z]"

    Set matches = expression.Execute(UCase$(inputText))

    If matches.Count = 0 Then Exit Function

    G2A_ExtractGSTIN = G2A_NormalizeGSTIN(matches(0).value)

End Function

Private Function G2A_ExtractFinancialYear( _
    ByVal inputText As String) As String

    Dim expression As Object
    Dim matches As Object
    Dim startYear As String
    Dim endYear As String

    If Len(inputText) = 0 Then Exit Function

    Set expression = CreateObject("VBScript.RegExp")

    expression.Global = False
    expression.IgnoreCase = True
    expression.Pattern = "F\.?\s?Y\.?\s*:?\s*(20[0-9]{2})\s*-\s*([0-9]{2,4})"

    Set matches = expression.Execute(inputText)

    If matches.Count = 0 Then Exit Function

    startYear = matches(0).SubMatches(0)
    endYear = matches(0).SubMatches(1)

    If Len(endYear) = 4 Then endYear = Right$(endYear, 2)

    G2A_ExtractFinancialYear = startYear & "-" & endYear

End Function

Private Function G2A_StateName( _
    ByVal stateCode As String) As String

    Select Case stateCode

        Case "01": G2A_StateName = "Jammu and Kashmir"
        Case "02": G2A_StateName = "Himachal Pradesh"
        Case "03": G2A_StateName = "Punjab"
        Case "04": G2A_StateName = "Chandigarh"
        Case "05": G2A_StateName = "Uttarakhand"
        Case "06": G2A_StateName = "Haryana"
        Case "07": G2A_StateName = "Delhi"
        Case "08": G2A_StateName = "Rajasthan"
        Case "09": G2A_StateName = "Uttar Pradesh"
        Case "10": G2A_StateName = "Bihar"
        Case "11": G2A_StateName = "Sikkim"
        Case "12": G2A_StateName = "Arunachal Pradesh"
        Case "13": G2A_StateName = "Nagaland"
        Case "14": G2A_StateName = "Manipur"
        Case "15": G2A_StateName = "Mizoram"
        Case "16": G2A_StateName = "Tripura"
        Case "17": G2A_StateName = "Meghalaya"
        Case "18": G2A_StateName = "Assam"
        Case "19": G2A_StateName = "West Bengal"
        Case "20": G2A_StateName = "Jharkhand"
        Case "21": G2A_StateName = "Odisha"
        Case "22": G2A_StateName = "Chhattisgarh"
        Case "23": G2A_StateName = "Madhya Pradesh"
        Case "24": G2A_StateName = "Gujarat"
        Case "26": G2A_StateName = "Dadra and Nagar Haveli and Daman and Diu"
        Case "27": G2A_StateName = "Maharashtra"
        Case "29": G2A_StateName = "Karnataka"
        Case "30": G2A_StateName = "Goa"
        Case "31": G2A_StateName = "Lakshadweep"
        Case "32": G2A_StateName = "Kerala"
        Case "33": G2A_StateName = "Tamil Nadu"
        Case "34": G2A_StateName = "Puducherry"
        Case "35": G2A_StateName = "Andaman and Nicobar Islands"
        Case "36": G2A_StateName = "Telangana"
        Case "37": G2A_StateName = "Andhra Pradesh"
        Case "38": G2A_StateName = "Ladakh"
        Case "97": G2A_StateName = "Other Territory"
        Case "99": G2A_StateName = "Centre Jurisdiction"

    End Select

End Function

'==========================================================
' INVOICE TYPE, SIGN AND RCM
'==========================================================
Private Function G2A_NormalizeNoteType( _
    ByVal rawType As String, _
    ByRef signMultiplier As Double, _
    ByRef signKnown As Boolean) As String

    Select Case G2A_CanonicalText(rawType)

        Case "C", "CR", "CN", "CREDIT", "CREDITNOTE"

            G2A_NormalizeNoteType = "Credit Note"
            signMultiplier = -1
            signKnown = True

        Case "D", "DR", "DN", "DEBIT", "DEBITNOTE"

            G2A_NormalizeNoteType = "Debit Note"
            signMultiplier = 1
            signKnown = True

        Case Else

            G2A_NormalizeNoteType = "Unclassified Note"
            signMultiplier = 0
            signKnown = False

    End Select

End Function

Private Function G2A_NormalizeRCM( _
    ByVal rawValue As String) As String

    Select Case G2A_CanonicalText(rawValue)

        Case "YES", "Y", "TRUE", "1"
            G2A_NormalizeRCM = "Yes"

        Case "NO", "N", "FALSE", "0"
            G2A_NormalizeRCM = "No"

        Case Else

            If Len(Trim$(rawValue)) = 0 Then
                G2A_NormalizeRCM = "Not stated"
            Else
                G2A_NormalizeRCM = rawValue
            End If

    End Select

End Function

'==========================================================
' PERIOD HELPERS ("mar, 2026" -> "Mar, 2026" and 01-Mar-2026)
'==========================================================
Private Function G2A_PeriodText( _
    ByVal rawPeriod As String) As String

    Dim periodDate As Variant

    periodDate = G2A_PeriodDate(rawPeriod)

    If IsEmpty(periodDate) Then
        G2A_PeriodText = rawPeriod
    Else
        G2A_PeriodText = Format$(CDate(periodDate), "mmm, yyyy")
    End If

End Function

Private Function G2A_PeriodDate( _
    ByVal rawPeriod As String) As Variant

    Dim cleaned As String
    Dim parts As Variant
    Dim monthNumber As Long
    Dim yearNumber As Long

    On Error GoTo Failed

    cleaned = Trim$(rawPeriod)

    If Len(cleaned) = 0 Then Exit Function

    cleaned = Replace(cleaned, ",", " ")
    cleaned = Replace(cleaned, "-", " ")
    cleaned = Replace(cleaned, "/", " ")

    Do While InStr(cleaned, "  ") > 0
        cleaned = Replace(cleaned, "  ", " ")
    Loop

    parts = Split(Trim$(cleaned), " ")

    If UBound(parts) <> 1 Then Exit Function

    monthNumber = G2A_MonthNumber(CStr(parts(0)))

    If monthNumber > 0 And IsNumeric(parts(1)) Then
        yearNumber = CLng(parts(1))
    Else
        'Try year first, e.g. "2026 Mar"
        monthNumber = G2A_MonthNumber(CStr(parts(1)))

        If monthNumber = 0 Or Not IsNumeric(parts(0)) Then Exit Function

        yearNumber = CLng(parts(0))
    End If

    If yearNumber < 100 Then yearNumber = yearNumber + 2000

    G2A_PeriodDate = DateSerial(yearNumber, monthNumber, 1)

    Exit Function

Failed:

    G2A_PeriodDate = Empty

End Function

Private Function G2A_MonthNumber( _
    ByVal monthText As String) As Long

    Dim key As String
    Dim position As Long

    monthText = Trim$(monthText)

    If Len(monthText) = 0 Then Exit Function

    If IsNumeric(monthText) Then

        If CLng(monthText) >= 1 And CLng(monthText) <= 12 Then
            G2A_MonthNumber = CLng(monthText)
        End If

        Exit Function

    End If

    If Len(monthText) < 3 Then Exit Function

    key = UCase$(Left$(monthText, 3))

    position = InStr(1, "JANFEBMARAPRMAYJUNJULAUGSEPOCTNOVDEC", key)

    If position > 0 Then

        If (position - 1) Mod 3 = 0 Then
            G2A_MonthNumber = (position - 1) \ 3 + 1
        End If

    End If

End Function

'==========================================================
' ARRAY VALUE HELPERS
'==========================================================
Private Function G2A_ArrayText( _
    ByRef sourceData As Variant, _
    ByVal rowNumber As Long, _
    ByVal columnNumber As Long) As String

    If columnNumber <= 0 Then Exit Function

    G2A_ArrayText = G2A_Text(sourceData(rowNumber, columnNumber))

End Function

Private Function G2A_ArrayNumber( _
    ByRef sourceData As Variant, _
    ByVal rowNumber As Long, _
    ByVal columnNumber As Long) As Double

    If columnNumber <= 0 Then Exit Function

    G2A_ArrayNumber = G2A_Number(sourceData(rowNumber, columnNumber))

End Function

Private Function G2A_ArrayDate( _
    ByRef sourceData As Variant, _
    ByVal rowNumber As Long, _
    ByVal columnNumber As Long) As Variant

    If columnNumber <= 0 Then
        G2A_ArrayDate = Empty
        Exit Function
    End If

    G2A_ArrayDate = G2A_DateValue(sourceData(rowNumber, columnNumber))

End Function

'==========================================================
' TEXT, NUMBER AND DATE HELPERS
'==========================================================
Private Function G2A_Text( _
    ByVal inputValue As Variant) As String

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    G2A_Text = Trim$(CStr(inputValue))

End Function

Private Function G2A_Number( _
    ByVal inputValue As Variant) As Double

    Dim numberText As String
    Dim negativeValue As Boolean

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    If VarType(inputValue) = vbDouble Or _
       VarType(inputValue) = vbLong Or _
       VarType(inputValue) = vbInteger Or _
       VarType(inputValue) = vbCurrency Or _
       VarType(inputValue) = vbSingle Then

        G2A_Number = CDbl(inputValue)
        Exit Function

    End If

    numberText = Trim$(CStr(inputValue))

    If Len(numberText) = 0 Or numberText = "-" Then Exit Function

    negativeValue = (Left$(numberText, 1) = "(" And _
                     Right$(numberText, 1) = ")")

    numberText = Replace(numberText, ",", "")
    numberText = Replace(numberText, ChrW(8377), "")
    numberText = Replace(numberText, ChrW(160), "")
    numberText = Replace(numberText, "INR", "", 1, -1, vbTextCompare)
    numberText = Replace(numberText, "(", "")
    numberText = Replace(numberText, ")", "")
    numberText = Trim$(numberText)

    If IsNumeric(numberText) Then

        G2A_Number = CDbl(numberText)

        If negativeValue Then
            G2A_Number = -Abs(G2A_Number)
        End If

    End If

End Function

Private Function G2A_DateValue( _
    ByVal inputValue As Variant) As Variant

    Dim rawText As String
    Dim dateText As String
    Dim parts As Variant

    Dim dayNumber As Long
    Dim monthNumber As Long
    Dim yearNumber As Long
    Dim resultDate As Date

    On Error GoTo KeepOriginal

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        G2A_DateValue = Empty
        Exit Function

    End If

    If VarType(inputValue) = vbDate Then
        G2A_DateValue = CDate(inputValue)
        Exit Function
    End If

    If VarType(inputValue) = vbDouble Then

        If inputValue > 20000 And inputValue < 100000 Then
            G2A_DateValue = CDate(inputValue)
            Exit Function
        End If

    End If

    rawText = Trim$(CStr(inputValue))

    If Len(rawText) = 0 Then
        G2A_DateValue = Empty
        Exit Function
    End If

    'Handles dd/mm/yyyy, dd-mm-yyyy, yyyy-mm-dd,
    'dd-Mon-yy and dd-Mon-yyyy (e.g. 10-Jan-26).
    dateText = Replace(rawText, ".", "/")
    dateText = Replace(dateText, "-", "/")
    dateText = Replace(dateText, "\", "/")
    dateText = Replace(dateText, " ", "/")

    parts = Split(dateText, "/")

    If UBound(parts) = 2 Then

        If IsNumeric(parts(0)) And _
           IsNumeric(parts(1)) And _
           IsNumeric(parts(2)) Then

            If Len(Trim$(CStr(parts(0)))) = 4 Then
                yearNumber = CLng(parts(0))
                monthNumber = CLng(parts(1))
                dayNumber = CLng(parts(2))
            Else
                dayNumber = CLng(parts(0))
                monthNumber = CLng(parts(1))
                yearNumber = CLng(parts(2))
            End If

        ElseIf IsNumeric(parts(0)) And _
               IsNumeric(parts(2)) And _
               G2A_MonthNumber(CStr(parts(1))) > 0 Then

            dayNumber = CLng(parts(0))
            monthNumber = G2A_MonthNumber(CStr(parts(1)))
            yearNumber = CLng(parts(2))

        Else

            GoTo TryIsDate

        End If

        If yearNumber < 100 Then yearNumber = yearNumber + 2000

        If monthNumber < 1 Or monthNumber > 12 Or _
           dayNumber < 1 Or dayNumber > 31 Then

            GoTo KeepOriginal

        End If

        resultDate = DateSerial(yearNumber, monthNumber, dayNumber)

        'Reject overflow such as 31-Feb.
        If Month(resultDate) <> monthNumber Then GoTo KeepOriginal

        G2A_DateValue = resultDate
        Exit Function

    End If

TryIsDate:

    If IsDate(rawText) Then
        G2A_DateValue = CDate(rawText)
        Exit Function
    End If

KeepOriginal:

    G2A_DateValue = inputValue

End Function

Private Function G2A_NormalizeGSTIN( _
    ByVal inputValue As String) As String

    G2A_NormalizeGSTIN = G2A_CanonicalText(inputValue)

End Function

Private Function G2A_CanonicalText( _
    ByVal inputValue As Variant) As String

    Dim sourceText As String
    Dim result As String
    Dim characterNumber As Long
    Dim currentCharacter As String

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    sourceText = UCase$(Trim$(CStr(inputValue)))

    For characterNumber = 1 To Len(sourceText)

        currentCharacter = Mid$(sourceText, characterNumber, 1)

        If currentCharacter Like "[A-Z0-9]" Then
            result = result & currentCharacter
        End If

    Next characterNumber

    G2A_CanonicalText = result

End Function

'==========================================================
' WORKBOOK HELPERS
'==========================================================
Private Function G2A_FileNameOnly( _
    ByVal fullPath As String) As String

    G2A_FileNameOnly = Mid$(fullPath, InStrRev(fullPath, "\") + 1)

End Function

Private Function G2A_TrySheet( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Worksheet

    On Error Resume Next
    Set G2A_TrySheet = wb.Worksheets(sheetName)
    On Error GoTo 0

End Function

Private Sub G2A_DeleteSheetIfExists( _
    ByVal wb As Workbook, _
    ByVal sheetName As String)

    Dim ws As Worksheet

    Set ws = G2A_TrySheet(wb, sheetName)

    If Not ws Is Nothing Then
        ws.Delete
    End If

End Sub

Private Function G2A_LastUsedRow( _
    ByVal ws As Worksheet) As Long

    Dim foundCell As Range

    Set foundCell = ws.Cells.Find( _
        What:="*", _
        After:=ws.Range("A1"), _
        LookIn:=xlFormulas, _
        LookAt:=xlPart, _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, _
        MatchCase:=False)

    If foundCell Is Nothing Then
        G2A_LastUsedRow = 1
    Else
        G2A_LastUsedRow = foundCell.Row
    End If

End Function

Private Function G2A_LastUsedColumn( _
    ByVal ws As Worksheet) As Long

    Dim foundCell As Range

    Set foundCell = ws.Cells.Find( _
        What:="*", _
        After:=ws.Range("A1"), _
        LookIn:=xlFormulas, _
        LookAt:=xlPart, _
        SearchOrder:=xlByColumns, _
        SearchDirection:=xlPrevious, _
        MatchCase:=False)

    If foundCell Is Nothing Then
        G2A_LastUsedColumn = 1
    Else
        G2A_LastUsedColumn = foundCell.Column
    End If

End Function
