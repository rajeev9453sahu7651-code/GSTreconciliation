Attribute VB_Name = "modGSTR2BPortalImport"
Option Explicit

Private Const G2B_OUTPUT_SHEET As String = "GSTR2B Dump"
Private Const G2B_STAGE_SHEET As String = "~GSTR2B_Stage"

Private Const G2B_OUTPUT_COLUMNS As Long = 45
Private Const G2B_COPY_CHUNK As Long = 10000

'==========================================================
' MAIN PROCEDURE
'==========================================================
Public Sub Import_GSTR2B_Portal_Files()

    Dim wbTarget As Workbook
    Dim wbSource As Workbook

    Dim wsStage As Worksheet
    Dim wsOutput As Worksheet

    Dim selectedFiles As Object
    Dim filePath As Variant
    Dim detectedSheets As Collection
    Dim sheetInfo As Variant

    Dim recipientGSTIN As String
    Dim stateCode As String
    Dim stateName As String
    Dim batchID As String

    Dim invoiceSheetCount As Long
    Dim noteSheetCount As Long
    Dim importedRows As Long
    Dim addedRows As Long
    Dim nextOutputRow As Long
    Dim importedFileCount As Long

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim oldStatusBar As Variant

    Dim settingsStored As Boolean
    Dim completedSuccessfully As Boolean
    Dim errorMessage As String

    On Error GoTo ImportError

    Set wbTarget = ThisWorkbook

    '------------------------------------------------------
    ' Select one or more state-wise portal files
    '------------------------------------------------------
    Set selectedFiles = Application.FileDialog(3)

    With selectedFiles

        .Title = "Select State-wise GSTR-2B Portal Files"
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

    batchID = _
        "G2B_" & _
        Format$(Now, "yyyymmdd_hhnnss")

    '------------------------------------------------------
    ' Create temporary staging sheet
    '------------------------------------------------------
    G2B_DeleteSheetIfExists wbTarget, G2B_STAGE_SHEET

    Set wsStage = wbTarget.Worksheets.Add( _
        After:=wbTarget.Worksheets( _
            wbTarget.Worksheets.Count))

    wsStage.name = G2B_STAGE_SHEET

    G2B_WriteHeaders wsStage

    nextOutputRow = 2

    '------------------------------------------------------
    ' Process each selected portal workbook
    '------------------------------------------------------
    For Each filePath In selectedFiles.SelectedItems

        Application.StatusBar = _
            "Reading GSTR-2B file: " & _
            Dir$(CStr(filePath))

        If StrComp( _
            CStr(filePath), _
            wbTarget.FullName, _
            vbTextCompare) = 0 Then

            Err.Raise _
                vbObjectError + 12001, _
                "Import_GSTR2B_Portal_Files", _
                "The reconciliation workbook itself cannot " & _
                "be selected as a GSTR-2B source file."

        End If

        Set wbSource = Workbooks.Open( _
            fileName:=CStr(filePath), _
            UpdateLinks:=0, _
            ReadOnly:=True, _
            AddToMru:=False)

        Set detectedSheets = _
            G2B_DetectPortalSheets(wbSource)

        invoiceSheetCount = 0
        noteSheetCount = 0

        For Each sheetInfo In detectedSheets

            Select Case UCase$(CStr(sheetInfo(2)))

                Case "INVOICE"
                    invoiceSheetCount = invoiceSheetCount + 1

                Case "NOTE"
                    noteSheetCount = noteSheetCount + 1

            End Select

        Next sheetInfo

        If invoiceSheetCount = 0 Then

            Err.Raise _
                vbObjectError + 12002, _
                "Import_GSTR2B_Portal_Files", _
                "No regular invoice sheet was detected in:" & _
                vbCrLf & CStr(filePath)

        End If

        If noteSheetCount = 0 Then

            Err.Raise _
                vbObjectError + 12003, _
                "Import_GSTR2B_Portal_Files", _
                "No Credit/Debit Note sheet was detected in:" & _
                vbCrLf & CStr(filePath)

        End If

        'Recipient GSTIN is read from the workbook title rows.
        recipientGSTIN = _
            G2B_FindRecipientGSTIN( _
                wbSource, detectedSheets)

        If Len(recipientGSTIN) <> 15 Then

            Err.Raise _
                vbObjectError + 12004, _
                "Import_GSTR2B_Portal_Files", _
                "The recipient GSTIN could not be identified " & _
                "from the title rows in:" & vbCrLf & _
                CStr(filePath)

        End If

        stateCode = Left$(recipientGSTIN, 2)
        stateName = G2B_StateName(stateCode)

        If Len(stateName) = 0 Then
            stateName = "Unknown State"
        End If

        '--------------------------------------------------
        ' Import each detected invoice/note sheet
        '--------------------------------------------------
        For Each sheetInfo In detectedSheets

            addedRows = G2B_AppendPortalSheet( _
                sourceWorkbook:=wbSource, _
                sourceSheetName:=CStr(sheetInfo(0)), _
                headerRow:=CLng(sheetInfo(1)), _
                sheetType:=CStr(sheetInfo(2)), _
                recipientGSTIN:=recipientGSTIN, _
                stateCode:=stateCode, _
                stateName:=stateName, _
                sourceFileName:=Dir$(CStr(filePath)), _
                batchID:=batchID, _
                wsStage:=wsStage, _
                nextOutputRow:=nextOutputRow)

            importedRows = importedRows + addedRows

        Next sheetInfo

        importedFileCount = importedFileCount + 1

        wbSource.Close SaveChanges:=False
        Set wbSource = Nothing

    Next filePath

    If importedRows = 0 Then

        Err.Raise _
            vbObjectError + 12005, _
            "Import_GSTR2B_Portal_Files", _
            "No GSTR-2B transaction rows were imported."

    End If

    '------------------------------------------------------
    ' Replace permanent output only after full validation
    '------------------------------------------------------
    Application.StatusBar = _
        "Creating combined GSTR-2B Dump..."

    Set wsOutput = _
        G2B_TrySheet(wbTarget, G2B_OUTPUT_SHEET)

    If wsOutput Is Nothing Then

        Set wsOutput = wbTarget.Worksheets.Add( _
            After:=wbTarget.Worksheets( _
                wbTarget.Worksheets.Count))

        wsOutput.name = G2B_OUTPUT_SHEET

    End If

    G2B_CopyStageToOutput _
        wsStage, _
        wsOutput, _
        nextOutputRow - 1

    G2B_FormatOutput _
        wsOutput, _
        nextOutputRow - 1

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

        MsgBox _
            "GSTR-2B portal data imported successfully." & _
            vbCrLf & vbCrLf & _
            "Files imported: " & _
            Format$(importedFileCount, "#,##0") & _
            vbCrLf & _
            "Rows imported: " & _
            Format$(importedRows, "#,##0") & _
            vbCrLf & _
            "Output sheet: " & G2B_OUTPUT_SHEET & _
            vbCrLf & _
            "Batch ID: " & batchID, _
            vbInformation, _
            "GSTR-2B Import Complete"

    ElseIf Len(errorMessage) > 0 Then

        MsgBox _
            "The GSTR-2B import could not be completed." & _
            vbCrLf & vbCrLf & _
            errorMessage & _
            vbCrLf & vbCrLf & _
            "The existing GSTR2B Dump was not replaced.", _
            vbCritical, _
            "GSTR-2B Import Error"

    End If

    Exit Sub

ImportError:

    errorMessage = Err.Description
    Resume SafeExit

End Sub

'==========================================================
' DETECT INVOICE AND NOTE SHEETS
'==========================================================
Private Function G2B_DetectPortalSheets( _
    ByVal wb As Workbook) As Collection

    Dim result As New Collection
    Dim ws As Worksheet
    Dim headerMap As Object

    Dim lastRowToCheck As Long
    Dim headerRow As Long
    Dim detectedType As String

    For Each ws In wb.Worksheets

        lastRowToCheck = _
            Application.Min( _
                10, _
                G2B_LastUsedRow(ws))

        For headerRow = 1 To lastRowToCheck

            Set headerMap = _
                G2B_CreateHeaderMap(ws, headerRow)

            detectedType = _
                G2B_IdentifyHeaderType(headerMap)

            If Len(detectedType) > 0 Then

                result.Add Array( _
                    ws.name, _
                    headerRow, _
                    detectedType)

                Exit For

            End If

        Next headerRow

    Next ws

    Set G2B_DetectPortalSheets = result

End Function

Private Function G2B_IdentifyHeaderType( _
    ByVal headerMap As Object) As String

    'Check note first because note sheets may also contain
    'Invoice No and Invoice Date reference columns.
    If G2B_MapHas(headerMap, "Supplier Name") And _
       G2B_MapHas(headerMap, "GSTIN") And _
       G2B_MapHas(headerMap, "Note No") And _
       G2B_MapHas(headerMap, "Note Date") And _
       G2B_MapHas(headerMap, "Note Type") And _
       G2B_MapHas(headerMap, "Note Value") And _
       G2B_MapHas(headerMap, "Taxable Value") Then

        G2B_IdentifyHeaderType = "NOTE"
        Exit Function

    End If

    If G2B_MapHas(headerMap, "Supplier Name") And _
       G2B_MapHas(headerMap, "GSTIN") And _
       G2B_MapHas(headerMap, "Invoice No") And _
       G2B_MapHas(headerMap, "Invoice Date") And _
       G2B_MapHas(headerMap, "Invoice Value") And _
       G2B_MapHas(headerMap, "Taxable Value") Then

        G2B_IdentifyHeaderType = "INVOICE"

    End If

End Function

'==========================================================
' IMPORT ONE PORTAL SHEET
'==========================================================
Private Function G2B_AppendPortalSheet( _
    ByVal sourceWorkbook As Workbook, _
    ByVal sourceSheetName As String, _
    ByVal headerRow As Long, _
    ByVal sheetType As String, _
    ByVal recipientGSTIN As String, _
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
    Dim colR1Date As Long
    Dim colRCM As Long
    Dim colRemark As Long
    Dim colAmended As Long
    Dim colOriginalPeriod As Long
    Dim colOriginalGSTIN As Long
    Dim colOriginalPOS As Long
    Dim colOriginalInvoiceDate As Long
    Dim colOriginalInvoiceValue As Long
    Dim colOriginalTaxable As Long
    Dim colOriginalIGST As Long
    Dim colOriginalCGST As Long
    Dim colOriginalSGST As Long
    Dim colOriginalCESS As Long

    Dim documentCategory As String
    Dim invoiceType As String
    Dim supplierName As String
    Dim supplierGSTIN As String
    Dim documentNo As String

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

    lastRow = G2B_LastUsedRow(ws)
    lastColumn = G2B_LastUsedColumn(ws)

    If lastRow <= headerRow Then Exit Function

    Set headerMap = _
        G2B_CreateHeaderMap(ws, headerRow)

    '------------------------------------------------------
    ' Common portal columns
    '------------------------------------------------------
    colSupplierName = G2B_RequireColumn( _
        headerMap, Array("Supplier Name"), sourceSheetName)

    colSupplierGSTIN = G2B_RequireColumn( _
        headerMap, Array("GSTIN"), sourceSheetName)

    colGetPeriod = G2B_Column( _
        headerMap, Array("Get in period"))

    colReconcilePeriod = G2B_Column( _
        headerMap, Array("Reconcile in period"))

    colPOS = G2B_Column( _
        headerMap, Array("POS"))

    colTaxable = G2B_RequireColumn( _
        headerMap, Array("Taxable Value"), sourceSheetName)

    colIGST = G2B_Column(headerMap, Array("IGST"))
    colCGST = G2B_Column(headerMap, Array("CGST"))
    colSGST = G2B_Column(headerMap, Array("SGST"))
    colCESS = G2B_Column(headerMap, Array("CESS"))

    colR1Date = G2B_Column( _
        headerMap, Array("R1 Date"))

    colRCM = G2B_Column( _
        headerMap, Array("RC"))

    colRemark = G2B_Column( _
        headerMap, Array("Remark/Matching Criteria"))

    colAmended = G2B_Column( _
        headerMap, Array("Is amended"))

    colOriginalPeriod = G2B_Column( _
        headerMap, Array("original period"))

    colOriginalGSTIN = G2B_Column( _
        headerMap, Array("original GSTIN"))

    colOriginalPOS = G2B_Column( _
        headerMap, Array("original POS"))

    colOriginalInvoiceDate = G2B_Column( _
        headerMap, Array("original Invoice Date"))

    colOriginalInvoiceValue = G2B_Column( _
        headerMap, Array("original Invoice Value"))

    colOriginalTaxable = G2B_Column( _
        headerMap, Array("original Taxable Value"))

    colOriginalIGST = G2B_Column( _
        headerMap, Array("original IGST"))

    colOriginalCGST = G2B_Column( _
        headerMap, Array("original CGST"))

    colOriginalSGST = G2B_Column( _
        headerMap, Array("original SGST"))

    colOriginalCESS = G2B_Column( _
        headerMap, Array("original CESS"))

    '------------------------------------------------------
    ' Sheet-specific columns
    '------------------------------------------------------
    If UCase$(sheetType) = "NOTE" Then

        documentCategory = "NOTE"

        colDocumentNo = G2B_RequireColumn( _
            headerMap, Array("Note No"), sourceSheetName)

        colDocumentDate = G2B_RequireColumn( _
            headerMap, Array("Note Date"), sourceSheetName)

        colNoteType = G2B_RequireColumn( _
            headerMap, Array("Note Type"), sourceSheetName)

        colReferenceInvoiceNo = G2B_Column( _
            headerMap, Array("Invoice No"))

        colReferenceInvoiceDate = G2B_Column( _
            headerMap, Array("Invoice Date"))

        colPortalValue = G2B_RequireColumn( _
            headerMap, Array("Note Value"), sourceSheetName)

    Else

        documentCategory = "REGULAR"

        colDocumentNo = G2B_RequireColumn( _
            headerMap, Array("Invoice No"), sourceSheetName)

        colDocumentDate = G2B_RequireColumn( _
            headerMap, Array("Invoice Date"), sourceSheetName)

        colPortalValue = G2B_RequireColumn( _
            headerMap, Array("Invoice Value"), sourceSheetName)

    End If

    sourceData = ws.Range( _
        ws.Cells(headerRow + 1, 1), _
        ws.Cells(lastRow, lastColumn)).Value2

    sourceRowCount = UBound(sourceData, 1)

    ReDim outputData( _
        1 To sourceRowCount, _
        1 To G2B_OUTPUT_COLUMNS)

    importedAt = Now

    '------------------------------------------------------
    ' Build normalized output
    '------------------------------------------------------
    For dataRow = 1 To sourceRowCount

        supplierName = _
            G2B_ArrayText(sourceData, dataRow, colSupplierName)

        supplierGSTIN = _
            G2B_NormalizeGSTIN( _
                G2B_ArrayText( _
                    sourceData, _
                    dataRow, _
                    colSupplierGSTIN))

        documentNo = _
            G2B_ArrayText( _
                sourceData, _
                dataRow, _
                colDocumentNo)

        'Skip completely blank trailing rows.
        If Len(supplierName) = 0 And _
           Len(supplierGSTIN) = 0 And _
           Len(documentNo) = 0 Then

            GoTo ContinueRow

        End If

        portalValue = G2B_ArrayNumber( _
            sourceData, dataRow, colPortalValue)

        taxableValue = G2B_ArrayNumber( _
            sourceData, dataRow, colTaxable)

        igstValue = G2B_ArrayNumber( _
            sourceData, dataRow, colIGST)

        cgstValue = G2B_ArrayNumber( _
            sourceData, dataRow, colCGST)

        sgstValue = G2B_ArrayNumber( _
            sourceData, dataRow, colSGST)

        cessValue = G2B_ArrayNumber( _
            sourceData, dataRow, colCESS)

        signKnown = True

        If UCase$(sheetType) = "NOTE" Then

            invoiceType = G2B_NormalizeNoteType( _
                G2B_ArrayText( _
                    sourceData, dataRow, colNoteType), _
                signMultiplier, _
                signKnown)

        Else

            invoiceType = "Regular Invoice"
            signMultiplier = 1

        End If

        outputCount = outputCount + 1

        '1-5: Classification
        outputData(outputCount, 1) = stateName
        outputData(outputCount, 2) = stateCode
        outputData(outputCount, 3) = recipientGSTIN
        outputData(outputCount, 4) = documentCategory
        outputData(outputCount, 5) = invoiceType

        '6-14: Supplier and document
        outputData(outputCount, 6) = supplierName
        outputData(outputCount, 7) = supplierGSTIN

        outputData(outputCount, 8) = _
            G2B_ArrayText( _
                sourceData, dataRow, colGetPeriod)

        outputData(outputCount, 9) = _
            G2B_ArrayText( _
                sourceData, dataRow, colReconcilePeriod)

        outputData(outputCount, 10) = documentNo

        outputData(outputCount, 11) = _
            G2B_ArrayDate( _
                sourceData, dataRow, colDocumentDate)

        outputData(outputCount, 12) = _
            G2B_ArrayText( _
                sourceData, _
                dataRow, _
                colReferenceInvoiceNo)

        outputData(outputCount, 13) = _
            G2B_ArrayDate( _
                sourceData, _
                dataRow, _
                colReferenceInvoiceDate)

        outputData(outputCount, 14) = _
            G2B_ArrayText( _
                sourceData, dataRow, colPOS)

        '15-20: Raw portal values
        outputData(outputCount, 15) = portalValue
        outputData(outputCount, 16) = taxableValue
        outputData(outputCount, 17) = igstValue
        outputData(outputCount, 18) = cgstValue
        outputData(outputCount, 19) = sgstValue
        outputData(outputCount, 20) = cessValue

        '21-26: Signed values
        If signKnown Then

            outputData(outputCount, 21) = _
                portalValue * signMultiplier

            outputData(outputCount, 22) = _
                taxableValue * signMultiplier

            outputData(outputCount, 23) = _
                igstValue * signMultiplier

            outputData(outputCount, 24) = _
                cgstValue * signMultiplier

            outputData(outputCount, 25) = _
                sgstValue * signMultiplier

            outputData(outputCount, 26) = _
                cessValue * signMultiplier

        End If

        '27-30: Portal status
        outputData(outputCount, 27) = _
            G2B_ArrayDate( _
                sourceData, dataRow, colR1Date)

        outputData(outputCount, 28) = _
            G2B_NormalizeRCM( _
                G2B_ArrayText( _
                    sourceData, dataRow, colRCM))

        outputData(outputCount, 29) = _
            G2B_ArrayText( _
                sourceData, dataRow, colRemark)

        outputData(outputCount, 30) = _
            G2B_ArrayText( _
                sourceData, dataRow, colAmended)

        '31-40: Original/amendment values
        outputData(outputCount, 31) = _
            G2B_ArrayText( _
                sourceData, dataRow, colOriginalPeriod)

        outputData(outputCount, 32) = _
            G2B_NormalizeGSTIN( _
                G2B_ArrayText( _
                    sourceData, dataRow, colOriginalGSTIN))

        outputData(outputCount, 33) = _
            G2B_ArrayText( _
                sourceData, dataRow, colOriginalPOS)

        outputData(outputCount, 34) = _
            G2B_ArrayDate( _
                sourceData, dataRow, colOriginalInvoiceDate)

        outputData(outputCount, 35) = _
            G2B_ArrayNumber( _
                sourceData, dataRow, colOriginalInvoiceValue)

        outputData(outputCount, 36) = _
            G2B_ArrayNumber( _
                sourceData, dataRow, colOriginalTaxable)

        outputData(outputCount, 37) = _
            G2B_ArrayNumber( _
                sourceData, dataRow, colOriginalIGST)

        outputData(outputCount, 38) = _
            G2B_ArrayNumber( _
                sourceData, dataRow, colOriginalCGST)

        outputData(outputCount, 39) = _
            G2B_ArrayNumber( _
                sourceData, dataRow, colOriginalSGST)

        outputData(outputCount, 40) = _
            G2B_ArrayNumber( _
                sourceData, dataRow, colOriginalCESS)

        '41-45: Audit data
        outputData(outputCount, 41) = sourceFileName
        outputData(outputCount, 42) = sourceSheetName
        outputData(outputCount, 43) = headerRow + dataRow
        outputData(outputCount, 44) = importedAt
        outputData(outputCount, 45) = batchID

ContinueRow:
    Next dataRow

    If outputCount = 0 Then Exit Function

    'Resize the array if blank source rows were skipped.
    If outputCount < sourceRowCount Then

        ReDim finalData( _
            1 To outputCount, _
            1 To G2B_OUTPUT_COLUMNS)

        For outputRow = 1 To outputCount

            For outputColumn = 1 To G2B_OUTPUT_COLUMNS

                finalData(outputRow, outputColumn) = _
                    outputData(outputRow, outputColumn)

            Next outputColumn

        Next outputRow

        wsStage.Cells( _
            nextOutputRow, 1).Resize( _
                outputCount, _
                G2B_OUTPUT_COLUMNS).Value2 = finalData

    Else

        wsStage.Cells( _
            nextOutputRow, 1).Resize( _
                outputCount, _
                G2B_OUTPUT_COLUMNS).Value2 = outputData

    End If

    nextOutputRow = nextOutputRow + outputCount
    G2B_AppendPortalSheet = outputCount

End Function

'==========================================================
' OUTPUT HEADERS
'==========================================================
Private Sub G2B_WriteHeaders(ByVal ws As Worksheet)

    Dim headers As Variant
    Dim headerText As String
    Dim outputData() As Variant
    Dim columnNumber As Long

    headerText = "State|State Code|Recipient GSTIN|Document Category|Invoice Type|"
    headerText = headerText & "Supplier Name|Supplier GSTIN|Get In Period|Reconcile In Period|"
    headerText = headerText & "Document No|Document Date|Reference Invoice No|Reference Invoice Date|POS|"
    headerText = headerText & "Portal Value|Taxable Value|IGST|CGST|SGST|CESS|"
    headerText = headerText & "Signed Portal Value|Signed Taxable Value|Signed IGST|Signed CGST|Signed SGST|Signed CESS|"
    headerText = headerText & "R1 Date|RCM Applicable|Remark / Matching Criteria|Is Amended|"
    headerText = headerText & "Original Period|Original GSTIN|Original POS|Original Invoice Date|Original Invoice Value|"
    headerText = headerText & "Original Taxable Value|Original IGST|Original CGST|Original SGST|Original CESS|"
    headerText = headerText & "Source File|Source Sheet|Source Row|Imported On|Batch ID"

    headers = Split(headerText, "|")

    ReDim outputData(1 To 1, 1 To G2B_OUTPUT_COLUMNS)

    For columnNumber = 0 To UBound(headers)
        outputData(1, columnNumber + 1) = headers(columnNumber)
    Next columnNumber

    ws.Range("A1").Resize(1, G2B_OUTPUT_COLUMNS).Value2 = outputData

End Sub

'==========================================================
' COPY STAGE TO PERMANENT OUTPUT
'==========================================================
Private Sub G2B_CopyStageToOutput( _
    ByVal wsStage As Worksheet, _
    ByVal wsOutput As Worksheet, _
    ByVal lastStageRow As Long)

    Dim sourceData As Variant
    Dim startRow As Long
    Dim endRow As Long
    Dim rowCount As Long

    If wsOutput.AutoFilterMode Then
        wsOutput.AutoFilterMode = False
    End If

    wsOutput.Cells.Clear

    For startRow = 1 To lastStageRow Step G2B_COPY_CHUNK

        endRow = Application.Min( _
            startRow + G2B_COPY_CHUNK - 1, _
            lastStageRow)

        rowCount = endRow - startRow + 1

        sourceData = wsStage.Cells( _
            startRow, 1).Resize( _
                rowCount, _
                G2B_OUTPUT_COLUMNS).Value2

        wsOutput.Cells( _
            startRow, 1).Resize( _
                rowCount, _
                G2B_OUTPUT_COLUMNS).Value2 = sourceData

    Next startRow

End Sub

'==========================================================
' FORMAT OUTPUT
'==========================================================
Private Sub G2B_FormatOutput( _
    ByVal ws As Worksheet, _
    ByVal lastRow As Long)

    With ws.Range("A1:AS1")

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(29, 35, 48)
        .HorizontalAlignment = xlCenter
        .WrapText = True

    End With

    ws.rows(1).RowHeight = 34

    ws.Columns("B:C").numberFormat = "@"
    ws.Columns("G:G").numberFormat = "@"
    ws.Columns("J:J").numberFormat = "@"
    ws.Columns("L:L").numberFormat = "@"
    ws.Columns("AF:AF").numberFormat = "@"

    ws.Columns("K:K").numberFormat = "dd-mmm-yyyy"
    ws.Columns("M:M").numberFormat = "dd-mmm-yyyy"
    ws.Columns("AA:AA").numberFormat = "dd-mmm-yyyy"
    ws.Columns("AH:AH").numberFormat = "dd-mmm-yyyy"
    ws.Columns("AR:AR").numberFormat = _
        "dd-mmm-yyyy hh:mm"

    ws.Columns("O:Z").numberFormat = _
        "#,##0.00;[Red](#,##0.00);-"

    ws.Columns("AI:AN").numberFormat = _
        "#,##0.00;[Red](#,##0.00);-"

    ws.Columns("A:A").columnWidth = 22
    ws.Columns("B:B").columnWidth = 11
    ws.Columns("C:C").columnWidth = 20
    ws.Columns("D:E").columnWidth = 19
    ws.Columns("F:F").columnWidth = 34
    ws.Columns("G:G").columnWidth = 20
    ws.Columns("H:I").columnWidth = 18
    ws.Columns("J:J").columnWidth = 24
    ws.Columns("K:K").columnWidth = 15
    ws.Columns("L:L").columnWidth = 24
    ws.Columns("M:M").columnWidth = 15
    ws.Columns("N:N").columnWidth = 20
    ws.Columns("O:Z").columnWidth = 16
    ws.Columns("AA:AB").columnWidth = 17
    ws.Columns("AC:AC").columnWidth = 40
    ws.Columns("AD:AN").columnWidth = 18
    ws.Columns("AO:AP").columnWidth = 28
    ws.Columns("AQ:AQ").columnWidth = 12
    ws.Columns("AR:AS").columnWidth = 22

    ws.Range("A1:AS" & lastRow).AutoFilter

    ws.Activate

    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = 1
    ActiveWindow.FreezePanes = True
    ActiveWindow.DisplayGridlines = True

End Sub

'==========================================================
' HEADER MAP
'==========================================================
Private Function G2B_CreateHeaderMap( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long) As Object

    Dim result As Object
    Dim lastColumn As Long
    Dim columnNumber As Long
    Dim headerKey As String

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare

    lastColumn = ws.Cells( _
        headerRow, _
        ws.Columns.Count).End(xlToLeft).Column

    For columnNumber = 1 To lastColumn

        headerKey = G2B_CanonicalText( _
            ws.Cells( _
                headerRow, _
                columnNumber).Value2)

        If Len(headerKey) > 0 Then

            If Not result.Exists(headerKey) Then
                result.Add headerKey, columnNumber
            End If

        End If

    Next columnNumber

    Set G2B_CreateHeaderMap = result

End Function

Private Function G2B_MapHas( _
    ByVal headerMap As Object, _
    ByVal headerText As String) As Boolean

    G2B_MapHas = headerMap.Exists( _
        G2B_CanonicalText(headerText))

End Function

Private Function G2B_Column( _
    ByVal headerMap As Object, _
    ByVal aliases As Variant) As Long

    Dim aliasValue As Variant
    Dim aliasKey As String

    For Each aliasValue In aliases

        aliasKey = G2B_CanonicalText(aliasValue)

        If headerMap.Exists(aliasKey) Then

            G2B_Column = _
                CLng(headerMap(aliasKey))

            Exit Function

        End If

    Next aliasValue

End Function

Private Function G2B_RequireColumn( _
    ByVal headerMap As Object, _
    ByVal aliases As Variant, _
    ByVal sheetName As String) As Long

    G2B_RequireColumn = _
        G2B_Column(headerMap, aliases)

    If G2B_RequireColumn = 0 Then

        Err.Raise _
            vbObjectError + 12100, _
            "G2B_RequireColumn", _
            "Required column '" & _
            CStr(aliases(LBound(aliases))) & _
            "' was not found on portal sheet '" & _
            sheetName & "'."

    End If

End Function

'==========================================================
' RECIPIENT GSTIN AND STATE
'==========================================================
Private Function G2B_FindRecipientGSTIN( _
    ByVal wb As Workbook, _
    ByVal detectedSheets As Collection) As String

    Dim sheetInfo As Variant
    Dim ws As Worksheet

    Dim headerRow As Long
    Dim lastColumnToCheck As Long
    Dim rowNumber As Long
    Dim columnNumber As Long

    Dim foundGSTIN As String

    For Each sheetInfo In detectedSheets

        Set ws = wb.Worksheets(CStr(sheetInfo(0)))
        headerRow = CLng(sheetInfo(1))

        lastColumnToCheck = Application.Min( _
            20, _
            G2B_LastUsedColumn(ws))

        For rowNumber = 1 To headerRow - 1

            For columnNumber = 1 To lastColumnToCheck

                foundGSTIN = G2B_ExtractGSTIN( _
                    G2B_Text( _
                        ws.Cells( _
                            rowNumber, _
                            columnNumber).Value2))

                If Len(foundGSTIN) = 15 Then

                    G2B_FindRecipientGSTIN = foundGSTIN
                    Exit Function

                End If

            Next columnNumber

        Next rowNumber

    Next sheetInfo

End Function

Private Function G2B_ExtractGSTIN( _
    ByVal inputText As String) As String

    Dim expression As Object
    Dim matches As Object
    Dim possibleGSTIN As String

    If Len(inputText) = 0 Then Exit Function

    Set expression = CreateObject("VBScript.RegExp")

    expression.Global = True
    expression.IgnoreCase = True
    expression.Pattern = "[0-9]{2}[A-Z0-9]{13}"

    Set matches = expression.Execute( _
        UCase$(inputText))

    If matches.Count = 0 Then Exit Function

    possibleGSTIN = _
        G2B_NormalizeGSTIN(matches(0).value)

    If Len(possibleGSTIN) = 15 Then
        G2B_ExtractGSTIN = possibleGSTIN
    End If

End Function

Private Function G2B_StateName( _
    ByVal stateCode As String) As String

    Select Case stateCode

        Case "01": G2B_StateName = "Jammu and Kashmir"
        Case "02": G2B_StateName = "Himachal Pradesh"
        Case "03": G2B_StateName = "Punjab"
        Case "04": G2B_StateName = "Chandigarh"
        Case "05": G2B_StateName = "Uttarakhand"
        Case "06": G2B_StateName = "Haryana"
        Case "07": G2B_StateName = "Delhi"
        Case "08": G2B_StateName = "Rajasthan"
        Case "09": G2B_StateName = "Uttar Pradesh"
        Case "10": G2B_StateName = "Bihar"
        Case "11": G2B_StateName = "Sikkim"
        Case "12": G2B_StateName = "Arunachal Pradesh"
        Case "13": G2B_StateName = "Nagaland"
        Case "14": G2B_StateName = "Manipur"
        Case "15": G2B_StateName = "Mizoram"
        Case "16": G2B_StateName = "Tripura"
        Case "17": G2B_StateName = "Meghalaya"
        Case "18": G2B_StateName = "Assam"
        Case "19": G2B_StateName = "West Bengal"
        Case "20": G2B_StateName = "Jharkhand"
        Case "21": G2B_StateName = "Odisha"
        Case "22": G2B_StateName = "Chhattisgarh"
        Case "23": G2B_StateName = "Madhya Pradesh"
        Case "24": G2B_StateName = "Gujarat"

        Case "26"
            G2B_StateName = _
                "Dadra and Nagar Haveli and Daman and Diu"

        Case "27": G2B_StateName = "Maharashtra"
        Case "29": G2B_StateName = "Karnataka"
        Case "30": G2B_StateName = "Goa"
        Case "31": G2B_StateName = "Lakshadweep"
        Case "32": G2B_StateName = "Kerala"
        Case "33": G2B_StateName = "Tamil Nadu"
        Case "34": G2B_StateName = "Puducherry"

        Case "35"
            G2B_StateName = _
                "Andaman and Nicobar Islands"

        Case "36": G2B_StateName = "Telangana"
        Case "37": G2B_StateName = "Andhra Pradesh"
        Case "38": G2B_StateName = "Ladakh"
        Case "97": G2B_StateName = "Other Territory"
        Case "99": G2B_StateName = "Centre Jurisdiction"

    End Select

End Function

'==========================================================
' INVOICE TYPE AND SIGN
'==========================================================
Private Function G2B_NormalizeNoteType( _
    ByVal rawType As String, _
    ByRef signMultiplier As Double, _
    ByRef signKnown As Boolean) As String

    Dim typeKey As String

    typeKey = G2B_CanonicalText(rawType)

    Select Case typeKey

        Case "C", "CR", "CN", _
             "CREDIT", "CREDITNOTE"

            G2B_NormalizeNoteType = "Credit Note"
            signMultiplier = -1
            signKnown = True

        Case "D", "DR", "DN", _
             "DEBIT", "DEBITNOTE"

            G2B_NormalizeNoteType = "Debit Note"
            signMultiplier = 1
            signKnown = True

        Case Else

            G2B_NormalizeNoteType = _
                "Unclassified Note"

            signMultiplier = 0
            signKnown = False

    End Select

End Function

Private Function G2B_NormalizeRCM( _
    ByVal rawValue As String) As String

    Select Case G2B_CanonicalText(rawValue)

        Case "YES", "Y", "TRUE", "1"
            G2B_NormalizeRCM = "Yes"

        Case "NO", "N", "FALSE", "0"
            G2B_NormalizeRCM = "No"

        Case Else

            If Len(Trim$(rawValue)) = 0 Then
                G2B_NormalizeRCM = "Not stated"
            Else
                G2B_NormalizeRCM = rawValue
            End If

    End Select

End Function

'==========================================================
' ARRAY VALUE HELPERS
'==========================================================
Private Function G2B_ArrayText( _
    ByRef sourceData As Variant, _
    ByVal rowNumber As Long, _
    ByVal columnNumber As Long) As String

    If columnNumber <= 0 Then Exit Function

    G2B_ArrayText = _
        G2B_Text( _
            sourceData( _
                rowNumber, _
                columnNumber))

End Function

Private Function G2B_ArrayNumber( _
    ByRef sourceData As Variant, _
    ByVal rowNumber As Long, _
    ByVal columnNumber As Long) As Double

    If columnNumber <= 0 Then Exit Function

    G2B_ArrayNumber = _
        G2B_Number( _
            sourceData( _
                rowNumber, _
                columnNumber))

End Function

Private Function G2B_ArrayDate( _
    ByRef sourceData As Variant, _
    ByVal rowNumber As Long, _
    ByVal columnNumber As Long) As Variant

    If columnNumber <= 0 Then
        G2B_ArrayDate = Empty
        Exit Function
    End If

    G2B_ArrayDate = _
        G2B_DateValue( _
            sourceData( _
                rowNumber, _
                columnNumber))

End Function

'==========================================================
' TEXT, NUMBER AND DATE HELPERS
'==========================================================
Private Function G2B_Text( _
    ByVal inputValue As Variant) As String

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    G2B_Text = Trim$(CStr(inputValue))

End Function

Private Function G2B_Number( _
    ByVal inputValue As Variant) As Double

    Dim numberText As String
    Dim negativeValue As Boolean

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    If IsNumeric(inputValue) Then

        G2B_Number = CDbl(inputValue)
        Exit Function

    End If

    numberText = Trim$(CStr(inputValue))

    If Len(numberText) = 0 Or _
       numberText = "-" Then

        Exit Function

    End If

    negativeValue = _
        Left$(numberText, 1) = "(" And _
        Right$(numberText, 1) = ")"

    numberText = Replace(numberText, ",", "")
    numberText = Replace(numberText, ChrW(8377), "")
    numberText = Replace(numberText, ChrW(160), "")

    numberText = Replace( _
        numberText, _
        "INR", _
        "", _
        1, -1, vbTextCompare)

    numberText = Replace(numberText, "(", "")
    numberText = Replace(numberText, ")", "")
    numberText = Trim$(numberText)

    If IsNumeric(numberText) Then

        G2B_Number = CDbl(numberText)

        If negativeValue Then
            G2B_Number = -Abs(G2B_Number)
        End If

    End If

End Function

Private Function G2B_DateValue( _
    ByVal inputValue As Variant) As Variant

    Dim dateText As String
    Dim dateParts As Variant

    Dim dayNumber As Long
    Dim monthNumber As Long
    Dim yearNumber As Long

    On Error GoTo KeepOriginal

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        G2B_DateValue = Empty
        Exit Function

    End If

    If VarType(inputValue) = vbDate Then

        G2B_DateValue = CDate(inputValue)
        Exit Function

    End If

    If IsNumeric(inputValue) Then

        If CDbl(inputValue) > 20000 And _
           CDbl(inputValue) < 100000 Then

            G2B_DateValue = CDate(inputValue)
            Exit Function

        End If

    End If

    dateText = Trim$(CStr(inputValue))

    If Len(dateText) = 0 Then

        G2B_DateValue = Empty
        Exit Function

    End If

    dateText = Replace(dateText, ".", "/")
    dateText = Replace(dateText, "-", "/")
    dateText = Replace(dateText, "\", "/")

    dateParts = Split(dateText, "/")

    If UBound(dateParts) = 2 Then

        If IsNumeric(dateParts(0)) And _
           IsNumeric(dateParts(1)) And _
           IsNumeric(dateParts(2)) Then

            If Len(dateParts(0)) = 4 Then

                yearNumber = CLng(dateParts(0))
                monthNumber = CLng(dateParts(1))
                dayNumber = CLng(dateParts(2))

            Else

                dayNumber = CLng(dateParts(0))
                monthNumber = CLng(dateParts(1))
                yearNumber = CLng(dateParts(2))

            End If

            G2B_DateValue = DateSerial( _
                yearNumber, _
                monthNumber, _
                dayNumber)

            Exit Function

        End If

    End If

    If IsDate(dateText) Then

        G2B_DateValue = CDate(dateText)
        Exit Function

    End If

KeepOriginal:

    G2B_DateValue = inputValue

End Function

Private Function G2B_NormalizeGSTIN( _
    ByVal inputValue As String) As String

    G2B_NormalizeGSTIN = _
        G2B_CanonicalText(inputValue)

End Function

Private Function G2B_CanonicalText( _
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

        currentCharacter = Mid$( _
            sourceText, _
            characterNumber, _
            1)

        If currentCharacter Like "[A-Z0-9]" Then
            result = result & currentCharacter
        End If

    Next characterNumber

    G2B_CanonicalText = result

End Function

'==========================================================
' WORKBOOK HELPERS
'==========================================================
Private Function G2B_TrySheet( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Worksheet

    On Error Resume Next
    Set G2B_TrySheet = wb.Worksheets(sheetName)
    On Error GoTo 0

End Function

Private Sub G2B_DeleteSheetIfExists( _
    ByVal wb As Workbook, _
    ByVal sheetName As String)

    Dim ws As Worksheet

    Set ws = G2B_TrySheet(wb, sheetName)

    If Not ws Is Nothing Then
        ws.Delete
    End If

End Sub

Private Function G2B_LastUsedRow( _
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
        G2B_LastUsedRow = 1
    Else
        G2B_LastUsedRow = foundCell.Row
    End If

End Function

Private Function G2B_LastUsedColumn( _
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
        G2B_LastUsedColumn = 1
    Else
        G2B_LastUsedColumn = foundCell.Column
    End If

End Function
