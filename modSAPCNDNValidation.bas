Attribute VB_Name = "modSAPCNDNValidation"
Option Explicit

Public Sub SAP_Validate_CN_DN_Register()

    Const OUTPUT_SHEET As String = "Reconciliation"

    Dim filePath As Variant
    Dim wbSAP As Workbook
    Dim wsSAP As Worksheet
    Dim wsOut As Worksheet

    Dim dictFull As Object
    Dim dictLoose As Object
    Dim dictName As Object

    Dim data As Variant
    Dim lastSAPRow As Long
    Dim lastSAPCol As Long
    Dim lastOutRow As Long

    Dim colType As Long
    Dim colVendorRef As Long
    Dim colNoteNo As Long
    Dim colRefNo As Long
    Dim colSupplier1 As Long
    Dim colSupplier2 As Long
    Dim colSupplier3 As Long
    Dim colSupplierName As Long
    Dim colRecipient As Long

    Dim colSection As Long
    Dim colSelfGSTIN As Long
    Dim colSupplierBOA As Long
    Dim colSupplierGSTN As Long
    Dim colVendorBOA As Long
    Dim colVendorGSTN As Long
    Dim colDocumentBOA As Long
    Dim colDocumentGSTN As Long
    Dim colDocumentType As Long
    Dim colTreatment As Long

    Dim arrSection As Variant
    Dim arrSelfGSTIN As Variant
    Dim arrSupplierBOA As Variant
    Dim arrSupplierGSTN As Variant
    Dim arrVendorBOA As Variant
    Dim arrVendorGSTN As Variant
    Dim arrDocumentBOA As Variant
    Dim arrDocumentGSTN As Variant
    Dim arrDocumentType As Variant
    Dim output() As Variant

    Dim registerType As String
    Dim tcsType As String
    Dim sourceRows As String
    Dim matchBasis As String
    Dim evidence As String
    Dim sectionName As String

    Dim suppliers As Variant
    Dim documents As Variant
    Dim sourceFields As Variant

    Dim recipientKey As String
    Dim supplierKey As String
    Dim documentKey As String
    Dim supplierNameKey As String

    Dim r As Long
    Dim i As Long
    Dim s As Long
    Dim d As Long

    Dim found As Boolean
    Dim checkedCount As Long
    Dim confirmedCount As Long
    Dim correctedCount As Long
    Dim notFoundCount As Long
    Dim ambiguousCount As Long

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim settingsChanged As Boolean
    Dim errorMessage As String
    Dim cellText As String
    Dim treatmentHeader As String
    Dim auditSheetName As String
    Dim refreshWarning As String

    On Error GoTo ErrorHandler

    filePath = Application.GetOpenFilename( _
        FileFilter:="Excel/CSV Files (*.xlsx;*.xlsm;*.xls;*.csv)," & _
                    "*.xlsx;*.xlsm;*.xls;*.csv", _
        Title:="Select SAP Credit / Debit Note Register")

    If VarType(filePath) = vbBoolean Then
        If filePath = False Then Exit Sub
    End If

    If StrComp(CStr(filePath), ThisWorkbook.FullName, vbTextCompare) = 0 Then
        MsgBox "Please select the SAP credit/debit note register, not this reconciliation workbook.", _
               vbExclamation
        Exit Sub
    End If

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Opening SAP credit/debit note register..."
    settingsChanged = True

    Set wbSAP = Workbooks.Open( _
        fileName:=CStr(filePath), _
        UpdateLinks:=0, _
        ReadOnly:=True, _
        AddToMru:=False)

    Set wsSAP = SAP_FindRegisterSheet(wbSAP)

    If wsSAP Is Nothing Then
        Err.Raise vbObjectError + 7101, , _
            "The selected workbook does not contain a GSTR2_Credit_Debit_Note register."
    End If

    'The register is cached with a private helper after layout validation.

    colType = SAP_FindHeaderColumn(wsSAP, _
        Array("Type_Credit_or_Debit", "Type Credit or Debit", "Credit Debit Type"))

    colVendorRef = SAP_FindHeaderColumn(wsSAP, _
        Array("Vendor_Ref_No", "Vendor Ref No", "Vendor Reference Number"))

    colNoteNo = SAP_FindHeaderColumn(wsSAP, _
        Array("CreditDebitNote_Number", "Credit Debit Note Number", _
              "Credit/Debit Note Number"))

    colRefNo = SAP_FindHeaderColumn(wsSAP, _
        Array("Ref_No", "Reference No", "Ref No"))

    colSupplier1 = SAP_FindHeaderColumn(wsSAP, _
        Array("Supplier_Shipping/Billing_GSTIN", _
              "Supplier Shipping Billing GSTIN"))

    colSupplier2 = SAP_FindHeaderColumn(wsSAP, _
        Array("Supplier_Bill_To_GSTIN", "Supplier Bill To GSTIN"))

    colSupplier3 = SAP_FindHeaderColumn(wsSAP, _
        Array("Original_Supplier_GSTIN", "Original Supplier GSTIN"))

    colSupplierName = SAP_FindHeaderColumn(wsSAP, _
        Array("Supplier_Name", "Supplier Name", "Vendor Name"))

    colRecipient = SAP_FindHeaderColumn(wsSAP, _
        Array("Recipient_GSTIN", "Recipient GSTIN"))

    If colType = 0 Then
        Err.Raise vbObjectError + 7102, , _
            "SAP column Type_Credit_or_Debit was not found."
    End If

    If colVendorRef = 0 And colNoteNo = 0 And colRefNo = 0 Then
        Err.Raise vbObjectError + 7103, , _
            "No SAP credit/debit note number column was found."
    End If

    If colSupplier1 = 0 And colSupplier2 = 0 And _
       colSupplier3 = 0 And colSupplierName = 0 Then

        Err.Raise vbObjectError + 7104, , _
            "No supplier GSTIN or supplier name column was found."
    End If

    lastSAPRow = SAP_LastUsedRow(wsSAP)
    lastSAPCol = SAP_LastUsedColumn(wsSAP)

    If lastSAPRow < 2 Then
        Err.Raise vbObjectError + 7105, , _
            "The selected SAP register does not contain any data rows."
    End If

    data = wsSAP.Range( _
        wsSAP.Cells(1, 1), _
        wsSAP.Cells(lastSAPRow, lastSAPCol)).Value2

    Set dictFull = CreateObject("Scripting.Dictionary")
    Set dictLoose = CreateObject("Scripting.Dictionary")
    Set dictName = CreateObject("Scripting.Dictionary")

    dictFull.CompareMode = vbTextCompare
    dictLoose.CompareMode = vbTextCompare
    dictName.CompareMode = vbTextCompare

    Application.StatusBar = "Indexing SAP register..."

    For r = 2 To lastSAPRow

        registerType = SAP_RegisterType( _
            SAP_DataText(data, r, colType))

        If registerType <> vbNullString Then

            recipientKey = SAP_Normalize( _
                SAP_DataText(data, r, colRecipient))

            suppliers = Array( _
                SAP_DataText(data, r, colSupplier1), _
                SAP_DataText(data, r, colSupplier2), _
                SAP_DataText(data, r, colSupplier3))

            documents = Array( _
                SAP_DataText(data, r, colVendorRef), _
                SAP_DataText(data, r, colNoteNo), _
                SAP_DataText(data, r, colRefNo))

            sourceFields = Array( _
                "Vendor_Ref_No", _
                "CreditDebitNote_Number", _
                "Ref_No")

            supplierNameKey = SAP_Normalize( _
                SAP_DataText(data, r, colSupplierName))

            For d = LBound(documents) To UBound(documents)

                documentKey = SAP_Normalize(documents(d))

                If documentKey <> vbNullString Then

                    For s = LBound(suppliers) To UBound(suppliers)

                        supplierKey = SAP_Normalize(suppliers(s))

                        If supplierKey <> vbNullString Then

                            If recipientKey <> vbNullString Then
                                SAP_AddRecord dictFull, _
                                    recipientKey & "|" & supplierKey & "|" & documentKey, _
                                    registerType, r, recipientKey, _
                                    CStr(sourceFields(d)), False
                            End If

                            SAP_AddRecord dictLoose, _
                                supplierKey & "|" & documentKey, _
                                registerType, r, recipientKey, _
                                CStr(sourceFields(d)), True

                        End If
                    Next s

                    If supplierNameKey <> vbNullString Then
                        SAP_AddRecord dictName, _
                            supplierNameKey & "|" & documentKey, _
                            registerType, r, recipientKey, _
                            CStr(sourceFields(d)), True
                    End If

                End If
            Next d
        End If
    Next r

    Set wsOut = ThisWorkbook.Worksheets(OUTPUT_SHEET)

    'AK remains the fixed output column; accept both established captions.
    colTreatment = 37
    treatmentHeader = SAP_Text(wsOut.Cells(1, colTreatment).Value2)
    If Len(treatmentHeader) = 0 Then treatmentHeader = "BOA Register Treatment"
    If SAP_Normalize(treatmentHeader) <> SAP_Normalize("BOA Register Treatment") And _
       SAP_Normalize(treatmentHeader) <> SAP_Normalize("SAP CN/DN Validation") Then
        Err.Raise vbObjectError + 7108, , _
            "AK contains an unrelated heading ('" & treatmentHeader & _
            "'). This validator writes only to AK; no columns will be moved."
    End If

    colSection = SAP_FindHeaderColumn(wsOut, Array("Section"))
    colSelfGSTIN = SAP_FindHeaderColumn(wsOut, Array("Self GSTIN"))

    colSupplierBOA = SAP_FindHeaderColumn(wsOut, _
        Array("Supplier GSTIN - BOA", "Supplier GSTIN - SAP"))

    colSupplierGSTN = SAP_FindHeaderColumn(wsOut, _
        Array("Supplier GSTIN - GSTN", "Supplier GSTIN - GSTR-2B"))

    colVendorBOA = SAP_FindHeaderColumn(wsOut, _
        Array("Vendor - BOA", "Vendor - SAP"))

    colVendorGSTN = SAP_FindHeaderColumn(wsOut, _
        Array("Vendor - GSTN", "Vendor - GSTR-2B"))

    colDocumentBOA = SAP_FindHeaderColumn(wsOut, _
        Array("Document No - BOA", "Document No - SAP"))

    colDocumentGSTN = SAP_FindHeaderColumn(wsOut, _
        Array("Document No - GSTN", "Document No - GSTR-2B"))

    colDocumentType = SAP_FindHeaderColumn(wsOut, _
        Array("Document Type"))

    If colSection = 0 Or colSelfGSTIN = 0 Or _
       colSupplierBOA = 0 Or colSupplierGSTN = 0 Or _
       colDocumentBOA = 0 Or colDocumentGSTN = 0 Or _
       colDocumentType = 0 Then

        Err.Raise vbObjectError + 7106, , _
            "Required columns are missing from the Reconciliation sheet."
    End If

    lastOutRow = wsOut.Cells(wsOut.rows.Count, "A").End(xlUp).Row

    If lastOutRow < 2 Then
        Err.Raise vbObjectError + 7107, , _
            "The Reconciliation sheet does not contain output records."
    End If

    Application.StatusBar = "Comparing TCS iON notes with SAP books..."

    arrSection = SAP_ReadOutputColumn(wsOut, colSection, lastOutRow)

    arrSelfGSTIN = SAP_ReadOutputColumn(wsOut, colSelfGSTIN, lastOutRow)

    arrSupplierBOA = SAP_ReadOutputColumn(wsOut, colSupplierBOA, lastOutRow)

    arrSupplierGSTN = SAP_ReadOutputColumn(wsOut, colSupplierGSTN, lastOutRow)

    arrVendorBOA = SAP_ReadOutputColumn(wsOut, colVendorBOA, lastOutRow)

    arrVendorGSTN = SAP_ReadOutputColumn(wsOut, colVendorGSTN, lastOutRow)

    arrDocumentBOA = SAP_ReadOutputColumn(wsOut, colDocumentBOA, lastOutRow)

    arrDocumentGSTN = SAP_ReadOutputColumn(wsOut, colDocumentGSTN, lastOutRow)

    arrDocumentType = SAP_ReadOutputColumn(wsOut, colDocumentType, lastOutRow)

    auditSheetName = SAP_CacheRegister(wsSAP)
    ReDim output(1 To lastOutRow - 1, 1 To 1)

    For i = 1 To lastOutRow - 1

        sectionName = UCase$(Trim$(SAP_Text(arrSection(i, 1))))
        tcsType = SAP_TCSNoteType(arrDocumentType(i, 1))

        If Left$(sectionName, 3) = "CDN" Or _
           tcsType = "CN" Or tcsType = "DN" Then

            checkedCount = checkedCount + 1
            registerType = vbNullString
            sourceRows = vbNullString
            matchBasis = vbNullString

            found = SAP_FindMatch( _
                dictFull, dictLoose, dictName, _
                SAP_Text(arrSelfGSTIN(i, 1)), _
                SAP_Text(arrSupplierBOA(i, 1)), _
                SAP_Text(arrSupplierGSTN(i, 1)), _
                SAP_Text(arrVendorBOA(i, 1)), _
                SAP_Text(arrVendorGSTN(i, 1)), _
                SAP_Text(arrDocumentBOA(i, 1)), _
                SAP_Text(arrDocumentGSTN(i, 1)), _
                registerType, sourceRows, matchBasis)

            If found Then

                evidence = " | " & matchBasis & _
                           " | SAP row(s): " & sourceRows & " | Local evidence: " & auditSheetName

                If registerType = "AMBIGUOUS" Then

                    output(i, 1) = _
                        "AMBIGUOUS BOA MATCH - Manual review required" & evidence

                    ambiguousCount = ambiguousCount + 1

                ElseIf tcsType = vbNullString Then

                    output(i, 1) = _
                        "BOA CONFIRMS " & registerType & _
                        " - Treat as " & registerType & _
                        " | TCS type not available" & evidence

                    confirmedCount = confirmedCount + 1

                ElseIf tcsType = registerType Then

                    output(i, 1) = _
                        "CONFIRMED " & registerType & _
                        " - Treat as " & registerType & evidence

                    confirmedCount = confirmedCount + 1

                Else

                    output(i, 1) = _
                        "TCS ERROR: TCS shows " & tcsType & _
                        "; BOA confirms " & registerType & _
                        " - Treat as " & registerType & evidence

                    correctedCount = correctedCount + 1

                End If

            Else

                output(i, 1) = _
                    "NOT FOUND IN SAP BOA REGISTER - Review note number and GSTIN"

                notFoundCount = notFoundCount + 1

            End If
        Else
            output(i, 1) = vbNullString
        End If
    Next i

    With wsOut.Range( _
        wsOut.Cells(2, colTreatment), _
        wsOut.Cells(lastOutRow, colTreatment))

        .ClearContents
        .Interior.Pattern = xlNone
        .Font.Color = RGB(0, 0, 0)
        .numberFormat = "General"
        .value = output
        .WrapText = True
    End With

    With wsOut.Cells(1, colTreatment)
        .value = treatmentHeader
        .Interior.Color = RGB(29, 35, 48)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .WrapText = True
    End With

    wsOut.Columns(colTreatment).columnWidth = 48

    For r = 2 To lastOutRow

        cellText = SAP_Text(wsOut.Cells(r, colTreatment).Value2)

        With wsOut.Cells(r, colTreatment)

            If InStr(1, cellText, "TCS ERROR:", vbTextCompare) = 1 Then
                .Interior.Color = RGB(255, 199, 206)
                .Font.Color = RGB(192, 0, 0)
                .Font.Bold = True

            ElseIf InStr(1, cellText, "CONFIRMED", vbTextCompare) = 1 Or _
                   InStr(1, cellText, "BOA CONFIRMS", vbTextCompare) = 1 Then
                .Interior.Color = RGB(198, 239, 206)
                .Font.Color = RGB(0, 97, 0)

            ElseIf InStr(1, cellText, "NOT FOUND", vbTextCompare) = 1 Then
                .Interior.Color = RGB(255, 242, 204)
                .Font.Color = RGB(127, 96, 0)

            ElseIf InStr(1, cellText, "AMBIGUOUS", vbTextCompare) = 1 Then
                .Interior.Color = RGB(244, 176, 132)
                .Font.Color = RGB(156, 87, 0)
                .Font.Bold = True
            End If
        End With
    Next r

    'Refresh the Wrong Classification bridge while calculation mode is manual.
    refreshWarning = SAP_TryDashboardRefresh()

    wbSAP.Close SaveChanges:=False
    Set wbSAP = Nothing

    Application.Calculation = oldCalculation
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEnableEvents
    Application.StatusBar = False

    MsgBox _
        "SAP BOA credit/debit note validation completed." & vbCrLf & vbCrLf & _
        "Notes checked: " & Format$(checkedCount, "#,##0") & vbCrLf & _
        "Confirmed: " & Format$(confirmedCount, "#,##0") & vbCrLf & _
        "TCS classification errors: " & Format$(correctedCount, "#,##0") & vbCrLf & _
        "Not found: " & Format$(notFoundCount, "#,##0") & vbCrLf & _
        "Ambiguous: " & Format$(ambiguousCount, "#,##0") & vbCrLf & _
        "Evidence sheet: " & auditSheetName & refreshWarning, _
        vbInformation, "SAP BOA Note Validation"

    Exit Sub

ErrorHandler:

    errorMessage = Err.Description

    On Error Resume Next

    If Not wbSAP Is Nothing Then
        wbSAP.Close SaveChanges:=False
    End If

    If settingsChanged Then
        Application.Calculation = oldCalculation
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEnableEvents
    End If

    Application.StatusBar = False

    MsgBox "SAP BOA validation could not be completed." & vbCrLf & _
           errorMessage, vbCritical, "SAP BOA Note Validation"

End Sub

Private Function SAP_FindRegisterSheet(ByVal wb As Workbook) As Worksheet

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets("GSTR2_Credit_Debit_Note")
    On Error GoTo 0

    If Not ws Is Nothing Then
        Set SAP_FindRegisterSheet = ws
        Exit Function
    End If

    For Each ws In wb.Worksheets

        If SAP_FindHeaderColumn(ws, _
            Array("Type_Credit_or_Debit", "Type Credit or Debit", "Credit Debit Type")) > 0 And _
           (SAP_FindHeaderColumn(ws, Array("Vendor_Ref_No", "Vendor Ref No", "Vendor Reference Number")) > 0 Or _
            SAP_FindHeaderColumn(ws, Array("CreditDebitNote_Number", "Credit Debit Note Number", _
                "Credit/Debit Note Number")) > 0 Or _
            SAP_FindHeaderColumn(ws, Array("Ref_No", "Reference No", "Ref No")) > 0) Then

            Set SAP_FindRegisterSheet = ws
            Exit Function
        End If
    Next ws

End Function

Private Function SAP_FindHeaderColumn( _
    ByVal ws As Worksheet, _
    ByVal aliases As Variant) As Long

    Dim lastCol As Long
    Dim col As Long
    Dim item As Variant
    Dim headerKey As String

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    For col = 1 To lastCol

        headerKey = SAP_Normalize(ws.Cells(1, col).Value2)

        If headerKey <> vbNullString Then

            For Each item In aliases

                If headerKey = SAP_Normalize(item) Then
                    SAP_FindHeaderColumn = col
                    Exit Function
                End If
            Next item
        End If
    Next col

End Function

Private Function SAP_LastUsedRow(ByVal ws As Worksheet) As Long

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
        SAP_LastUsedRow = 1
    Else
        SAP_LastUsedRow = foundCell.Row
    End If

End Function

Private Function SAP_LastUsedColumn(ByVal ws As Worksheet) As Long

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
        SAP_LastUsedColumn = 1
    Else
        SAP_LastUsedColumn = foundCell.Column
    End If

End Function

Private Function SAP_DataText( _
    ByRef data As Variant, _
    ByVal rowNumber As Long, _
    ByVal columnNumber As Long) As String

    If columnNumber <= 0 Then Exit Function

    SAP_DataText = SAP_Text(data(rowNumber, columnNumber))

End Function

Private Function SAP_Text(ByVal value As Variant) As String

    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then
        SAP_Text = vbNullString
    Else
        SAP_Text = Trim$(CStr(value))
    End If

End Function

Private Function SAP_Normalize(ByVal value As Variant) As String

    Dim textValue As String
    Dim characterValue As String
    Dim result As String
    Dim i As Long

    textValue = UCase$(SAP_Text(value))

    For i = 1 To Len(textValue)

        characterValue = Mid$(textValue, i, 1)

        If characterValue Like "[A-Z0-9]" Then
            result = result & characterValue
        End If
    Next i

    SAP_Normalize = result

End Function

Private Function SAP_RegisterType(ByVal value As Variant) As String

    Dim noteType As String

    noteType = SAP_Normalize(value)

    Select Case noteType

        Case "C", "CR", "CN", "CREDIT", "CREDITNOTE"
            SAP_RegisterType = "CN"

        Case "D", "DR", "DN", "DEBIT", "DEBITNOTE"
            SAP_RegisterType = "DN"

        Case Else

            If InStr(1, noteType, "CREDIT", vbTextCompare) > 0 And _
               InStr(1, noteType, "DEBIT", vbTextCompare) = 0 Then

                SAP_RegisterType = "CN"

            ElseIf InStr(1, noteType, "DEBIT", vbTextCompare) > 0 And _
                   InStr(1, noteType, "CREDIT", vbTextCompare) = 0 Then

                SAP_RegisterType = "DN"
            End If
    End Select

End Function

Private Function SAP_TCSNoteType(ByVal value As Variant) As String

    Dim noteType As String

    noteType = UCase$(SAP_Text(value))

    If InStr(1, noteType, "CN/DN", vbTextCompare) > 0 Or _
       InStr(1, noteType, "DN/CN", vbTextCompare) > 0 Then
        Exit Function
    End If

    Select Case SAP_Normalize(noteType)

        Case "C", "CR", "CN", "CREDIT", "CREDITNOTE"
            SAP_TCSNoteType = "CN"

        Case "D", "DR", "DN", "DEBIT", "DEBITNOTE"
            SAP_TCSNoteType = "DN"
    End Select

End Function

Private Sub SAP_AddRecord( _
    ByVal dictionary As Object, _
    ByVal recordKey As String, _
    ByVal noteType As String, _
    ByVal sourceRow As Long, _
    ByVal recipientGSTIN As String, _
    ByVal sourceField As String, _
    ByVal checkRecipientConflict As Boolean)

    Dim record As Variant
    Dim rowList As String

    If recordKey = vbNullString Then Exit Sub

    If dictionary.Exists(recordKey) Then

        record = dictionary(recordKey)

        If CStr(record(0)) <> noteType Then
            record(0) = "AMBIGUOUS"
        End If

        rowList = CStr(record(1))

        If InStr(1, "," & rowList & ",", _
            "," & CStr(sourceRow) & ",", vbTextCompare) = 0 Then

            record(1) = rowList & "," & CStr(sourceRow)
        End If

        If checkRecipientConflict Then

            If CStr(record(2)) = vbNullString And _
               recipientGSTIN <> vbNullString Then

                record(2) = recipientGSTIN

            ElseIf CStr(record(2)) <> vbNullString And _
                   recipientGSTIN <> vbNullString And _
                   CStr(record(2)) <> recipientGSTIN Then

                record(3) = True
            End If
        End If

        dictionary(recordKey) = record

    Else

        dictionary.Add recordKey, _
            Array(noteType, CStr(sourceRow), recipientGSTIN, _
                  False, sourceField)
    End If

End Sub

Private Function SAP_FindMatch( _
    ByVal dictFull As Object, _
    ByVal dictLoose As Object, _
    ByVal dictName As Object, _
    ByVal selfGSTIN As String, _
    ByVal supplierBOA As String, _
    ByVal supplierGSTN As String, _
    ByVal vendorBOA As String, _
    ByVal vendorGstn As String, _
    ByVal documentBOA As String, _
    ByVal documentGSTN As String, _
    ByRef registerType As String, _
    ByRef sourceRows As String, _
    ByRef matchBasis As String) As Boolean

    Dim suppliers As Variant
    Dim vendors As Variant
    Dim documents As Variant
    Dim selfKey As String
    Dim supplierKey As String
    Dim vendorKey As String
    Dim documentKey As String
    Dim lookupKey As String
    Dim record As Variant
    Dim s As Long
    Dim d As Long

    selfKey = SAP_Normalize(selfGSTIN)

    suppliers = Array( _
        SAP_Normalize(supplierBOA), _
        SAP_Normalize(supplierGSTN))

    vendors = Array( _
        SAP_Normalize(vendorBOA), _
        SAP_Normalize(vendorGstn))

    documents = Array( _
        SAP_Normalize(documentBOA), _
        SAP_Normalize(documentGSTN))

    'Exact: self GSTIN + supplier GSTIN + note number
    If selfKey <> vbNullString Then

        For d = LBound(documents) To UBound(documents)

            documentKey = CStr(documents(d))

            If documentKey <> vbNullString Then

                For s = LBound(suppliers) To UBound(suppliers)

                    supplierKey = CStr(suppliers(s))

                    If supplierKey <> vbNullString Then

                        lookupKey = selfKey & "|" & _
                                    supplierKey & "|" & documentKey

                        If dictFull.Exists(lookupKey) Then

                            record = dictFull(lookupKey)

                            registerType = CStr(record(0))
                            sourceRows = CStr(record(1))
                            matchBasis = _
                                "Exact self/supplier GSTIN and note via " & _
                                CStr(record(4))

                            SAP_FindMatch = True
                            Exit Function
                        End If
                    End If
                Next s
            End If
        Next d
    End If

    'Fallback: supplier GSTIN + note number, only if unique
    For d = LBound(documents) To UBound(documents)

        documentKey = CStr(documents(d))

        If documentKey <> vbNullString Then

            For s = LBound(suppliers) To UBound(suppliers)

                supplierKey = CStr(suppliers(s))

                If supplierKey <> vbNullString Then

                    lookupKey = supplierKey & "|" & documentKey

                    If dictLoose.Exists(lookupKey) Then

                        record = dictLoose(lookupKey)

                        registerType = CStr(record(0))

                        If CBool(record(3)) Then registerType = "AMBIGUOUS"
                        If Len(selfKey) > 0 And Len(CStr(record(2))) > 0 Then
                            If selfKey <> CStr(record(2)) Then registerType = "AMBIGUOUS"
                        End If

                        sourceRows = CStr(record(1))
                        matchBasis = _
                            "Unique supplier GSTIN and note fallback via " & _
                            CStr(record(4))

                        SAP_FindMatch = True
                        Exit Function
                    End If
                End If
            Next s
        End If
    Next d

    'Last fallback for BOS/no-GSTIN notes: supplier name + note
    For d = LBound(documents) To UBound(documents)

        documentKey = CStr(documents(d))

        If documentKey <> vbNullString Then

            For s = LBound(vendors) To UBound(vendors)

                vendorKey = CStr(vendors(s))

                If vendorKey <> vbNullString Then

                    lookupKey = vendorKey & "|" & documentKey

                    If dictName.Exists(lookupKey) Then

                        record = dictName(lookupKey)

                        registerType = CStr(record(0))

                        If CBool(record(3)) Then registerType = "AMBIGUOUS"
                        If Len(selfKey) > 0 And Len(CStr(record(2))) > 0 Then
                            If selfKey <> CStr(record(2)) Then registerType = "AMBIGUOUS"
                        End If

                        sourceRows = CStr(record(1))
                        matchBasis = _
                            "Supplier-name and note fallback via " & _
                            CStr(record(4))

                        SAP_FindMatch = True
                        Exit Function
                    End If
                End If
            Next s
        End If
    Next d

End Function



'Private helpers make this module independent of the source-import module.
Private Function SAP_ReadOutputColumn(ByVal ws As Worksheet, ByVal columnNumber As Long, _
    ByVal lastRow As Long) As Variant
    Dim blankValues() As Variant, oneValue(1 To 1, 1 To 1) As Variant
    If columnNumber = 0 Then
        'Vendor-name columns are optional when GSTIN keys are available.
        ReDim blankValues(1 To lastRow - 1, 1 To 1)
        SAP_ReadOutputColumn = blankValues
    ElseIf lastRow = 2 Then
        'One-cell Range.Value2 is scalar; callers require a 2-D array.
        oneValue(1, 1) = ws.Cells(2, columnNumber).Value2
        SAP_ReadOutputColumn = oneValue
    Else
        SAP_ReadOutputColumn = ws.Range(ws.Cells(2, columnNumber), ws.Cells(lastRow, columnNumber)).Value2
    End If
End Function

Private Function SAP_CacheRegister(ByVal source As Worksheet) As String
    Dim target As Worksheet, name As String, suffix As Long, existing As Worksheet
    Dim nRows As Long, nCols As Long
    name = "SAP CNDN Evidence"
    suffix = 1
    Do
        Set existing = Nothing
        On Error Resume Next
        Set existing = ThisWorkbook.Worksheets(name)
        On Error GoTo 0
        If existing Is Nothing Then Exit Do
        suffix = suffix + 1
        name = "SAP CNDN Evidence " & CStr(suffix)
    Loop
    nRows = SAP_LastUsedRow(source): nCols = SAP_LastUsedColumn(source)
    Set target = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    target.name = name
    target.Cells(1, 1).Resize(nRows, nCols).Value2 = source.Cells(1, 1).Resize(nRows, nCols).Value2
    'Existing sheets are never overwritten; evidence row numbers match the source.
    target.Cells(1, 1).AddComment "Source: " & source.Parent.FullName & _
        " | Sheet: " & source.name & " | Captured: " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    SAP_CacheRegister = name
End Function

Private Function SAP_TryDashboardRefresh() As String
    Dim ws As Worksheet, errorText As String
    'Use a runtime call so an absent optional macro cannot block compilation.
    On Error GoTo LocalRefresh
    Application.run "'" & Replace(ThisWorkbook.name, "'", "''") & "'!Refresh_Dashboard_After_Run"
    Exit Function
LocalRefresh:
    errorText = Err.Description
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Dashboard")
    If Not ws Is Nothing Then ws.Calculate
    On Error GoTo 0
    SAP_TryDashboardRefresh = vbCrLf & vbCrLf & _
        "Validation completed. Dashboard refresh macro was unavailable or failed: " & errorText & _
        ". Existing Dashboard formulas were recalculated where possible."
End Function
