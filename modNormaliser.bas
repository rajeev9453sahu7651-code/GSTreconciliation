Attribute VB_Name = "modNormaliser"
Option Explicit

'===========================================================
' modSourceDataNormalization
'
' REQUIRED ORDER
'   1. Normalize_Source_Dumps
'   2. TCSION_Correct_Reconciliation
'   3. SAP_Validate_CN_DN_Register   (optional)
'   4. RunCreditNoteSignFlip
'   5. RunGSTINZeroNetMatch
'
' SOURCE LAYOUT
'   Row 1 = Headers
'   Row 2 onward = Transaction data
'
' PURPOSE
'   - Normalize Supplier GSTIN and vendor names.
'   - Fill missing Supplier GSTIN using a unique vendor mapping.
'   - Fill missing SAP Recipient GSTIN using State + Location.
'   - Convert parseable date text into true Excel dates.
'   - Normalize GSTR-2B RCM values.
'   - Fill SAP RCM from GSTR-2B using unique invoice references.
'   - Log every change in Normalization_Log.
'
' GSTR SHEETS (2B AND/OR 2A)
'   - "GSTR2B Dump" and "GSTR2A Dump" are both optional.
'   - Whichever of them exists and contains data is used;
'     a missing or empty one is skipped without error.
'   - GSTR-2B is processed first, then GSTR-2A.
'   - At least one of them must contain data.
'   - If 2A and 2B give different RCM values for the same
'     reference, the reference is treated as ambiguous and
'     SAP RCM is not filled for it.
'
' RCM MATCHING PRIORITY
'   1. Recipient GSTIN + Supplier GSTIN + Document + Date
'   2. Recipient GSTIN + Supplier GSTIN + Document
'
' RCM SAFEGUARDS
'   - GSTR-2B is the only authoritative RCM source.
'   - Existing SAP Yes/No values are not overwritten.
'   - Ambiguous GSTR-2B references are not applied.
'   - Supplier GSTIN and Recipient GSTIN must both agree.
'===========================================================

Private Const SAP_SHEET As String = "SAP Dump"
Private Const GST_SHEET_2B As String = "GSTR2B Dump"
Private Const GST_SHEET_2A As String = "GSTR2A Dump"
Private Const CONTROL_SHEET As String = "Normalization_Control"
Private Const LOG_SHEET As String = "Normalization_Log"

Private Const HEADER_ROW As Long = 1
Private Const FIRST_DATA_ROW As Long = 2

Private Const KEY_SEPARATOR As String = "|"
Private Const AMBIGUOUS_VALUE As String = "#AMBIGUOUS"

Private Const DEFAULT_FUZZY_MIN As Double = 0.92
Private Const DEFAULT_FUZZY_GAP As Double = 0.03
Private Const NAME_REPLACE_MIN As Double = 0.75

Private gAliasGSTIN As Object
Private gNameCount As Object
Private gNameDisplay As Object
Private gPreferredName As Object
Private gPreferredCanon As Object
Private gResolveCache As Object
Private gSelfGSTINMap As Object
Private gRecipientStateMap As Object

Private gRCMExactMap As Object
Private gRCMDocumentMap As Object

Private gLog As Collection

Private gFillMissingGSTIN As Boolean
Private gNormalizeVendorNames As Boolean
Private gCorrectDates As Boolean
Private gFillSAPRCM As Boolean
Private gFuzzyMinimum As Double
Private gFuzzyGap As Double

'===========================================================
' MAIN PROCEDURE
'===========================================================
Public Sub Normalize_Source_Dumps()

    Dim wsSAP As Worksheet
    Dim gstSheets As Collection
    Dim gstItem As Variant
    Dim wsItem As Worksheet
    Dim gstSheetNote As String

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEvents As Boolean

    Dim runCompleted As Boolean
    Dim errorMessage As String

    On Error GoTo ErrorHandler

    Set wsSAP = ND_TrySheet(SAP_SHEET)

    If wsSAP Is Nothing Then

        Err.Raise _
            vbObjectError + 8802, _
            "Normalize_Source_Dumps", _
            "Sheet '" & SAP_SHEET & "' was not found."

    End If

    'GSTR2B Dump and GSTR2A Dump are both optional.
    Set gstSheets = ND_CollectGSTSheets(gstSheetNote)

    If gstSheets.Count = 0 Then

        Err.Raise _
            vbObjectError + 8803, _
            "Normalize_Source_Dumps", _
            "Neither '" & GST_SHEET_2B & "' nor '" & _
            GST_SHEET_2A & "' contains data. " & _
            "Import at least one of them first."

    End If

    ND_ValidateHeaders wsSAP, gstSheets
    ND_ReadConfiguration

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEvents = Application.EnableEvents

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set gLog = New Collection

    Application.StatusBar = _
        "Building trusted Vendor Name and GSTIN master..."

    ND_BuildVendorMaster wsSAP, gstSheets

    For Each gstItem In gstSheets

        Set wsItem = gstItem
        ND_BuildRecipientMasterFromGSTR wsItem

    Next gstItem

    Application.StatusBar = _
        "Normalizing GSTR-2B and building RCM reference master..."

    'GSTR sheets must run before SAP because they
    'are the source for RCM. One shared RCM map is
    'built across all available GSTR sheets.
    Set gRCMExactMap = ND_NewDictionary()
    Set gRCMDocumentMap = ND_NewDictionary()

    For Each gstItem In gstSheets

        Set wsItem = gstItem

        Application.StatusBar = _
            "Normalizing " & wsItem.name & "..."

        ND_NormalizeGSTRDump wsItem

    Next gstItem

    Application.StatusBar = _
        "Normalizing SAP and filling RCM from GSTR-2B..."

    ND_NormalizeSAPDump wsSAP

    Application.StatusBar = _
        "Writing normalization audit log..."

    ND_WriteNormalizationLog

    runCompleted = True

CleanExit:

    On Error Resume Next

    Application.Calculation = oldCalculation
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEvents
    Application.StatusBar = False

    On Error GoTo 0

    If runCompleted Then

        MsgBox _
            "Source normalization completed." & vbCrLf & vbCrLf & _
            "Changed fields: " & _
            Format$(gLog.Count, "#,##0") & vbCrLf & _
            gstSheetNote & vbCrLf & _
            "Valid existing GSTINs were preserved." & vbCrLf & _
            "SAP RCM was filled only from unique GSTR references." & _
            vbCrLf & _
            "Ambiguous mappings were not applied." & vbCrLf & vbCrLf & _
            "Now run TCSION_Correct_Reconciliation.", _
            vbInformation, _
            "Source Data Normalization"

    ElseIf Len(errorMessage) > 0 Then

        MsgBox _
            "Source normalization stopped:" & vbCrLf & vbCrLf & _
            errorMessage, _
            vbCritical, _
            "Source Data Normalization"

    End If

    Exit Sub

ErrorHandler:

    errorMessage = Err.Description
    Resume CleanExit

End Sub

'===========================================================
' OPTIONAL ONE-CLICK WRAPPER
'===========================================================
Public Sub Run_Normalize_Then_TCS_Reconciliation()

    On Error GoTo ErrorHandler

    Normalize_Source_Dumps

    TCSION_Correct_Reconciliation

    MsgBox _
        "Source normalization and TCS reconciliation completed.", _
        vbInformation, _
        "GST Reconciliation"

    Exit Sub

ErrorHandler:

    MsgBox _
        "The combined process stopped:" & vbCrLf & _
        Err.Description, _
        vbCritical, _
        "GST Reconciliation"

End Sub

'===========================================================
' CONFIGURATION
'===========================================================
Private Sub ND_ReadConfiguration()

    gFillMissingGSTIN = _
        ND_ControlBoolean("B8", True)

    gNormalizeVendorNames = _
        ND_ControlBoolean("B9", True)

    gFuzzyMinimum = _
        ND_ControlNumber("B10", DEFAULT_FUZZY_MIN)

    gFuzzyGap = _
        ND_ControlNumber("B11", DEFAULT_FUZZY_GAP)

    gCorrectDates = _
        ND_ControlBoolean("B12", True)

    gFillSAPRCM = _
        ND_ControlBoolean("B16", True)

    If gFuzzyMinimum < 0.5 Or _
       gFuzzyMinimum > 1 Then

        gFuzzyMinimum = DEFAULT_FUZZY_MIN

    End If

    If gFuzzyGap < 0 Or _
       gFuzzyGap > 0.5 Then

        gFuzzyGap = DEFAULT_FUZZY_GAP

    End If

End Sub

Private Function ND_ControlBoolean( _
    ByVal address As String, _
    ByVal defaultValue As Boolean) As Boolean

    Dim ws As Worksheet
    Dim inputValue As Variant
    Dim inputText As String

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(CONTROL_SHEET)
    On Error GoTo 0

    If ws Is Nothing Then

        ND_ControlBoolean = defaultValue
        Exit Function

    End If

    inputValue = ws.Range(address).Value2

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        ND_ControlBoolean = defaultValue
        Exit Function

    End If

    If VarType(inputValue) = vbBoolean Then

        ND_ControlBoolean = CBool(inputValue)
        Exit Function

    End If

    inputText = UCase$(Trim$(CStr(inputValue)))

    Select Case inputText

        Case "TRUE", "YES", "Y", "1"
            ND_ControlBoolean = True

        Case "FALSE", "NO", "N", "0"
            ND_ControlBoolean = False

        Case Else
            ND_ControlBoolean = defaultValue

    End Select

End Function

Private Function ND_ControlNumber( _
    ByVal address As String, _
    ByVal defaultValue As Double) As Double

    Dim ws As Worksheet
    Dim inputValue As Variant

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(CONTROL_SHEET)
    On Error GoTo 0

    If ws Is Nothing Then

        ND_ControlNumber = defaultValue
        Exit Function

    End If

    inputValue = ws.Range(address).Value2

    If IsNumeric(inputValue) Then
        ND_ControlNumber = CDbl(inputValue)
    Else
        ND_ControlNumber = defaultValue
    End If

End Function

'===========================================================
' HEADER VALIDATION
'===========================================================
Private Sub ND_ValidateHeaders( _
    ByVal wsSAP As Worksheet, _
    ByVal gstSheets As Collection)

    Dim gstItem As Variant
    Dim wsGST As Worksheet

    Call ND_RequiredHeader(wsSAP, Array("Document Date"))
    Call ND_RequiredHeader(wsSAP, Array("Supplier Name"))
    Call ND_RequiredHeader(wsSAP, Array("Supplier GSTIN"))
    Call ND_RequiredHeader(wsSAP, Array("Recipient GSTIN"))
    Call ND_RequiredHeader(wsSAP, Array("Document Number"))
    Call ND_RequiredHeader(wsSAP, Array("RCM Applicable"))

    For Each gstItem In gstSheets

        Set wsGST = gstItem

        Call ND_RequiredHeader(wsGST, Array("Supplier Name"))
        Call ND_RequiredHeader(wsGST, Array("Supplier GSTIN"))
        Call ND_RequiredHeader(wsGST, Array("Recipient GSTIN"))
        Call ND_RequiredHeader(wsGST, Array("Document No", "Document Number"))
        Call ND_RequiredHeader(wsGST, Array("Document Date"))
        Call ND_RequiredHeader(wsGST, Array("RCM Applicable"))

    Next gstItem

End Sub

Private Function ND_RequiredHeader( _
    ByVal ws As Worksheet, _
    ByVal aliases As Variant) As Long

    ND_RequiredHeader = _
        ND_FindHeaderColumn(ws, aliases)

    If ND_RequiredHeader = 0 Then

        Err.Raise _
            vbObjectError + 8801, _
            "ND_RequiredHeader", _
            "Required header '" & CStr(aliases(0)) & _
            "' was not found in row 1 of " & _
            ws.name & "."

    End If

End Function

Private Function ND_FindHeaderColumn( _
    ByVal ws As Worksheet, _
    ByVal aliases As Variant) As Long

    Dim lastColumn As Long
    Dim columnNumber As Long
    Dim aliasValue As Variant
    Dim cellKey As String
    Dim aliasKey As String

    lastColumn = ws.Cells( _
        HEADER_ROW, ws.Columns.Count).End(xlToLeft).Column

    For columnNumber = 1 To lastColumn

        cellKey = ND_HeaderKey( _
            ws.Cells(HEADER_ROW, columnNumber).Value2)

        For Each aliasValue In aliases

            aliasKey = ND_HeaderKey(aliasValue)

            If cellKey = aliasKey Then

                ND_FindHeaderColumn = columnNumber
                Exit Function

            End If

        Next aliasValue

    Next columnNumber

End Function

Private Function ND_HeaderKey( _
    ByVal inputValue As Variant) As String

    ND_HeaderKey = ND_AlphaNumeric(inputValue)

End Function

'===========================================================
' BUILD VENDOR AND GSTIN MASTER
'===========================================================
Private Sub ND_BuildVendorMaster( _
    ByVal wsSAP As Worksheet, _
    ByVal gstSheets As Collection)

    Dim wsGST As Worksheet
    Dim gstItem As Variant

    Dim sapLastRow As Long
    Dim gstLastRow As Long

    Dim colSAPVendor As Long
    Dim colSAPGSTIN As Long
    Dim colSAPRawVendor As Long
    Dim colSAPRawGSTIN As Long
    Dim colSAPState As Long
    Dim colSAPLocation As Long
    Dim colSAPSelfGSTIN As Long

    Dim colGSTVendor As Long
    Dim colGSTGSTIN As Long

    Dim sapVendor As Variant
    Dim sapGSTIN As Variant
    Dim sapRawVendor As Variant
    Dim sapRawGSTIN As Variant
    Dim sapState As Variant
    Dim sapLocation As Variant
    Dim sapSelfGSTIN As Variant

    Dim gstVendor As Variant
    Dim gstGSTIN As Variant

    Dim rowIndex As Long

    Set gAliasGSTIN = ND_NewDictionary()
    Set gNameCount = ND_NewDictionary()
    Set gNameDisplay = ND_NewDictionary()
    Set gPreferredName = ND_NewDictionary()
    Set gPreferredCanon = ND_NewDictionary()
    Set gResolveCache = ND_NewDictionary()
    Set gSelfGSTINMap = ND_NewDictionary()
    Set gRecipientStateMap = ND_NewDictionary()

    sapLastRow = ND_LastUsedRow(wsSAP)

    colSAPVendor = ND_RequiredHeader( _
        wsSAP, Array("Supplier Name"))

    colSAPGSTIN = ND_RequiredHeader( _
        wsSAP, Array("Supplier GSTIN"))

    colSAPRawVendor = ND_FindHeaderColumn( _
        wsSAP, Array("Vendor Name"))

    colSAPRawGSTIN = ND_FindHeaderColumn( _
        wsSAP, Array("Bill To GSTN", "Bill To GSTIN"))

    colSAPState = ND_FindHeaderColumn( _
        wsSAP, Array("State"))

    colSAPLocation = ND_FindHeaderColumn( _
        wsSAP, Array("Location"))

    colSAPSelfGSTIN = ND_RequiredHeader( _
        wsSAP, Array("Recipient GSTIN"))

    If sapLastRow >= FIRST_DATA_ROW Then

        sapVendor = ND_ReadColumn( _
            wsSAP, FIRST_DATA_ROW, sapLastRow, colSAPVendor)

        sapGSTIN = ND_ReadColumn( _
            wsSAP, FIRST_DATA_ROW, sapLastRow, colSAPGSTIN)

        sapRawVendor = ND_ReadOptionalColumn( _
            wsSAP, FIRST_DATA_ROW, sapLastRow, colSAPRawVendor)

        sapRawGSTIN = ND_ReadOptionalColumn( _
            wsSAP, FIRST_DATA_ROW, sapLastRow, colSAPRawGSTIN)

        sapState = ND_ReadOptionalColumn( _
            wsSAP, FIRST_DATA_ROW, sapLastRow, colSAPState)

        sapLocation = ND_ReadOptionalColumn( _
            wsSAP, FIRST_DATA_ROW, sapLastRow, colSAPLocation)

        sapSelfGSTIN = ND_ReadColumn( _
            wsSAP, FIRST_DATA_ROW, sapLastRow, colSAPSelfGSTIN)

        For rowIndex = 1 To UBound(sapVendor, 1)

            ND_AddVendorEvidence _
                sapVendor(rowIndex, 1), _
                sapGSTIN(rowIndex, 1), _
                1

            ND_AddVendorEvidence _
                sapRawVendor(rowIndex, 1), _
                sapRawGSTIN(rowIndex, 1), _
                1

            ND_AddSelfGSTINEvidence _
                sapState(rowIndex, 1), _
                sapLocation(rowIndex, 1), _
                sapSelfGSTIN(rowIndex, 1)

        Next rowIndex

    End If

    For Each gstItem In gstSheets

        Set wsGST = gstItem

        gstLastRow = ND_LastUsedRow(wsGST)

        colGSTVendor = ND_RequiredHeader( _
            wsGST, Array("Supplier Name"))

        colGSTGSTIN = ND_RequiredHeader( _
            wsGST, Array("Supplier GSTIN"))

        If gstLastRow >= FIRST_DATA_ROW Then

            gstVendor = ND_ReadColumn( _
                wsGST, FIRST_DATA_ROW, gstLastRow, colGSTVendor)

            gstGSTIN = ND_ReadColumn( _
                wsGST, FIRST_DATA_ROW, gstLastRow, colGSTGSTIN)

            For rowIndex = 1 To UBound(gstVendor, 1)

                'GSTR legal/trade names receive additional weight.
                ND_AddVendorEvidence _
                    gstVendor(rowIndex, 1), _
                    gstGSTIN(rowIndex, 1), _
                    3

            Next rowIndex

        End If

    Next gstItem

    ND_FinalizePreferredNames

End Sub

Private Sub ND_AddVendorEvidence( _
    ByVal vendorValue As Variant, _
    ByVal gstinValue As Variant, _
    ByVal evidenceWeight As Long)

    Dim vendorName As String
    Dim gstin As String
    Dim vendorKey As String
    Dim countKey As String

    vendorName = ND_SafeText(vendorValue)
    gstin = ND_NormalizeGSTIN(gstinValue)
    vendorKey = ND_VendorCanon(vendorName)

    If Not ND_IsValidGSTIN(gstin) Then Exit Sub
    If Len(vendorKey) = 0 Then Exit Sub

    If Not gAliasGSTIN.Exists(vendorKey) Then

        gAliasGSTIN.Add vendorKey, gstin

    ElseIf StrComp( _
        CStr(gAliasGSTIN(vendorKey)), _
        gstin, vbTextCompare) <> 0 Then

        gAliasGSTIN(vendorKey) = AMBIGUOUS_VALUE

    End If

    countKey = gstin & KEY_SEPARATOR & vendorKey

    If gNameCount.Exists(countKey) Then

        gNameCount(countKey) = _
            CLng(gNameCount(countKey)) + evidenceWeight

    Else

        gNameCount.Add countKey, evidenceWeight
        gNameDisplay.Add countKey, vendorName

    End If

    If Len(vendorName) > _
       Len(CStr(gNameDisplay(countKey))) Then

        gNameDisplay(countKey) = vendorName

    End If

End Sub

Private Sub ND_BuildRecipientMasterFromGSTR( _
    ByVal wsGST As Worksheet)

    Dim lastRow As Long
    Dim colState As Long
    Dim colStateCode As Long
    Dim colRecipientGSTIN As Long

    Dim stateData As Variant
    Dim stateCodeData As Variant
    Dim recipientData As Variant

    Dim rowIndex As Long
    Dim stateName As String
    Dim stateCode As String
    Dim recipientGSTIN As String

    lastRow = ND_LastUsedRow(wsGST)
    If lastRow < FIRST_DATA_ROW Then Exit Sub

    colState = ND_FindHeaderColumn( _
        wsGST, Array("State"))

    colStateCode = ND_FindHeaderColumn( _
        wsGST, Array("State Code"))

    colRecipientGSTIN = ND_RequiredHeader( _
        wsGST, Array("Recipient GSTIN"))

    stateData = ND_ReadOptionalColumn( _
        wsGST, FIRST_DATA_ROW, lastRow, colState)

    stateCodeData = ND_ReadOptionalColumn( _
        wsGST, FIRST_DATA_ROW, lastRow, colStateCode)

    recipientData = ND_ReadColumn( _
        wsGST, FIRST_DATA_ROW, lastRow, colRecipientGSTIN)

    For rowIndex = 1 To UBound(recipientData, 1)

        recipientGSTIN = ND_NormalizeGSTIN( _
            recipientData(rowIndex, 1))

        If ND_IsValidGSTIN(recipientGSTIN) Then

            stateName = UCase$(ND_SafeText( _
                stateData(rowIndex, 1)))

            stateCode = ND_AlphaNumeric( _
                stateCodeData(rowIndex, 1))

            If Len(stateName) > 0 Then

                ND_AddUniqueValue _
                    gRecipientStateMap, _
                    "STATE|" & stateName, _
                    recipientGSTIN

            End If

            If Len(stateCode) = 1 Then
                stateCode = "0" & stateCode
            End If

            If Len(stateCode) = 2 Then

                ND_AddUniqueValue _
                    gRecipientStateMap, _
                    "CODE|" & stateCode, _
                    recipientGSTIN

            End If

            'GSTIN's first two characters are the state code.
            ND_AddUniqueValue _
                gRecipientStateMap, _
                "CODE|" & Left$(recipientGSTIN, 2), _
                recipientGSTIN

        End If

    Next rowIndex

End Sub

Private Function ND_ResolveRecipientGSTIN( _
    ByVal stateValue As Variant, _
    ByVal locationValue As Variant) As String

    Dim stateName As String
    Dim stateCode As String
    Dim locationText As String
    Dim result As String

    stateName = UCase$(ND_SafeText(stateValue))
    locationText = UCase$(ND_SafeText(locationValue))

    'First use the detailed SAP State + Location mapping.
    If Not gSelfGSTINMap Is Nothing Then

        If gSelfGSTINMap.Exists( _
            stateName & "|" & locationText) Then

            result = CStr(gSelfGSTINMap( _
                stateName & "|" & locationText))

            If result <> AMBIGUOUS_VALUE Then

                ND_ResolveRecipientGSTIN = result
                Exit Function

            End If

        End If

    End If

    'Then use the GSTR-2B State name.
    If Not gRecipientStateMap Is Nothing Then

        If gRecipientStateMap.Exists( _
            "STATE|" & stateName) Then

            result = CStr(gRecipientStateMap( _
                "STATE|" & stateName))

            If result <> AMBIGUOUS_VALUE Then

                ND_ResolveRecipientGSTIN = result
                Exit Function

            End If

        End If

    End If

    'Allow SAP State to contain a two-digit state code.
    stateCode = ND_AlphaNumeric(stateValue)

    If Len(stateCode) = 1 Then
        stateCode = "0" & stateCode
    End If

    If Len(stateCode) = 2 Then

        If gRecipientStateMap.Exists( _
            "CODE|" & stateCode) Then

            result = CStr(gRecipientStateMap( _
                "CODE|" & stateCode))

            If result <> AMBIGUOUS_VALUE Then
                ND_ResolveRecipientGSTIN = result
            End If

        End If

    End If

End Function

Private Sub ND_FinalizePreferredNames()

    Dim bestCount As Object
    Dim dictionaryKey As Variant
    Dim keyParts As Variant
    Dim gstin As String
    Dim vendorKey As String
    Dim currentCount As Long

    Set bestCount = ND_NewDictionary()

    For Each dictionaryKey In gNameCount.keys

        keyParts = Split( _
            CStr(dictionaryKey), KEY_SEPARATOR)

        gstin = CStr(keyParts(0))
        vendorKey = CStr(keyParts(1))

        currentCount = _
            CLng(gNameCount(CStr(dictionaryKey)))

        If Not bestCount.Exists(gstin) Then

            bestCount.Add gstin, currentCount

            gPreferredName.Add _
                gstin, _
                CStr(gNameDisplay(CStr(dictionaryKey)))

            gPreferredCanon.Add gstin, vendorKey

        ElseIf currentCount > _
               CLng(bestCount(gstin)) Then

            bestCount(gstin) = currentCount

            gPreferredName(gstin) = _
                CStr(gNameDisplay(CStr(dictionaryKey)))

            gPreferredCanon(gstin) = vendorKey

        End If

    Next dictionaryKey

End Sub

Private Sub ND_AddSelfGSTINEvidence( _
    ByVal stateValue As Variant, _
    ByVal locationValue As Variant, _
    ByVal gstinValue As Variant)

    Dim mapKey As String
    Dim gstin As String

    gstin = ND_NormalizeGSTIN(gstinValue)

    If Not ND_IsValidGSTIN(gstin) Then Exit Sub

    mapKey = UCase$(ND_SafeText(stateValue)) & "|" & _
             UCase$(ND_SafeText(locationValue))

    If mapKey = "|" Then Exit Sub

    If Not gSelfGSTINMap.Exists(mapKey) Then

        gSelfGSTINMap.Add mapKey, gstin

    ElseIf StrComp( _
        CStr(gSelfGSTINMap(mapKey)), _
        gstin, vbTextCompare) <> 0 Then

        gSelfGSTINMap(mapKey) = AMBIGUOUS_VALUE

    End If

End Sub

'===========================================================
' NORMALIZE GSTR-2B
'
' GSTR-2B is processed before SAP because it provides
' authoritative RCM information.
'===========================================================
Private Sub ND_NormalizeGSTRDump( _
    ByVal ws As Worksheet)

    Dim lastRow As Long

    Dim colVendor As Long
    Dim colSupplierGSTIN As Long
    Dim colSelfGSTIN As Long
    Dim colDocument As Long
    Dim colDocumentDate As Long
    Dim colReferenceDate As Long
    Dim colR1Date As Long
    Dim colRCM As Long

    Dim vendorData As Variant
    Dim supplierGSTINData As Variant
    Dim selfGSTINData As Variant
    Dim documentData As Variant
    Dim documentDateData As Variant
    Dim referenceDateData As Variant
    Dim r1DateData As Variant
    Dim rcmData As Variant

    Dim rowIndex As Long
    Dim sheetRow As Long

    Dim vendorName As String
    Dim gstin As String
    Dim resolvedGSTIN As String
    Dim preferredVendor As String
    Dim normalizedRCM As String

    Dim confidence As Double
    Dim oldValue As Variant

    lastRow = ND_LastUsedRow(ws)

    If lastRow < FIRST_DATA_ROW Then Exit Sub

    colVendor = ND_RequiredHeader( _
        ws, Array("Supplier Name"))

    colSupplierGSTIN = ND_RequiredHeader( _
        ws, Array("Supplier GSTIN"))

    colSelfGSTIN = ND_RequiredHeader( _
        ws, Array("Recipient GSTIN"))

    colDocument = ND_RequiredHeader( _
        ws, Array("Document No", "Document Number"))

    colDocumentDate = ND_RequiredHeader( _
        ws, Array("Document Date"))

    colReferenceDate = ND_FindHeaderColumn( _
        ws, Array("Reference Invoice Date"))

    colR1Date = ND_FindHeaderColumn( _
        ws, Array("R1 Date"))

    colRCM = ND_RequiredHeader( _
        ws, Array("RCM Applicable"))

    vendorData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colVendor)

    supplierGSTINData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colSupplierGSTIN)

    selfGSTINData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colSelfGSTIN)

    documentData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colDocument)

    documentDateData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colDocumentDate)

    referenceDateData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colReferenceDate)

    r1DateData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colR1Date)

    rcmData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colRCM)

    For rowIndex = 1 To UBound(vendorData, 1)

        sheetRow = rowIndex + FIRST_DATA_ROW - 1

        vendorName = _
            ND_SafeText(vendorData(rowIndex, 1))

        gstin = ND_NormalizeGSTIN( _
            supplierGSTINData(rowIndex, 1))

        If gFillMissingGSTIN And _
           Not ND_IsValidGSTIN(gstin) Then

            resolvedGSTIN = _
                ND_ResolveGSTINFromVendor( _
                    vendorName, confidence)

            If ND_IsValidGSTIN(resolvedGSTIN) Then

                oldValue = supplierGSTINData(rowIndex, 1)

                supplierGSTINData(rowIndex, 1) = _
                    resolvedGSTIN

                gstin = resolvedGSTIN

                ND_AddLog _
                    ws.name, sheetRow, _
                    "Supplier GSTIN", _
                    oldValue, resolvedGSTIN, _
                    "Unique normalized vendor-name mapping", _
                    confidence, _
                    confidence < 0.95, _
                    resolvedGSTIN

            End If

        End If

        If gNormalizeVendorNames And _
           ND_IsValidGSTIN(gstin) Then

            preferredVendor = _
                ND_PreferredVendorName( _
                    gstin, vendorName, confidence)

            If Len(preferredVendor) > 0 And _
               StrComp( _
                   vendorName, preferredVendor, _
                   vbBinaryCompare) <> 0 Then

                oldValue = vendorData(rowIndex, 1)

                vendorData(rowIndex, 1) = preferredVendor
                vendorName = preferredVendor

                ND_AddLog _
                    ws.name, sheetRow, _
                    "Supplier Name", _
                    oldValue, preferredVendor, _
                    "Standardized by valid Supplier GSTIN", _
                    confidence, _
                    confidence < 0.85, _
                    gstin

            End If

        End If

        If gCorrectDates Then

            ND_NormalizeDateItem _
                ws.name, sheetRow, _
                "Document Date", _
                documentDateData(rowIndex, 1), _
                gstin

            ND_NormalizeDateItem _
                ws.name, sheetRow, _
                "Reference Invoice Date", _
                referenceDateData(rowIndex, 1), _
                gstin

            ND_NormalizeDateItem _
                ws.name, sheetRow, _
                "R1 Date", _
                r1DateData(rowIndex, 1), _
                gstin

        End If

        normalizedRCM = _
            ND_NormalizeRCM(rcmData(rowIndex, 1))

        If Len(normalizedRCM) > 0 Then

            If StrComp( _
                ND_SafeText(rcmData(rowIndex, 1)), _
                normalizedRCM, _
                vbBinaryCompare) <> 0 Then

                oldValue = rcmData(rowIndex, 1)

                rcmData(rowIndex, 1) = normalizedRCM

                ND_AddLog _
                    ws.name, sheetRow, _
                    "RCM Applicable", _
                    oldValue, normalizedRCM, _
                    "Standardized authoritative GSTR-2B RCM value", _
                    1, False, gstin

            End If

        End If

    Next rowIndex

    ND_WriteColumn ws, FIRST_DATA_ROW, _
        lastRow, colVendor, vendorData

    ND_WriteColumn ws, FIRST_DATA_ROW, _
        lastRow, colSupplierGSTIN, supplierGSTINData

    ND_WriteColumn ws, FIRST_DATA_ROW, _
        lastRow, colDocumentDate, documentDateData

    ND_WriteOptionalColumn ws, FIRST_DATA_ROW, _
        lastRow, colReferenceDate, referenceDateData

    ND_WriteOptionalColumn ws, FIRST_DATA_ROW, _
        lastRow, colR1Date, r1DateData

    ND_WriteColumn ws, FIRST_DATA_ROW, _
        lastRow, colRCM, rcmData

    ws.Range( _
        ws.Cells(FIRST_DATA_ROW, colDocumentDate), _
        ws.Cells(lastRow, colDocumentDate)).numberFormat = _
        "dd-mmm-yyyy"

    If colReferenceDate > 0 Then

        ws.Range( _
            ws.Cells(FIRST_DATA_ROW, colReferenceDate), _
            ws.Cells(lastRow, colReferenceDate)).numberFormat = _
            "dd-mmm-yyyy"

    End If

    If colR1Date > 0 Then

        ws.Range( _
            ws.Cells(FIRST_DATA_ROW, colR1Date), _
            ws.Cells(lastRow, colR1Date)).numberFormat = _
            "dd-mmm-yyyy"

    End If

    ND_BuildGSTRRCMMap _
        selfGSTINData, _
        supplierGSTINData, _
        documentData, _
        documentDateData, _
        rcmData

End Sub

'===========================================================
' BUILD GSTR-2B RCM REFERENCE MAP
'===========================================================
Private Sub ND_BuildGSTRRCMMap( _
    ByRef selfGSTINData As Variant, _
    ByRef supplierGSTINData As Variant, _
    ByRef documentData As Variant, _
    ByRef documentDateData As Variant, _
    ByRef rcmData As Variant)

    Dim rowIndex As Long
    Dim selfGSTIN As String
    Dim supplierGSTIN As String
    Dim normalizedRCM As String
    Dim documentDate As Double

    Dim docKeys As Collection
    Dim docKey As Variant
    Dim exactKey As String
    Dim documentKey As String

    'Maps are created once per run (in Normalize_Source_Dumps)
    'and accumulate evidence from every GSTR sheet.
    If gRCMExactMap Is Nothing Then
        Set gRCMExactMap = ND_NewDictionary()
    End If

    If gRCMDocumentMap Is Nothing Then
        Set gRCMDocumentMap = ND_NewDictionary()
    End If

    For rowIndex = 1 To UBound(documentData, 1)

        selfGSTIN = ND_NormalizeGSTIN( _
            selfGSTINData(rowIndex, 1))

        supplierGSTIN = ND_NormalizeGSTIN( _
            supplierGSTINData(rowIndex, 1))

        normalizedRCM = ND_NormalizeRCM( _
            rcmData(rowIndex, 1))

        If ND_IsValidGSTIN(selfGSTIN) And _
           ND_IsValidGSTIN(supplierGSTIN) And _
           (normalizedRCM = "Yes" Or _
            normalizedRCM = "No") Then

            Set docKeys = ND_DocumentKeys( _
                documentData(rowIndex, 1))

            documentDate = ND_ParseDateValue( _
                documentDateData(rowIndex, 1))

            For Each docKey In docKeys

                documentKey = _
                    selfGSTIN & KEY_SEPARATOR & _
                    supplierGSTIN & KEY_SEPARATOR & _
                    CStr(docKey)

                ND_AddUniqueValue _
                    gRCMDocumentMap, _
                    documentKey, _
                    normalizedRCM

                If documentDate > 0 Then

                    exactKey = _
                        documentKey & KEY_SEPARATOR & _
                        Format$(CLng(documentDate), "0")

                    ND_AddUniqueValue _
                        gRCMExactMap, _
                        exactKey, _
                        normalizedRCM

                End If

            Next docKey

        End If

    Next rowIndex

End Sub

Private Sub ND_AddUniqueValue( _
    ByVal dictionary As Object, _
    ByVal dictionaryKey As String, _
    ByVal newValue As String)

    If Len(dictionaryKey) = 0 Then Exit Sub
    If Len(newValue) = 0 Then Exit Sub

    If Not dictionary.Exists(dictionaryKey) Then

        dictionary.Add dictionaryKey, newValue

    ElseIf StrComp( _
        CStr(dictionary(dictionaryKey)), _
        newValue, vbTextCompare) <> 0 Then

        dictionary(dictionaryKey) = AMBIGUOUS_VALUE

    End If

End Sub

'===========================================================
' NORMALIZE SAP
'===========================================================
Private Sub ND_NormalizeSAPDump( _
    ByVal ws As Worksheet)

    Dim lastRow As Long

    Dim colState As Long
    Dim colLocation As Long
    Dim colVendor As Long
    Dim colSupplierGSTIN As Long
    Dim colSelfGSTIN As Long
    Dim colDocument As Long
    Dim colDocumentDate As Long
    Dim colRCM As Long

    Dim colRawVendor As Long
    Dim colRawGSTIN As Long
    Dim colVendorInvoice As Long
    Dim colVendorBill As Long
    Dim colInvoiceNo As Long
    Dim colRawDocDate As Long
    Dim colPostingDate As Long

    Dim stateData As Variant
    Dim locationData As Variant
    Dim vendorData As Variant
    Dim supplierGSTINData As Variant
    Dim selfGSTINData As Variant
    Dim documentData As Variant
    Dim documentDateData As Variant
    Dim rcmData As Variant

    Dim rawVendorData As Variant
    Dim rawGSTINData As Variant
    Dim vendorInvoiceData As Variant
    Dim vendorBillData As Variant
    Dim invoiceNoData As Variant
    Dim rawDocDateData As Variant
    Dim postingDateData As Variant

    Dim rowIndex As Long
    Dim sheetRow As Long

    Dim vendorName As String
    Dim supplierGSTIN As String
    Dim selfGSTIN As String
    Dim resolvedGSTIN As String
    Dim preferredVendor As String
    Dim selfMapKey As String

    Dim parsedDate As Double
    Dim resolvedRCM As String
    Dim confidence As Double
    Dim oldValue As Variant

    Dim docKeys As Collection

    lastRow = ND_LastUsedRow(ws)

    If lastRow < FIRST_DATA_ROW Then Exit Sub

    colState = ND_FindHeaderColumn( _
        ws, Array("State"))

    colLocation = ND_FindHeaderColumn( _
        ws, Array("Location"))

    colVendor = ND_RequiredHeader( _
        ws, Array("Supplier Name"))

    colSupplierGSTIN = ND_RequiredHeader( _
        ws, Array("Supplier GSTIN"))

    colSelfGSTIN = ND_RequiredHeader( _
        ws, Array("Recipient GSTIN"))

    colDocument = ND_RequiredHeader( _
        ws, Array("Document Number"))

    colDocumentDate = ND_RequiredHeader( _
        ws, Array("Document Date"))

    colRCM = ND_RequiredHeader( _
        ws, Array("RCM Applicable"))

    colRawVendor = ND_FindHeaderColumn( _
        ws, Array("Vendor Name"))

    colRawGSTIN = ND_FindHeaderColumn( _
        ws, Array("Bill To GSTN", "Bill To GSTIN"))

    colVendorInvoice = ND_FindHeaderColumn( _
        ws, Array("Vendor Invoice No"))

    colVendorBill = ND_FindHeaderColumn( _
        ws, Array("Vendor Bill"))

    colInvoiceNo = ND_FindHeaderColumn( _
        ws, Array("Invoice No"))

    colRawDocDate = ND_FindHeaderColumn( _
        ws, Array("Doc Date"))

    colPostingDate = ND_FindHeaderColumn( _
        ws, Array("Posting Date"))

    stateData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colState)

    locationData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colLocation)

    vendorData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colVendor)

    supplierGSTINData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colSupplierGSTIN)

    selfGSTINData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colSelfGSTIN)

    documentData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colDocument)

    documentDateData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colDocumentDate)

    rcmData = ND_ReadColumn( _
        ws, FIRST_DATA_ROW, lastRow, colRCM)

    rawVendorData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colRawVendor)

    rawGSTINData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colRawGSTIN)

    vendorInvoiceData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colVendorInvoice)

    vendorBillData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colVendorBill)

    invoiceNoData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colInvoiceNo)

    rawDocDateData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colRawDocDate)

    postingDateData = ND_ReadOptionalColumn( _
        ws, FIRST_DATA_ROW, lastRow, colPostingDate)

    For rowIndex = 1 To UBound(vendorData, 1)

        sheetRow = rowIndex + FIRST_DATA_ROW - 1

        vendorName = _
            ND_SafeText(vendorData(rowIndex, 1))

        supplierGSTIN = ND_NormalizeGSTIN( _
            supplierGSTINData(rowIndex, 1))

        selfGSTIN = ND_NormalizeGSTIN( _
            selfGSTINData(rowIndex, 1))

        '-----------------------------------------------
        ' Fill missing Supplier Name from raw Vendor Name
        '-----------------------------------------------
        If Len(vendorName) = 0 And _
           Len(ND_SafeText( _
               rawVendorData(rowIndex, 1))) > 0 Then

            oldValue = vendorData(rowIndex, 1)

            vendorData(rowIndex, 1) = _
                rawVendorData(rowIndex, 1)

            vendorName = _
                ND_SafeText(vendorData(rowIndex, 1))

            ND_AddLog _
                ws.name, sheetRow, _
                "Supplier Name", _
                oldValue, vendorName, _
                "Filled from raw Vendor Name", _
                1, False, supplierGSTIN

        End If

        '-----------------------------------------------
        ' Fill missing GSTIN from raw Bill To GSTN
        '-----------------------------------------------
        If gFillMissingGSTIN And _
           Not ND_IsValidGSTIN(supplierGSTIN) Then

            resolvedGSTIN = ND_NormalizeGSTIN( _
                rawGSTINData(rowIndex, 1))

            If ND_IsValidGSTIN(resolvedGSTIN) Then

                oldValue = supplierGSTINData(rowIndex, 1)

                supplierGSTINData(rowIndex, 1) = _
                    resolvedGSTIN

                supplierGSTIN = resolvedGSTIN

                ND_AddLog _
                    ws.name, sheetRow, _
                    "Supplier GSTIN", _
                    oldValue, resolvedGSTIN, _
                    "Filled from raw Bill To GSTN", _
                    1, False, resolvedGSTIN

            End If

        End If

        '-----------------------------------------------
        ' Fill missing GSTIN from unique vendor mapping
        '-----------------------------------------------
        If gFillMissingGSTIN And _
           Not ND_IsValidGSTIN(supplierGSTIN) Then

            resolvedGSTIN = _
                ND_ResolveGSTINFromVendor( _
                    vendorName, confidence)

            If ND_IsValidGSTIN(resolvedGSTIN) Then

                oldValue = supplierGSTINData(rowIndex, 1)

                supplierGSTINData(rowIndex, 1) = _
                    resolvedGSTIN

                supplierGSTIN = resolvedGSTIN

                ND_AddLog _
                    ws.name, sheetRow, _
                    "Supplier GSTIN", _
                    oldValue, resolvedGSTIN, _
                    "Unique normalized vendor-name mapping", _
                    confidence, _
                    confidence < 0.95, _
                    resolvedGSTIN

            End If

        End If

        '-----------------------------------------------
        ' Standardize vendor name using Supplier GSTIN
        '-----------------------------------------------
        If gNormalizeVendorNames And _
           ND_IsValidGSTIN(supplierGSTIN) Then

            preferredVendor = _
                ND_PreferredVendorName( _
                    supplierGSTIN, _
                    vendorName, _
                    confidence)

            If Len(preferredVendor) > 0 And _
               StrComp( _
                   vendorName, preferredVendor, _
                   vbBinaryCompare) <> 0 Then

                oldValue = vendorData(rowIndex, 1)

                vendorData(rowIndex, 1) = preferredVendor
                vendorName = preferredVendor

                ND_AddLog _
                    ws.name, sheetRow, _
                    "Supplier Name", _
                    oldValue, preferredVendor, _
                    "Standardized by valid Supplier GSTIN", _
                    confidence, _
                    confidence < 0.85, _
                    supplierGSTIN

            End If

        End If

            '-----------------------------------------------
            ' Fill Recipient GSTIN from State + Location
            '-----------------------------------------------
            '-----------------------------------------------
            ' Fill missing SAP Recipient GSTIN.
            ' Priority:
            '   1. Existing SAP State + Location mapping
            '   2. Unique GSTR-2B State mapping
            '-----------------------------------------------
            If Not ND_IsValidGSTIN(selfGSTIN) Then
            
                resolvedGSTIN = ND_ResolveRecipientGSTIN( _
                    stateData(rowIndex, 1), _
                    locationData(rowIndex, 1))
            
                If ND_IsValidGSTIN(resolvedGSTIN) Then
            
                    oldValue = selfGSTINData(rowIndex, 1)
            
                    selfGSTINData(rowIndex, 1) = resolvedGSTIN
                    selfGSTIN = resolvedGSTIN
            
                    ND_AddLog _
                        ws.name, sheetRow, _
                        "Recipient GSTIN", _
                        oldValue, resolvedGSTIN, _
                        "Filled from unique SAP location or " & _
                        "GSTR-2B recipient-state mapping", _
                        1, False, resolvedGSTIN
            
                End If
            
            End If


        '-----------------------------------------------
        ' Correct SAP Document Date
        '-----------------------------------------------
        If gCorrectDates Then

            parsedDate = ND_ParseDateValue( _
                documentDateData(rowIndex, 1))

            If parsedDate = 0 Then

                parsedDate = ND_ParseDateValue( _
                    rawDocDateData(rowIndex, 1))

            End If

            If parsedDate = 0 Then

                parsedDate = ND_ParseDateValue( _
                    postingDateData(rowIndex, 1))

            End If

            If parsedDate > 0 Then

                If Not ND_SameDateValue( _
                    documentDateData(rowIndex, 1), _
                    parsedDate) Then

                    oldValue = _
                        documentDateData(rowIndex, 1)

                    documentDateData(rowIndex, 1) = _
                        parsedDate

                    ND_AddLog _
                        ws.name, sheetRow, _
                        "Document Date", _
                        oldValue, parsedDate, _
                        "Converted or filled as true Excel date", _
                        1, False, supplierGSTIN

                End If

            End If

        End If

        '-----------------------------------------------
        ' Fill SAP RCM from authoritative GSTR-2B
        '-----------------------------------------------
        If gFillSAPRCM And _
           ND_RCMIsMissing( _
               rcmData(rowIndex, 1)) And _
           ND_IsValidGSTIN(selfGSTIN) And _
           ND_IsValidGSTIN(supplierGSTIN) Then

            Set docKeys = New Collection

            ND_AddDocumentKeys _
                docKeys, documentData(rowIndex, 1)

            ND_AddDocumentKeys _
                docKeys, vendorInvoiceData(rowIndex, 1)

            ND_AddDocumentKeys _
                docKeys, vendorBillData(rowIndex, 1)

            ND_AddDocumentKeys _
                docKeys, invoiceNoData(rowIndex, 1)

            resolvedRCM = ND_ResolveSAPRCM( _
                selfGSTIN, _
                supplierGSTIN, _
                docKeys, _
                ND_ParseDateValue( _
                    documentDateData(rowIndex, 1)))

            If resolvedRCM = "Yes" Or _
               resolvedRCM = "No" Then

                oldValue = rcmData(rowIndex, 1)

                rcmData(rowIndex, 1) = resolvedRCM

                ND_AddLog _
                    ws.name, sheetRow, _
                    "RCM Applicable", _
                    oldValue, resolvedRCM, _
                    "Filled from unique GSTR-2B recipient, " & _
                    "supplier and document reference", _
                    1, False, supplierGSTIN

            End If

        End If

    Next rowIndex

    ND_WriteColumn ws, FIRST_DATA_ROW, _
        lastRow, colVendor, vendorData

    ND_WriteColumn ws, FIRST_DATA_ROW, _
        lastRow, colSupplierGSTIN, supplierGSTINData

    ND_WriteColumn ws, FIRST_DATA_ROW, _
        lastRow, colSelfGSTIN, selfGSTINData

    ND_WriteColumn ws, FIRST_DATA_ROW, _
        lastRow, colDocumentDate, documentDateData

    ND_WriteColumn ws, FIRST_DATA_ROW, _
        lastRow, colRCM, rcmData

    ws.Range( _
        ws.Cells(FIRST_DATA_ROW, colDocumentDate), _
        ws.Cells(lastRow, colDocumentDate)).numberFormat = _
        "dd-mmm-yyyy"

End Sub

'===========================================================
' SAP RCM LOOKUP
'===========================================================
Private Function ND_ResolveSAPRCM( _
    ByVal selfGSTIN As String, _
    ByVal supplierGSTIN As String, _
    ByVal documentKeys As Collection, _
    ByVal documentDate As Double) As String

    Dim docKey As Variant
    Dim dictionaryKey As String
    Dim resultValue As String
    Dim candidateValue As String

    If gRCMExactMap Is Nothing Then Exit Function
    If gRCMDocumentMap Is Nothing Then Exit Function

    selfGSTIN = ND_NormalizeGSTIN(selfGSTIN)
    supplierGSTIN = ND_NormalizeGSTIN(supplierGSTIN)

    '-----------------------------------------------
    ' Priority 1: Exact document and exact date
    '-----------------------------------------------
    If documentDate > 0 Then

        For Each docKey In documentKeys

            dictionaryKey = _
                selfGSTIN & KEY_SEPARATOR & _
                supplierGSTIN & KEY_SEPARATOR & _
                CStr(docKey) & KEY_SEPARATOR & _
                Format$(CLng(documentDate), "0")

            If gRCMExactMap.Exists(dictionaryKey) Then

                candidateValue = _
                    CStr(gRCMExactMap(dictionaryKey))

                resultValue = ND_CombineRCMResult( _
                    resultValue, candidateValue)

            End If

        Next docKey

        If resultValue = AMBIGUOUS_VALUE Then
            Exit Function
        End If

        If resultValue = "Yes" Or _
           resultValue = "No" Then

            ND_ResolveSAPRCM = resultValue
            Exit Function

        End If

    End If

    '-----------------------------------------------
    ' Priority 2: Document without date
    '-----------------------------------------------
    resultValue = vbNullString

    For Each docKey In documentKeys

        dictionaryKey = _
            selfGSTIN & KEY_SEPARATOR & _
            supplierGSTIN & KEY_SEPARATOR & _
            CStr(docKey)

        If gRCMDocumentMap.Exists(dictionaryKey) Then

            candidateValue = _
                CStr(gRCMDocumentMap(dictionaryKey))

            resultValue = ND_CombineRCMResult( _
                resultValue, candidateValue)

        End If

    Next docKey

    If resultValue = "Yes" Or _
       resultValue = "No" Then

        ND_ResolveSAPRCM = resultValue

    End If

End Function

Private Function ND_CombineRCMResult( _
    ByVal currentValue As String, _
    ByVal candidateValue As String) As String

    If candidateValue = AMBIGUOUS_VALUE Then

        ND_CombineRCMResult = AMBIGUOUS_VALUE

    ElseIf Len(currentValue) = 0 Then

        ND_CombineRCMResult = candidateValue

    ElseIf currentValue = AMBIGUOUS_VALUE Then

        ND_CombineRCMResult = AMBIGUOUS_VALUE

    ElseIf StrComp( _
        currentValue, candidateValue, _
        vbTextCompare) = 0 Then

        ND_CombineRCMResult = currentValue

    Else

        ND_CombineRCMResult = AMBIGUOUS_VALUE

    End If

End Function

Private Function ND_RCMIsMissing( _
    ByVal inputValue As Variant) As Boolean

    Dim inputKey As String

    inputKey = ND_AlphaNumeric(inputValue)

    ND_RCMIsMissing = _
        Len(inputKey) = 0 Or _
        inputKey = "NOTSTATED" Or _
        inputKey = "UNKNOWN" Or _
        inputKey = "UNRECOGNIZED"

End Function

Private Function ND_NormalizeRCM( _
    ByVal inputValue As Variant) As String

    Dim inputKey As String

    inputKey = ND_AlphaNumeric(inputValue)

    Select Case inputKey

        Case vbNullString
            ND_NormalizeRCM = vbNullString

        Case "Y", "YES", "TRUE", "1", _
             "RCM", "APPLICABLE"

            ND_NormalizeRCM = "Yes"

        Case "N", "NO", "FALSE", "0", _
             "NA", "NOTAPPLICABLE"

            ND_NormalizeRCM = "No"

        Case "NOTSTATED", "UNKNOWN"
            ND_NormalizeRCM = "Not stated"

        Case Else
            ND_NormalizeRCM = ND_SafeText(inputValue)

    End Select

End Function

'===========================================================
' DOCUMENT KEYS
'===========================================================
Private Function ND_DocumentKeys( _
    ByVal documentValue As Variant) As Collection

    Dim result As New Collection

    ND_AddDocumentKeys result, documentValue

    Set ND_DocumentKeys = result

End Function

Private Sub ND_AddDocumentKeys( _
    ByVal target As Collection, _
    ByVal documentValue As Variant)

    Dim exactKey As String
    Dim relaxedKey As String

    exactKey = ND_AlphaNumeric(documentValue)

    If Len(exactKey) = 0 Then Exit Sub

    ND_AddUniqueCollectionValue _
        target, "E:" & exactKey

    relaxedKey = ND_RelaxedDocumentKey( _
        documentValue)

    If Len(relaxedKey) > 0 Then

        ND_AddUniqueCollectionValue _
            target, "R:" & relaxedKey

    End If

End Sub

Private Sub ND_AddUniqueCollectionValue( _
    ByVal target As Collection, _
    ByVal newValue As String)

    Dim currentValue As Variant

    If Len(newValue) = 0 Then Exit Sub

    For Each currentValue In target

        If StrComp( _
            CStr(currentValue), newValue, _
            vbTextCompare) = 0 Then

            Exit Sub

        End If

    Next currentValue

    target.Add newValue

End Sub

Private Function ND_RelaxedDocumentKey( _
    ByVal documentValue As Variant) As String

    Dim documentText As String

    documentText = UCase$( _
        ND_SafeText(documentValue))

    If Len(documentText) = 0 Then Exit Function

    documentText = ND_StripFinancialYear(documentText)
    documentText = ND_AlphaNumeric(documentText)
    documentText = ND_TrimZeroRuns(documentText)

    ND_RelaxedDocumentKey = documentText

End Function

Private Function ND_StripFinancialYear( _
    ByVal sourceText As String) As String

    Dim expression As Object

    Set expression = CreateObject( _
        "VBScript.RegExp")

    expression.Global = True
    expression.IgnoreCase = True

    'Examples removed:
    '25-26, 2025-26, 25/2026, 2025/2026
    expression.Pattern = _
        "(^|[^0-9])((20)?[1-4][0-9])\s*[-/]\s*((20)?[1-4][0-9])([^0-9]|$)"

    ND_StripFinancialYear = _
        expression.Replace(sourceText, "$1$6")

End Function

Private Function ND_TrimZeroRuns( _
    ByVal sourceText As String) As String

    Dim result As String
    Dim digitRun As String
    Dim i As Long
    Dim currentCharacter As String

    For i = 1 To Len(sourceText) + 1

        currentCharacter = _
            Mid$(sourceText, i, 1)

        If Len(currentCharacter) > 0 And _
           currentCharacter Like "[0-9]" Then

            digitRun = digitRun & currentCharacter

        Else

            Do While Len(digitRun) > 1 And _
                     Left$(digitRun, 1) = "0"

                digitRun = Mid$(digitRun, 2)

            Loop

            result = result & digitRun
            digitRun = vbNullString

            If Len(currentCharacter) > 0 Then
                result = result & currentCharacter
            End If

        End If

    Next i

    ND_TrimZeroRuns = result

End Function

'===========================================================
' VENDOR RESOLUTION
'===========================================================
Private Function ND_ResolveGSTINFromVendor( _
    ByVal vendorName As String, _
    ByRef confidence As Double) As String

    Dim vendorKey As String
    Dim dictionaryKey As Variant
    Dim mappedGSTIN As String

    Dim bestGSTIN As String
    Dim bestScore As Double
    Dim secondScore As Double
    Dim currentScore As Double

    vendorKey = ND_VendorCanon(vendorName)
    confidence = 0

    If Len(vendorKey) = 0 Then Exit Function

    If gResolveCache.Exists(vendorKey) Then

        ND_ResolveGSTINFromVendor = _
            CStr(gResolveCache(vendorKey))

        If Len(ND_ResolveGSTINFromVendor) > 0 Then
            confidence = 1
        End If

        Exit Function

    End If

    If gAliasGSTIN.Exists(vendorKey) Then

        mappedGSTIN = _
            CStr(gAliasGSTIN(vendorKey))

        If mappedGSTIN <> AMBIGUOUS_VALUE Then

            ND_ResolveGSTINFromVendor = mappedGSTIN
            confidence = 1

        End If

        gResolveCache(vendorKey) = _
            ND_ResolveGSTINFromVendor

        Exit Function

    End If

    If Len(vendorKey) < 6 Then

        gResolveCache(vendorKey) = vbNullString
        Exit Function

    End If

    For Each dictionaryKey In gAliasGSTIN.keys

        mappedGSTIN = _
            CStr(gAliasGSTIN(CStr(dictionaryKey)))

        If mappedGSTIN <> AMBIGUOUS_VALUE Then

            If Abs( _
                Len(CStr(dictionaryKey)) - _
                Len(vendorKey)) <= 5 Then

                currentScore = ND_CanonSimilarity( _
                    vendorKey, CStr(dictionaryKey))

                If currentScore > bestScore Then

                    If Len(bestGSTIN) > 0 And _
                       bestGSTIN <> mappedGSTIN Then

                        secondScore = bestScore

                    End If

                    bestScore = currentScore
                    bestGSTIN = mappedGSTIN

                ElseIf mappedGSTIN <> bestGSTIN And _
                       currentScore > secondScore Then

                    secondScore = currentScore

                End If

            End If

        End If

    Next dictionaryKey

    If bestScore >= gFuzzyMinimum And _
       bestScore - secondScore >= gFuzzyGap Then

        ND_ResolveGSTINFromVendor = bestGSTIN
        confidence = bestScore

    End If

    gResolveCache(vendorKey) = _
        ND_ResolveGSTINFromVendor

End Function

Private Function ND_PreferredVendorName( _
    ByVal gstin As String, _
    ByVal currentName As String, _
    ByRef confidence As Double) As String

    Dim preferredName As String

    confidence = 0
    gstin = ND_NormalizeGSTIN(gstin)

    If Not gPreferredName.Exists(gstin) Then
        Exit Function
    End If

    preferredName = _
        CStr(gPreferredName(gstin))

    If Len(Trim$(currentName)) = 0 Then

        ND_PreferredVendorName = preferredName
        confidence = 1

        Exit Function

    End If

    confidence = ND_VendorSimilarity( _
        currentName, preferredName)

    If confidence >= NAME_REPLACE_MIN Then
        ND_PreferredVendorName = preferredName
    End If

End Function

'===========================================================
' VENDOR NORMALIZATION
'===========================================================
Private Function ND_VendorCanon( _
    ByVal vendorName As Variant) As String

    Dim sourceText As String
    Dim cleanText As String
    Dim wordParts As Variant
    Dim wordValue As Variant
    Dim wordText As String

    Dim result As String
    Dim i As Long
    Dim currentCharacter As String

    sourceText = UCase$( _
        ND_SafeText(vendorName))

    If Len(sourceText) = 0 Then Exit Function

    sourceText = Replace( _
        sourceText, "&", " AND ")

    sourceText = Replace( _
        sourceText, "(P)", " PRIVATE ")

    If Left$( _
        Replace(sourceText, " ", ""), 3) = "M/S" Then

        sourceText = Mid$(sourceText, 4)

    End If

    For i = 1 To Len(sourceText)

        currentCharacter = _
            Mid$(sourceText, i, 1)

        If currentCharacter Like "[A-Z0-9]" Then
            cleanText = cleanText & currentCharacter
        Else
            cleanText = cleanText & " "
        End If

    Next i

    Do While InStr(cleanText, "  ") > 0
        cleanText = Replace(cleanText, "  ", " ")
    Loop

    wordParts = Split(Trim$(cleanText), " ")

    For Each wordValue In wordParts

        wordText = ND_NormalizeVendorWord( _
            CStr(wordValue))

        If Len(wordText) > 0 Then

            If Not ND_IsVendorNoiseWord(wordText) Then
                result = result & wordText
            End If

        End If

    Next wordValue

    ND_VendorCanon = result

End Function

Private Function ND_NormalizeVendorWord( _
    ByVal wordText As String) As String

    If Len(wordText) > 5 And _
       Right$(wordText, 3) = "IES" Then

        wordText = _
            Left$(wordText, _
            Len(wordText) - 3) & "Y"

    ElseIf Len(wordText) > 3 And _
           Right$(wordText, 1) = "S" And _
           Right$(wordText, 2) <> "SS" Then

        wordText = Left$( _
            wordText, Len(wordText) - 1)

    End If

    Select Case wordText

        Case "ENGG", "ENGR", "ENGRG"
            wordText = "ENGINEERING"

        Case "CORPORATION"
            wordText = "CORP"

    End Select

    ND_NormalizeVendorWord = wordText

End Function

Private Function ND_IsVendorNoiseWord( _
    ByVal wordText As String) As Boolean

    Select Case wordText

        Case "PRIVATE", "PVT", _
             "LIMITED", "LTD", _
             "LLP", "INDIA", _
             "CO", "COMPANY", _
             "THE", "AND", _
             "OPC", "LT", "PL"

            ND_IsVendorNoiseWord = True

    End Select

End Function

Private Function ND_VendorSimilarity( _
    ByVal firstName As String, _
    ByVal secondName As String) As Double

    ND_VendorSimilarity = _
        ND_CanonSimilarity( _
            ND_VendorCanon(firstName), _
            ND_VendorCanon(secondName))

End Function

Private Function ND_CanonSimilarity( _
    ByVal firstKey As String, _
    ByVal secondKey As String) As Double

    Dim maximumLength As Long

    If Len(firstKey) = 0 Or _
       Len(secondKey) = 0 Then
        Exit Function
    End If

    If firstKey = secondKey Then

        ND_CanonSimilarity = 1
        Exit Function

    End If

    maximumLength = Len(firstKey)

    If Len(secondKey) > maximumLength Then
        maximumLength = Len(secondKey)
    End If

    ND_CanonSimilarity = _
        1 - CDbl(ND_LevenshteinDistance( _
            firstKey, secondKey)) / _
            CDbl(maximumLength)

End Function

Private Function ND_LevenshteinDistance( _
    ByVal firstText As String, _
    ByVal secondText As String) As Long

    Dim previousValues() As Long
    Dim currentValues() As Long

    Dim i As Long
    Dim j As Long
    Dim cost As Long
    Dim bestValue As Long

    If Len(firstText) > 100 Then
        firstText = Left$(firstText, 100)
    End If

    If Len(secondText) > 100 Then
        secondText = Left$(secondText, 100)
    End If

    If Len(firstText) = 0 Then

        ND_LevenshteinDistance = _
            Len(secondText)

        Exit Function

    End If

    If Len(secondText) = 0 Then

        ND_LevenshteinDistance = _
            Len(firstText)

        Exit Function

    End If

    ReDim previousValues(0 To Len(secondText))
    ReDim currentValues(0 To Len(secondText))

    For j = 0 To Len(secondText)
        previousValues(j) = j
    Next j

    For i = 1 To Len(firstText)

        currentValues(0) = i

        For j = 1 To Len(secondText)

            If Mid$(firstText, i, 1) = _
               Mid$(secondText, j, 1) Then
                cost = 0
            Else
                cost = 1
            End If

            bestValue = previousValues(j) + 1

            If currentValues(j - 1) + 1 < bestValue Then
                bestValue = currentValues(j - 1) + 1
            End If

            If previousValues(j - 1) + cost < bestValue Then
                bestValue = previousValues(j - 1) + cost
            End If

            currentValues(j) = bestValue

        Next j

        For j = 0 To Len(secondText)
            previousValues(j) = currentValues(j)
        Next j

    Next i

    ND_LevenshteinDistance = _
        previousValues(Len(secondText))

End Function

'===========================================================
' DATE NORMALIZATION
'===========================================================
Private Sub ND_NormalizeDateItem( _
    ByVal sheetName As String, _
    ByVal sheetRow As Long, _
    ByVal fieldName As String, _
    ByRef valueItem As Variant, _
    ByVal referenceGSTIN As String)

    Dim parsedDate As Double
    Dim oldValue As Variant

    parsedDate = ND_ParseDateValue(valueItem)

    If parsedDate <= 0 Then Exit Sub

    If Not ND_SameDateValue( _
        valueItem, parsedDate) Then

        oldValue = valueItem
        valueItem = parsedDate

        ND_AddLog _
            sheetName, sheetRow, _
            fieldName, oldValue, parsedDate, _
            "Converted to true Excel date", _
            1, False, referenceGSTIN

    End If

End Sub

Private Function ND_ParseDateValue( _
    ByVal inputValue As Variant) As Double

    Dim inputText As String
    Dim dateParts As Variant

    Dim yearNumber As Long
    Dim monthNumber As Long
    Dim dayNumber As Long
    Dim numericValue As Double
    Dim firstSpace As Long

    On Error GoTo InvalidDate

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then
        Exit Function
    End If

    If VarType(inputValue) = vbDate Then

        ND_ParseDateValue = _
            CLng(CDate(inputValue))

        Exit Function

    End If

    If IsNumeric(inputValue) Then

        numericValue = CDbl(inputValue)

        If numericValue > 20000 And _
           numericValue < 100000 Then

            ND_ParseDateValue = CLng(numericValue)
            Exit Function

        End If

    End If

    inputText = ND_SafeText(inputValue)

    If Len(inputText) = 0 Then Exit Function

    firstSpace = InStr(1, inputText, " ")

    'Keep text such as "21 Jan 2026" intact.
    If firstSpace > 0 Then

        If UBound(Split(inputText, " ")) > 2 Then
            inputText = Left$( _
                inputText, firstSpace - 1)
        End If

    End If

    inputText = Replace(inputText, ".", "-")
    inputText = Replace(inputText, "/", "-")
    inputText = Replace(inputText, "\", "-")
    inputText = Replace(inputText, ",", " ")

    Do While InStr(inputText, "  ") > 0
        inputText = Replace(inputText, "  ", " ")
    Loop

    If InStr(inputText, "-") = 0 Then

        dateParts = Split(inputText, " ")

        If UBound(dateParts) = 2 Then
            inputText = _
                dateParts(0) & "-" & _
                dateParts(1) & "-" & _
                dateParts(2)
        End If

    End If

    dateParts = Split(inputText, "-")

    If UBound(dateParts) = 2 Then

        If Len(CStr(dateParts(0))) = 4 Then

            yearNumber = CLng(dateParts(0))
            monthNumber = ND_MonthNumber(dateParts(1))
            dayNumber = CLng(dateParts(2))

        Else

            dayNumber = CLng(dateParts(0))
            monthNumber = ND_MonthNumber(dateParts(1))
            yearNumber = CLng(dateParts(2))

            If yearNumber < 100 Then
                yearNumber = 2000 + yearNumber
            End If

        End If

        If yearNumber > 0 And _
           monthNumber > 0 And _
           dayNumber > 0 Then

            ND_ParseDateValue = _
                ND_ValidatedDateSerial( _
                    yearNumber, _
                    monthNumber, _
                    dayNumber)

            Exit Function

        End If

    End If

    If IsDate(inputValue) Then
        ND_ParseDateValue = CLng(CDate(inputValue))
    End If

    Exit Function

InvalidDate:
    ND_ParseDateValue = 0

End Function

Private Function ND_MonthNumber( _
    ByVal monthValue As Variant) As Long

    Dim monthText As String

    monthText = UCase$( _
        Trim$(CStr(monthValue)))

    If IsNumeric(monthText) Then

        ND_MonthNumber = CLng(monthText)
        Exit Function

    End If

    monthText = Left$(monthText, 3)

    Select Case monthText

        Case "JAN": ND_MonthNumber = 1
        Case "FEB": ND_MonthNumber = 2
        Case "MAR": ND_MonthNumber = 3
        Case "APR": ND_MonthNumber = 4
        Case "MAY": ND_MonthNumber = 5
        Case "JUN": ND_MonthNumber = 6
        Case "JUL": ND_MonthNumber = 7
        Case "AUG": ND_MonthNumber = 8
        Case "SEP": ND_MonthNumber = 9
        Case "OCT": ND_MonthNumber = 10
        Case "NOV": ND_MonthNumber = 11
        Case "DEC": ND_MonthNumber = 12

    End Select

End Function

Private Function ND_ValidatedDateSerial( _
    ByVal yearNumber As Long, _
    ByVal monthNumber As Long, _
    ByVal dayNumber As Long) As Double

    Dim parsedDate As Date

    On Error GoTo InvalidDate

    parsedDate = DateSerial( _
        yearNumber, monthNumber, dayNumber)

    If Year(parsedDate) = yearNumber And _
       Month(parsedDate) = monthNumber And _
       Day(parsedDate) = dayNumber Then

        ND_ValidatedDateSerial = CLng(parsedDate)

    End If

    Exit Function

InvalidDate:
    ND_ValidatedDateSerial = 0

End Function

Private Function ND_SameDateValue( _
    ByVal existingValue As Variant, _
    ByVal parsedDate As Double) As Boolean

    If IsNumeric(existingValue) Then

        ND_SameDateValue = _
            CLng(CDbl(existingValue)) = _
            CLng(parsedDate)

    ElseIf IsDate(existingValue) Then

        ND_SameDateValue = _
            CLng(CDate(existingValue)) = _
            CLng(parsedDate)

    End If

End Function

'===========================================================
' ARRAY AND RANGE HELPERS
'===========================================================
Private Function ND_ReadColumn( _
    ByVal ws As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal columnNumber As Long) As Variant

    Dim sourceValue As Variant
    Dim oneCell(1 To 1, 1 To 1) As Variant

    sourceValue = ws.Range( _
        ws.Cells(firstRow, columnNumber), _
        ws.Cells(lastRow, columnNumber)).Value2

    If IsArray(sourceValue) Then

        ND_ReadColumn = sourceValue

    Else

        oneCell(1, 1) = sourceValue
        ND_ReadColumn = oneCell

    End If

End Function

Private Function ND_ReadOptionalColumn( _
    ByVal ws As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal columnNumber As Long) As Variant

    Dim blankValues() As Variant
    Dim rowCount As Long

    If columnNumber > 0 Then

        ND_ReadOptionalColumn = _
            ND_ReadColumn( _
                ws, firstRow, lastRow, columnNumber)

    Else

        rowCount = lastRow - firstRow + 1

        ReDim blankValues(1 To rowCount, 1 To 1)

        ND_ReadOptionalColumn = blankValues

    End If

End Function

Private Sub ND_WriteColumn( _
    ByVal ws As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal columnNumber As Long, _
    ByRef dataValues As Variant)

    ws.Range( _
        ws.Cells(firstRow, columnNumber), _
        ws.Cells(lastRow, columnNumber)).Value2 = dataValues

End Sub

Private Sub ND_WriteOptionalColumn( _
    ByVal ws As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal columnNumber As Long, _
    ByRef dataValues As Variant)

    If columnNumber > 0 Then

        ND_WriteColumn _
            ws, firstRow, lastRow, _
            columnNumber, dataValues

    End If

End Sub

'===========================================================
' GENERAL HELPERS
'===========================================================
Private Function ND_NormalizeGSTIN( _
    ByVal inputValue As Variant) As String

    ND_NormalizeGSTIN = _
        ND_AlphaNumeric(inputValue)

End Function

Private Function ND_IsValidGSTIN( _
    ByVal inputValue As Variant) As Boolean

    Dim gstin As String

    gstin = ND_NormalizeGSTIN(inputValue)

    ND_IsValidGSTIN = _
        Len(gstin) = 15 And _
        gstin Like _
        "##[A-Z][A-Z][A-Z][A-Z][A-Z]####[A-Z][A-Z0-9]Z[A-Z0-9]"

End Function

Private Function ND_AlphaNumeric( _
    ByVal inputValue As Variant) As String

    Dim sourceText As String
    Dim result As String
    Dim i As Long
    Dim currentCharacter As String

    sourceText = UCase$( _
        ND_SafeText(inputValue))

    For i = 1 To Len(sourceText)

        currentCharacter = _
            Mid$(sourceText, i, 1)

        If currentCharacter Like "[A-Z0-9]" Then
            result = result & currentCharacter
        End If

    Next i

    ND_AlphaNumeric = result

End Function

Private Function ND_SafeText( _
    ByVal inputValue As Variant) As String

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then
        Exit Function
    End If

    ND_SafeText = Trim$(CStr(inputValue))

End Function

Private Function ND_NewDictionary() As Object

    Set ND_NewDictionary = _
        CreateObject("Scripting.Dictionary")

    ND_NewDictionary.CompareMode = vbTextCompare

End Function

Private Function ND_TrySheet( _
    ByVal sheetName As String) As Worksheet

    On Error Resume Next
    Set ND_TrySheet = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

End Function

'Returns every GSTR dump sheet that exists AND has data rows.
'GSTR-2B is listed first, then GSTR-2A. A missing or empty
'sheet is skipped silently; the note describes what happened.
Private Function ND_CollectGSTSheets( _
    ByRef sheetNote As String) As Collection

    Dim result As New Collection
    Dim sheetNames As Variant
    Dim nameValue As Variant
    Dim ws As Worksheet
    Dim usedList As String
    Dim skippedList As String

    sheetNames = Array(GST_SHEET_2B, GST_SHEET_2A)

    For Each nameValue In sheetNames

        Set ws = ND_TrySheet(CStr(nameValue))

        If ws Is Nothing Then

            skippedList = skippedList & ", " & CStr(nameValue) & _
                " (not found)"

        ElseIf ND_LastUsedRow(ws) < FIRST_DATA_ROW Then

            skippedList = skippedList & ", " & CStr(nameValue) & _
                " (no data)"

        Else

            result.Add ws
            usedList = usedList & ", " & CStr(nameValue)

        End If

    Next nameValue

    If Len(usedList) > 0 Then
        sheetNote = "GSTR sheets used: " & Mid$(usedList, 3)
    End If

    If Len(skippedList) > 0 Then

        If Len(sheetNote) > 0 Then
            sheetNote = sheetNote & vbCrLf
        End If

        sheetNote = sheetNote & "Skipped: " & Mid$(skippedList, 3)

    End If

    Set ND_CollectGSTSheets = result

End Function

Private Function ND_LastUsedRow( _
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
        ND_LastUsedRow = HEADER_ROW
    Else
        ND_LastUsedRow = lastCell.Row
    End If

End Function

'===========================================================
' LOGGING
'===========================================================
Private Sub ND_AddLog( _
    ByVal sheetName As String, _
    ByVal sheetRow As Long, _
    ByVal fieldName As String, _
    ByVal oldValue As Variant, _
    ByVal newValue As Variant, _
    ByVal ruleText As String, _
    ByVal confidence As Double, _
    ByVal reviewRequired As Boolean, _
    ByVal referenceGSTIN As String)

    If ND_SafeText(oldValue) = _
       ND_SafeText(newValue) Then
        Exit Sub
    End If

    gLog.Add Array( _
        Now, _
        sheetName, _
        sheetRow, _
        fieldName, _
        ND_SafeText(oldValue), _
        ND_SafeText(newValue), _
        ruleText, _
        confidence, _
        IIf(reviewRequired, "YES", "NO"), _
        referenceGSTIN)

End Sub

Private Sub ND_WriteNormalizationLog()

    Dim ws As Worksheet
    Dim outputData() As Variant
    Dim logItem As Variant

    Dim lastRow As Long
    Dim rowNumber As Long
    Dim columnNumber As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(LOG_SHEET)
    On Error GoTo 0

    If ws Is Nothing Then

        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets( _
                ThisWorkbook.Worksheets.Count))

        ws.name = LOG_SHEET

    End If

    lastRow = ND_LastUsedRow(ws)

    If lastRow >= 2 Then
        ws.Range("A2:J" & lastRow).ClearContents
    End If

    ws.Range("A1:J1").value = Array( _
        "Run Timestamp", _
        "Sheet", _
        "Row", _
        "Field", _
        "Old Value", _
        "New Value", _
        "Rule", _
        "Confidence", _
        "Review Required", _
        "Reference GSTIN")

    If gLog.Count > 0 Then

        ReDim outputData( _
            1 To gLog.Count, 1 To 10)

        For rowNumber = 1 To gLog.Count

            logItem = gLog(rowNumber)

            For columnNumber = 0 To 9

                outputData( _
                    rowNumber, _
                    columnNumber + 1) = _
                    logItem(columnNumber)

            Next columnNumber

        Next rowNumber

        ws.Range("A2").Resize( _
            gLog.Count, 10).value = outputData

    End If

    With ws.Range("A1:J1")

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(29, 35, 48)
        .WrapText = True

    End With

    ws.Columns("A:A").numberFormat = _
        "dd-mmm-yyyy hh:mm:ss"

    ws.Columns("H:H").numberFormat = "0.00"
    ws.Columns("A:J").AutoFit
    ws.Columns("E:G").columnWidth = 40
    ws.Columns("E:G").WrapText = True

End Sub

