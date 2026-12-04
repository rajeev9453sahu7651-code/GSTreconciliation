Attribute VB_Name = "modSAPDumpImport"
Option Explicit

'==========================================================
' CONFIG-DRIVEN SAP IMPORTER
'
' Public procedures:
'   Import_SAP_Dump
'   Import_SAP_Regular_Invoices
'   Import_SAP_CN_DN
'   Install_SAP_Import_Buttons
'
' Configuration tables:
'   tblSAPSourceProfiles
'   tblSAPFieldMapping
'   tblSAPValueMap
'   tblSAPImportSettings
'
' Import behavior:
'   - Regular invoices and CN/DN use separate import buttons.
'   - Both categories are stored together in SAP Dump.
'   - Reimport replaces only the selected category.
'   - All original source columns are preserved.
'   - Standard fields are created from SAP_Mapping rules.
'   - Values only are imported.
'==========================================================

Private Const CFG_SHEET As String = "SAP_Mapping"

Private Const TBL_PROFILES As String = _
    "tblSAPSourceProfiles"

Private Const TBL_FIELDS As String = _
    "tblSAPFieldMapping"

Private Const TBL_VALUES As String = _
    "tblSAPValueMap"

Private Const TBL_SETTINGS As String = _
    "tblSAPImportSettings"

Private Const STAGE_SHEET As String = _
    "~SAP_Config_Stage"
    
Private Const MISSING_SUPPLIER_PREFIX As String = _
    "MISSINGGSTINROW"


'==========================================================
' BACKWARD-COMPATIBILITY PROCEDURE
'==========================================================
Public Sub Import_SAP_Dump()

    Import_SAP_Regular_Invoices

End Sub


'==========================================================
' PUBLIC IMPORT PROCEDURES
'==========================================================
Public Sub Import_SAP_Regular_Invoices()

    SAPCFG_RunImport "REGULAR"

End Sub


Public Sub Import_SAP_CN_DN()

    SAPCFG_RunImport "CN_DN"

End Sub


'==========================================================
' INSTALL / REINSTALL IMPORT BUTTONS
'==========================================================
Public Sub Install_SAP_Import_Buttons()

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets( _
        SAPCFG_SettingText("Button Sheet", "Control"))

    SAPCFG_CreateButton _
        ws, _
        "btnImportSAPRegular", _
        ws.Range("B3"), _
        "Import Regular SAP", _
        "Import_SAP_Regular_Invoices"

    SAPCFG_CreateButton _
        ws, _
        "btnImportSAPCNDN", _
        ws.Range("B4"), _
        "Import SAP CN / DN", _
        "Import_SAP_CN_DN"

    MsgBox _
        "The regular SAP and CN/DN import buttons " & _
        "have been installed.", _
        vbInformation, _
        "SAP Import Buttons"

End Sub


'==========================================================
' MAIN GENERIC IMPORT ENGINE
'==========================================================
Private Sub SAPCFG_RunImport( _
    ByVal profileName As String)

    Dim wbTarget As Workbook
    Dim wbSource As Workbook

    Dim wsTarget As Worksheet
    Dim wsStage As Worksheet
    Dim wsSource As Worksheet

    Dim settings As Object
    Dim profile As Object

    Dim fieldRules As Collection
    Dim valueRules As Collection
    Dim files As Collection
    Dim blocks As Collection

    Dim masterHeaders As Collection
    Dim masterMap As Object

    Dim blockItem As Variant
    Dim fileItem As Variant

    Dim headerRow As Long
    Dim lastRow As Long
    Dim lastColumn As Long

    Dim headerScanRows As Long
    Dim chunkSize As Long

    Dim preserveUnknownHeaders As Boolean
    Dim replaceCategory As Boolean

    Dim targetSheetName As String
    Dim recordCategory As String
    Dim legacyBlankCategory As String

    Dim totalImportRows As Long
    Dim importedRows As Long
    Dim preservedRows As Long
    Dim nextStageRow As Long

    Dim batchID As String
    Dim fileBatchText As String
    Dim runDate As Date

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim oldStatusBar As Variant

    Dim settingsChanged As Boolean
    Dim completedSuccessfully As Boolean
    Dim errorMessage As String
    Dim answer As VbMsgBoxResult

    On Error GoTo ImportError

    profileName = UCase$(Trim$(profileName))

    Set wbTarget = ThisWorkbook
    Set settings = SAPCFG_LoadSettings()
    Set profile = SAPCFG_LoadProfile(profileName)

    If profile Is Nothing Then

        Err.Raise _
            vbObjectError + 6401, _
            "SAPCFG_RunImport", _
            "SAP import profile '" & profileName & _
            "' was not found in " & TBL_PROFILES & "."

    End If

    If Not SAPCFG_ToBoolean( _
        profile("Enabled"), False) Then

        MsgBox _
            "The SAP profile '" & profileName & _
            "' is disabled in " & TBL_PROFILES & ".", _
            vbInformation, _
            "SAP Import"

        Exit Sub

    End If

    Set fieldRules = _
        SAPCFG_LoadFieldRules(profileName)

    Set valueRules = _
        SAPCFG_LoadValueRules(profileName)

    Set files = _
        SAPCFG_SelectFiles(profileName)

    If files Is Nothing Then Exit Sub
    If files.Count = 0 Then Exit Sub

    targetSheetName = _
        SAPCFG_DictionaryText( _
            settings, _
            "Target Sheet", _
            "SAP Dump")

    headerScanRows = _
        SAPCFG_DictionaryLong( _
            settings, _
            "Header Scan Rows", _
            10)

    chunkSize = _
        SAPCFG_DictionaryLong( _
            settings, _
            "Chunk Size", _
            5000)

    If chunkSize < 100 Then chunkSize = 100

    preserveUnknownHeaders = _
        SAPCFG_DictionaryBoolean( _
            settings, _
            "Preserve Unknown Headers", _
            True)

    replaceCategory = _
        SAPCFG_DictionaryBoolean( _
            settings, _
            "Replace Category On Import", _
            True)

    legacyBlankCategory = _
        SAPCFG_DictionaryText( _
            settings, _
            "Legacy Blank Category", _
            "REGULAR")

    recordCategory = _
        SAPCFG_SafeText( _
            profile("Record Category"))

    If Len(recordCategory) = 0 Then

        Err.Raise _
            vbObjectError + 6402, _
            "SAPCFG_RunImport", _
            "Record Category is blank for profile '" & _
            profileName & "'."

    End If

    Set wsTarget = _
        SAPCFG_GetOrCreateSheet( _
            wbTarget, targetSheetName)

    runDate = Now

    batchID = _
        profileName & "_" & _
        Format$(runDate, "yyyymmdd_hhnnss")

    fileBatchText = SAPCFG_JoinFileNames(files)

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts
    oldStatusBar = Application.StatusBar

    settingsChanged = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = _
        "Preparing " & profileName & " SAP import..."

    '------------------------------------------------------
    ' Build initial union headers from SAP Dump.
    '------------------------------------------------------
    Set masterHeaders = New Collection

    Set masterMap = _
        CreateObject("Scripting.Dictionary")

    masterMap.CompareMode = vbTextCompare

    SAPCFG_AddExistingHeaders _
        wsTarget, _
        masterHeaders, _
        masterMap

    SAPCFG_AddConfiguredHeaders _
        fieldRules, _
        settings, _
        masterHeaders, _
        masterMap

    '------------------------------------------------------
    ' First pass:
    ' Validate every selected file and add all raw headers.
    '------------------------------------------------------
    For Each fileItem In files

        Application.StatusBar = _
            "Validating " & Dir$(CStr(fileItem)) & "..."

        If StrComp( _
            CStr(fileItem), _
            wbTarget.FullName, _
            vbTextCompare) = 0 Then

            Err.Raise _
                vbObjectError + 6403, _
                "SAPCFG_RunImport", _
                "Please select an external SAP file, " & _
                "not this reconciliation workbook."

        End If

        Set wbSource = Workbooks.Open( _
            fileName:=CStr(fileItem), _
            UpdateLinks:=0, _
            ReadOnly:=True, _
            AddToMru:=False)

        Set blocks = SAPCFG_FindSourceBlocks( _
            wbSource, _
            profile, _
            headerScanRows)

        If blocks.Count = 0 Then

            Err.Raise _
                vbObjectError + 6404, _
                "SAPCFG_RunImport", _
                "No worksheet matching profile '" & _
                profileName & "' was found in:" & _
                vbCrLf & CStr(fileItem)

        End If

        For Each blockItem In blocks

            Set wsSource = _
                wbSource.Worksheets(CStr(blockItem(0)))

            headerRow = CLng(blockItem(1))

            lastRow = SAPCFG_LastUsedRow(wsSource)

            lastColumn = _
                SAPCFG_LastHeaderColumn( _
                    wsSource, headerRow)

            SAPCFG_ValidateRequiredRules _
                wsSource, _
                headerRow, _
                fieldRules

            If preserveUnknownHeaders Then

                SAPCFG_AddSourceHeaders _
                    wsSource, _
                    headerRow, _
                    lastColumn, _
                    masterHeaders, _
                    masterMap

            End If

            If lastRow > headerRow Then

                totalImportRows = _
                    totalImportRows + _
                    (lastRow - headerRow)

            End If

        Next blockItem

        wbSource.Close SaveChanges:=False
        Set wbSource = Nothing

    Next fileItem

    If totalImportRows = 0 Then

        Err.Raise _
            vbObjectError + 6405, _
            "SAPCFG_RunImport", _
            "The selected SAP files contain no data rows."

    End If

    '------------------------------------------------------
    ' Create the staging sheet only after validation.
    '------------------------------------------------------
    SAPCFG_DeleteSheetIfExists _
        wbTarget, STAGE_SHEET

    Set wsStage = wbTarget.Worksheets.Add( _
        After:=wbTarget.Worksheets( _
            wbTarget.Worksheets.Count))

    wsStage.name = STAGE_SHEET

    SAPCFG_WriteHeaderRow _
        wsStage, masterHeaders

    nextStageRow = 2

    '------------------------------------------------------
    ' Preserve the category not currently being replaced.
    '------------------------------------------------------
    If replaceCategory Then

        preservedRows = SAPCFG_CopyPreservedRows( _
            wsTarget, _
            wsStage, _
            masterMap, _
            recordCategory, _
            legacyBlankCategory, _
            chunkSize, _
            nextStageRow)

    Else

        preservedRows = SAPCFG_CopyAllExistingRows( _
            wsTarget, _
            wsStage, _
            masterMap, _
            legacyBlankCategory, _
            chunkSize, _
            nextStageRow)

    End If

    '------------------------------------------------------
    ' Second pass:
    ' Read, transform and append all source rows.
    '------------------------------------------------------
    For Each fileItem In files

        Application.StatusBar = _
            "Importing " & Dir$(CStr(fileItem)) & "..."

        Set wbSource = Workbooks.Open( _
            fileName:=CStr(fileItem), _
            UpdateLinks:=0, _
            ReadOnly:=True, _
            AddToMru:=False)

        Set blocks = SAPCFG_FindSourceBlocks( _
            wbSource, _
            profile, _
            headerScanRows)

        For Each blockItem In blocks

            Set wsSource = _
                wbSource.Worksheets(CStr(blockItem(0)))

            headerRow = CLng(blockItem(1))

            importedRows = importedRows + _
                SAPCFG_AppendSourceSheet( _
                    wsSource, _
                    headerRow, _
                    CStr(fileItem), _
                    profileName, _
                    profile, _
                    fieldRules, _
                    valueRules, _
                    masterMap, _
                    wsStage, _
                    nextStageRow, _
                    chunkSize, _
                    runDate, _
                    batchID)

        Next blockItem

        wbSource.Close SaveChanges:=False
        Set wbSource = Nothing

    Next fileItem

    If importedRows = 0 Then

        Err.Raise _
            vbObjectError + 6406, _
            "SAPCFG_RunImport", _
            "No nonblank SAP rows were imported."

    End If

    '------------------------------------------------------
    ' Replace SAP Dump only after staging is complete.
    '------------------------------------------------------
    Application.StatusBar = _
        "Updating combined SAP Dump..."

    SAPCFG_CopyStageToTarget _
        wsStage, _
        wsTarget, _
        chunkSize

    SAPCFG_FormatTarget _
        wsTarget, masterMap

    SAPCFG_DeleteSheetIfExists _
        wbTarget, STAGE_SHEET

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

    If settingsChanged Then

        Application.Calculation = oldCalculation
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEnableEvents
        Application.DisplayAlerts = oldDisplayAlerts
        Application.StatusBar = oldStatusBar

    End If

    Application.CutCopyMode = False

    On Error GoTo 0

    If completedSuccessfully Then

    Application.CalculateFull

    answer = MsgBox( _
        profileName & " SAP import completed." & _
        vbCrLf & vbCrLf & _
        "Rows imported: " & _
        Format$(importedRows, "#,##0") & vbCrLf & _
        "Rows retained from the other category: " & _
        Format$(preservedRows, "#,##0") & vbCrLf & _
        "Combined sheet: " & targetSheetName & _
        vbCrLf & vbCrLf & _
        "Run Base Reconciliation now?", _
        vbYesNo + vbInformation, _
        "SAP Import Complete")

    If answer = vbYes Then

        On Error GoTo ReconciliationError

        Application.run _
            "'" & Replace( _
                ThisWorkbook.name, _
                "'", "''") & _
            "'!Build_Base_Reconciliation"

    End If

ElseIf Len(errorMessage) > 0 Then

    On Error Resume Next

    On Error GoTo 0

    MsgBox _
        "The SAP import could not be completed." & _
        vbCrLf & vbCrLf & errorMessage, _
        vbCritical, _
        "SAP Import Error"

        End If
        
        Exit Sub
        
ReconciliationError:
        
        MsgBox _
            "SAP import completed successfully, but Base " & _
            "Reconciliation could not be started." & _
            vbCrLf & vbCrLf & _
            Err.Description, _
            vbExclamation, _
            "Base Reconciliation"
        
        Exit Sub
        
ImportError:
        
        errorMessage = Err.Description
        Resume SafeExit

End Sub


'==========================================================
' SOURCE BLOCK IDENTIFICATION
'==========================================================
Private Function SAPCFG_FindSourceBlocks( _
    ByVal wb As Workbook, _
    ByVal profile As Object, _
    ByVal scanRows As Long) As Collection

    Dim result As New Collection
    Dim ws As Worksheet
    Dim preferredSheet As String
    Dim headerRow As Long

    preferredSheet = _
        SAPCFG_SafeText( _
            profile("Preferred Sheet"))

    If Len(preferredSheet) > 0 Then

        Set ws = SAPCFG_TrySheet( _
            wb, preferredSheet)

        If Not ws Is Nothing Then

            headerRow = SAPCFG_FindHeaderRow( _
                ws, _
                SAPCFG_SafeText( _
                    profile("Required Header Groups")), _
                scanRows)

            If headerRow > 0 Then

                result.Add Array( _
                    ws.name, headerRow)

                Set SAPCFG_FindSourceBlocks = result
                Exit Function

            End If

        End If

    End If

    For Each ws In wb.Worksheets

        headerRow = SAPCFG_FindHeaderRow( _
            ws, _
            SAPCFG_SafeText( _
                profile("Required Header Groups")), _
            scanRows)

        If headerRow > 0 Then

            result.Add Array( _
                ws.name, headerRow)

        End If

    Next ws

    Set SAPCFG_FindSourceBlocks = result

End Function


Private Function SAPCFG_FindHeaderRow( _
    ByVal ws As Worksheet, _
    ByVal requiredGroups As String, _
    ByVal scanRows As Long) As Long

    Dim lastCheckRow As Long
    Dim rowNumber As Long
    Dim headerMap As Object

    lastCheckRow = Application.Min( _
        scanRows, SAPCFG_LastUsedRow(ws))

    For rowNumber = 1 To lastCheckRow

        Set headerMap = SAPCFG_HeaderMap( _
            ws, rowNumber)

        If SAPCFG_HeaderMapMatches( _
            headerMap, requiredGroups) Then

            SAPCFG_FindHeaderRow = rowNumber
            Exit Function

        End If

    Next rowNumber

End Function


Private Function SAPCFG_HeaderMapMatches( _
    ByVal headerMap As Object, _
    ByVal requiredGroups As String) As Boolean

    Dim groups As Variant
    Dim aliases As Variant

    Dim groupItem As Variant
    Dim aliasItem As Variant

    Dim groupMatched As Boolean
    Dim aliasKey As String

    If Len(Trim$(requiredGroups)) = 0 Then
        Exit Function
    End If

    groups = Split(requiredGroups, ";")

    For Each groupItem In groups

        groupMatched = False
        aliases = Split(CStr(groupItem), "|")

        For Each aliasItem In aliases

            aliasKey = SAPCFG_Canonical( _
                CStr(aliasItem))

            If Len(aliasKey) > 0 Then

                If headerMap.Exists(aliasKey) Then

                    groupMatched = True
                    Exit For

                End If

            End If

        Next aliasItem

        If Not groupMatched Then
            Exit Function
        End If

    Next groupItem

    SAPCFG_HeaderMapMatches = True

End Function


'==========================================================
' HEADER UNION
'==========================================================
Private Sub SAPCFG_AddExistingHeaders( _
    ByVal ws As Worksheet, _
    ByVal headers As Collection, _
    ByVal headerMap As Object)

    Dim lastColumn As Long
    Dim columnNumber As Long
    Dim headerText As String

    lastColumn = SAPCFG_LastHeaderColumn(ws, 1)

    For columnNumber = 1 To lastColumn

        headerText = SAPCFG_SafeText( _
            ws.Cells(1, columnNumber).Value2)

        SAPCFG_AddHeader _
            headers, headerMap, headerText

    Next columnNumber

End Sub


Private Sub SAPCFG_AddConfiguredHeaders( _
    ByVal fieldRules As Collection, _
    ByVal settings As Object, _
    ByVal headers As Collection, _
    ByVal headerMap As Object)

    Dim rule As Object
    Dim metadataHeaders As Variant
    Dim item As Variant

    For Each rule In fieldRules

        SAPCFG_AddHeader _
            headers, _
            headerMap, _
            SAPCFG_SafeText( _
                rule("Output Field"))

    Next rule

    metadataHeaders = Split( _
        SAPCFG_DictionaryText( _
            settings, _
            "Metadata Headers", _
            "Source File|Source Sheet|" & _
            "Imported On|Batch ID|Location Source"), _
        "|")

    For Each item In metadataHeaders

        SAPCFG_AddHeader _
            headers, _
            headerMap, _
            Trim$(CStr(item))

    Next item

End Sub


Private Sub SAPCFG_AddSourceHeaders( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long, _
    ByVal lastColumn As Long, _
    ByVal headers As Collection, _
    ByVal headerMap As Object)

    Dim columnNumber As Long
    Dim headerText As String

    For columnNumber = 1 To lastColumn

        headerText = SAPCFG_SafeText( _
            ws.Cells( _
                headerRow, columnNumber).Value2)

        SAPCFG_AddHeader _
            headers, headerMap, headerText

    Next columnNumber

End Sub


Private Sub SAPCFG_AddHeader( _
    ByVal headers As Collection, _
    ByVal headerMap As Object, _
    ByVal headerText As String)

    Dim headerKey As String

    headerText = Trim$(headerText)

    If Len(headerText) = 0 Then Exit Sub

    headerKey = SAPCFG_Canonical(headerText)

    If Len(headerKey) = 0 Then Exit Sub

    If Not headerMap.Exists(headerKey) Then

        headers.Add headerText
        headerMap.Add headerKey, headers.Count

    End If

End Sub


Private Sub SAPCFG_WriteHeaderRow( _
    ByVal ws As Worksheet, _
    ByVal headers As Collection)

    Dim output() As Variant
    Dim i As Long

    ReDim output(1 To 1, 1 To headers.Count)

    For i = 1 To headers.Count
        output(1, i) = headers(i)
    Next i

    ws.Range("A1").Resize( _
        1, headers.Count).Value2 = output

End Sub


'==========================================================
' VALIDATE REQUIRED FIELD RULES
'==========================================================
Private Sub SAPCFG_ValidateRequiredRules( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long, _
    ByVal fieldRules As Collection)

    Dim headerMap As Object
    Dim rule As Object

    Dim transformName As String
    Dim aliases As String
    Dim outputField As String

    Set headerMap = _
        SAPCFG_HeaderMap(ws, headerRow)

    For Each rule In fieldRules

        If SAPCFG_ToBoolean( _
            rule("Required"), False) Then

            transformName = UCase$( _
                SAPCFG_SafeText( _
                    rule("Transform")))

            aliases = SAPCFG_SafeText( _
                rule("Source Aliases"))

            outputField = SAPCFG_SafeText( _
                rule("Output Field"))

            If transformName <> "CONSTANT" Then

                If Len(aliases) = 0 Or _
                   Not SAPCFG_HeaderHasAlias( _
                        headerMap, aliases) Then

                    Err.Raise _
                        vbObjectError + 6410, _
                        "SAPCFG_ValidateRequiredRules", _
                        "Required source field for '" & _
                        outputField & "' was not found in " & _
                        ws.Parent.name & " / " & ws.name & "." & _
                        vbCrLf & _
                        "Configured aliases: " & aliases

                End If

            End If

        End If

    Next rule

End Sub


Private Function SAPCFG_HeaderHasAlias( _
    ByVal headerMap As Object, _
    ByVal aliases As String) As Boolean

    Dim aliasArray As Variant
    Dim aliasItem As Variant
    Dim aliasKey As String

    aliasArray = Split(aliases, "|")

    For Each aliasItem In aliasArray

        aliasKey = SAPCFG_Canonical( _
            CStr(aliasItem))

        If headerMap.Exists(aliasKey) Then

            SAPCFG_HeaderHasAlias = True
            Exit Function

        End If

    Next aliasItem

End Function


'==========================================================
' PRESERVE EXISTING CATEGORIES
'==========================================================
Private Function SAPCFG_CopyPreservedRows( _
    ByVal wsSource As Worksheet, _
    ByVal wsStage As Worksheet, _
    ByVal masterMap As Object, _
    ByVal replacedCategory As String, _
    ByVal legacyBlankCategory As String, _
    ByVal chunkSize As Long, _
    ByRef nextStageRow As Long) As Long

    SAPCFG_CopyPreservedRows = 0

    SAPCFG_CopyPreservedRows = _
        SAPCFG_CopyExistingRows( _
            wsSource, _
            wsStage, _
            masterMap, _
            replacedCategory, _
            legacyBlankCategory, _
            chunkSize, _
            nextStageRow, _
            True, _
            True)

End Function


Private Function SAPCFG_CopyAllExistingRows( _
    ByVal wsSource As Worksheet, _
    ByVal wsStage As Worksheet, _
    ByVal masterMap As Object, _
    ByVal legacyBlankCategory As String, _
    ByVal chunkSize As Long, _
    ByRef nextStageRow As Long) As Long

    SAPCFG_CopyAllExistingRows = _
    SAPCFG_CopyExistingRows( _
        wsSource, _
        wsStage, _
        masterMap, _
        vbNullString, _
        legacyBlankCategory, _
        chunkSize, _
        nextStageRow, _
        False, _
        False)
        
End Function


Private Function SAPCFG_CopyExistingRows( _
    ByVal wsSource As Worksheet, _
    ByVal wsStage As Worksheet, _
    ByVal masterMap As Object, _
    ByVal replacedCategory As String, _
    ByVal legacyBlankCategory As String, _
    ByVal chunkSize As Long, _
    ByRef nextStageRow As Long, _
    ByVal preserveExisting As Boolean, _
    ByVal excludeCategory As Boolean) As Long

    Dim existingHeaderMap As Object

    Dim lastRow As Long
    Dim lastColumn As Long

    Dim sourceStartRow As Long
    Dim sourceEndRow As Long
    Dim rowsInChunk As Long

    Dim inputData As Variant
    Dim outputData() As Variant
    Dim writeData() As Variant

    Dim sourceToMaster() As Long

    Dim rowIndex As Long
    Dim outputRow As Long
    Dim sourceColumn As Long
    Dim masterColumn As Long

    Dim categoryColumn As Long
    Dim invoiceTypeColumn As Long
    Dim masterCategoryColumn As Long
    Dim masterInvoiceTypeColumn As Long

    Dim rowCategory As String
    Dim categoryKey As String
    Dim replacedKey As String
    Dim preserveRow As Boolean

    lastRow = SAPCFG_LastUsedRow(wsSource)
    lastColumn = SAPCFG_LastUsedColumn(wsSource)

    If lastRow < 2 Or lastColumn < 1 Then
        Exit Function
    End If

    Set existingHeaderMap = _
        SAPCFG_HeaderMap(wsSource, 1)

    ReDim sourceToMaster(1 To lastColumn)

    For sourceColumn = 1 To lastColumn

        categoryKey = SAPCFG_Canonical( _
            wsSource.Cells( _
                1, sourceColumn).Value2)

        If masterMap.Exists(categoryKey) Then

            sourceToMaster(sourceColumn) = _
                CLng(masterMap(categoryKey))

        End If

    Next sourceColumn

    categoryKey = SAPCFG_Canonical( _
        "SAP Record Category")

    If existingHeaderMap.Exists(categoryKey) Then

        categoryColumn = _
            CLng(existingHeaderMap(categoryKey))

    End If

    If masterMap.Exists(categoryKey) Then

        masterCategoryColumn = _
            CLng(masterMap(categoryKey))

    End If

    categoryKey = SAPCFG_Canonical( _
        "Invoice Type")

    If existingHeaderMap.Exists(categoryKey) Then

        invoiceTypeColumn = _
            CLng(existingHeaderMap(categoryKey))

    End If

    If masterMap.Exists(categoryKey) Then

        masterInvoiceTypeColumn = _
            CLng(masterMap(categoryKey))

    End If

    replacedKey = _
        SAPCFG_Canonical(replacedCategory)

    For sourceStartRow = 2 _
        To lastRow Step chunkSize

        sourceEndRow = Application.Min( _
            sourceStartRow + chunkSize - 1, _
            lastRow)

        rowsInChunk = _
            sourceEndRow - sourceStartRow + 1

        inputData = wsSource.Range( _
            wsSource.Cells(sourceStartRow, 1), _
            wsSource.Cells( _
                sourceEndRow, _
                lastColumn)).Value2

        ReDim outputData( _
            1 To rowsInChunk, _
            1 To masterMap.Count)

        outputRow = 0

        For rowIndex = 1 To rowsInChunk

            If Not SAPCFG_ArrayRowBlank( _
                inputData, rowIndex, lastColumn) Then

                rowCategory = vbNullString

                If categoryColumn > 0 Then

                    rowCategory = SAPCFG_SafeText( _
                        inputData( _
                            rowIndex, categoryColumn))

                End If

                If Len(rowCategory) = 0 Then
                    rowCategory = legacyBlankCategory
                End If

                If excludeCategory Then

                    preserveRow = _
                        SAPCFG_Canonical(rowCategory) <> _
                        replacedKey

                Else

                    preserveRow = True

                End If

                If preserveRow Then

                    outputRow = outputRow + 1

                    For sourceColumn = 1 To lastColumn

                        masterColumn = _
                            sourceToMaster(sourceColumn)

                        If masterColumn > 0 Then

                            outputData( _
                                outputRow, masterColumn) = _
                                inputData( _
                                    rowIndex, sourceColumn)

                        End If

                    Next sourceColumn

                    If masterCategoryColumn > 0 Then

                        outputData( _
                            outputRow, _
                            masterCategoryColumn) = _
                            rowCategory

                    End If

                    If masterInvoiceTypeColumn > 0 Then

                        If invoiceTypeColumn = 0 Or _
                           Len(SAPCFG_SafeText( _
                                outputData( _
                                    outputRow, _
                                    masterInvoiceTypeColumn))) = 0 Then

                            If SAPCFG_Canonical( _
                                rowCategory) = _
                                SAPCFG_Canonical( _
                                    "REGULAR") Then

                                outputData( _
                                    outputRow, _
                                    masterInvoiceTypeColumn) = _
                                    "Regular Invoice"

                            End If

                        End If

                    End If

                End If

            End If

        Next rowIndex

        If outputRow > 0 Then

            writeData = SAPCFG_TrimOutputArray( _
                outputData, _
                outputRow, _
                masterMap.Count)

            wsStage.Cells( _
                nextStageRow, 1).Resize( _
                    outputRow, _
                    masterMap.Count).Value2 = _
                    writeData

            nextStageRow = _
                nextStageRow + outputRow

            SAPCFG_CopyExistingRows = _
                SAPCFG_CopyExistingRows + outputRow

        End If

    Next sourceStartRow

End Function


'==========================================================
' TRANSFORM AND APPEND A SOURCE SHEET
'==========================================================
Private Function SAPCFG_AppendSourceSheet( _
    ByVal wsSource As Worksheet, _
    ByVal headerRow As Long, _
    ByVal filePath As String, _
    ByVal profileName As String, _
    ByVal profile As Object, _
    ByVal fieldRules As Collection, _
    ByVal valueRules As Collection, _
    ByVal masterMap As Object, _
    ByVal wsStage As Worksheet, _
    ByRef nextStageRow As Long, _
    ByVal chunkSize As Long, _
    ByVal runDate As Date, _
    ByVal batchID As String) As Long

    Dim sourceHeaderMap As Object
    Dim rule As Object

    Dim lastRow As Long
    Dim lastColumn As Long

    Dim sourceStartRow As Long
    Dim sourceEndRow As Long
    Dim rowsInChunk As Long

    Dim sourceData As Variant
    Dim outputData() As Variant
    Dim writeData() As Variant

    Dim sourceToMaster() As Long

    Dim sourceColumn As Long
    Dim masterColumn As Long
    Dim rowIndex As Long
    Dim outputRow As Long

    Dim outputField As String
    Dim outputFieldKey As String
    Dim mappedValue As Variant
    Dim foundAlias As String

    Dim locationValue As String
    Dim locationSource As String
    Dim fallbackLocation As String
    Dim fallbackOrigin As String

    Dim metadataColumn As Long
    Dim locationColumn As Long

    Set sourceHeaderMap = _
        SAPCFG_HeaderMap( _
            wsSource, headerRow)

    lastRow = SAPCFG_LastUsedRow(wsSource)

    lastColumn = _
        SAPCFG_LastHeaderColumn( _
            wsSource, headerRow)

    ReDim sourceToMaster(1 To lastColumn)

    For sourceColumn = 1 To lastColumn

        outputFieldKey = SAPCFG_Canonical( _
            wsSource.Cells( _
                headerRow, sourceColumn).Value2)

        If masterMap.Exists(outputFieldKey) Then

            sourceToMaster(sourceColumn) = _
                CLng(masterMap(outputFieldKey))

        End If

    Next sourceColumn

    fallbackLocation = _
        SAPCFG_InferLocation(filePath, wsSource.name)

    If Len(fallbackLocation) > 0 Then
        fallbackOrigin = "FILE / SHEET INFERENCE"
    End If

    If masterMap.Exists( _
        SAPCFG_Canonical("LOCATION")) Then

        locationColumn = CLng( _
            masterMap( _
                SAPCFG_Canonical("LOCATION")))

    End If

    For sourceStartRow = headerRow + 1 _
        To lastRow Step chunkSize

        sourceEndRow = Application.Min( _
            sourceStartRow + chunkSize - 1, _
            lastRow)

        rowsInChunk = _
            sourceEndRow - sourceStartRow + 1

        sourceData = wsSource.Range( _
            wsSource.Cells(sourceStartRow, 1), _
            wsSource.Cells( _
                sourceEndRow, _
                lastColumn)).Value2

        ReDim outputData( _
            1 To rowsInChunk, _
            1 To masterMap.Count)

        outputRow = 0

        For rowIndex = 1 To rowsInChunk

            If Not SAPCFG_ArrayRowBlank( _
                sourceData, _
                rowIndex, _
                lastColumn) Then

                outputRow = outputRow + 1
                locationSource = vbNullString

                'Copy all original source fields.
                For sourceColumn = 1 To lastColumn

                    masterColumn = _
                        sourceToMaster(sourceColumn)

                    If masterColumn > 0 Then

                        outputData( _
                            outputRow, masterColumn) = _
                            sourceData( _
                                rowIndex, sourceColumn)

                    End If

                Next sourceColumn

                'Apply standard configured fields.
                For Each rule In fieldRules

                    outputField = _
                        SAPCFG_SafeText( _
                            rule("Output Field"))

                    outputFieldKey = _
                        SAPCFG_Canonical(outputField)

                    If masterMap.Exists( _
                        outputFieldKey) Then

                        foundAlias = vbNullString

                        mappedValue = _
                            SAPCFG_ResolveRuleValue( _
                                rule, _
                                sourceData, _
                                rowIndex, _
                                sourceHeaderMap, _
                                valueRules, _
                                profileName, _
                                foundAlias)

                        If outputFieldKey = _
                           SAPCFG_Canonical( _
                                "LOCATION") Then

                            locationValue = _
                                SAPCFG_SafeText( _
                                    mappedValue)

                            If Len(locationValue) > 0 Then

                                locationSource = _
                                    "SOURCE COLUMN: " & _
                                    foundAlias

                            Else

                                If Len(fallbackLocation) = 0 Then

                                    fallbackLocation = _
                                        SAPCFG_RequestLocation( _
                                            filePath, _
                                            wsSource.name)

                                    fallbackOrigin = _
                                        "USER PROVIDED"

                                End If

                                locationValue = _
                                    fallbackLocation

                                mappedValue = _
                                    locationValue

                                locationSource = _
                                    fallbackOrigin

                            End If

                        End If

                        outputData( _
                            outputRow, _
                            CLng(masterMap( _
                                outputFieldKey))) = _
                            mappedValue

                    End If

                Next rule

                'Import metadata.
                SAPCFG_SetMetadataValue _
                    outputData, outputRow, masterMap, _
                    "Source File", Dir$(filePath)

                SAPCFG_SetMetadataValue _
                    outputData, outputRow, masterMap, _
                    "Source Sheet", wsSource.name

                SAPCFG_SetMetadataValue _
                    outputData, outputRow, masterMap, _
                    "Imported On", runDate

                SAPCFG_SetMetadataValue _
                    outputData, outputRow, masterMap, _
                    "Batch ID", batchID

                SAPCFG_SetMetadataValue _
                    outputData, outputRow, masterMap, _
                    "Location Source", locationSource

            End If

        Next rowIndex

        If outputRow > 0 Then

            writeData = SAPCFG_TrimOutputArray( _
                outputData, _
                outputRow, _
                masterMap.Count)

            wsStage.Cells( _
                nextStageRow, 1).Resize( _
                    outputRow, _
                    masterMap.Count).Value2 = _
                    writeData

            nextStageRow = _
                nextStageRow + outputRow

            SAPCFG_AppendSourceSheet = _
                SAPCFG_AppendSourceSheet + _
                outputRow

        End If

    Next sourceStartRow

End Function


Private Function SAPCFG_ResolveRuleValue( _
    ByVal rule As Object, _
    ByRef sourceData As Variant, _
    ByVal rowIndex As Long, _
    ByVal sourceHeaderMap As Object, _
    ByVal valueRules As Collection, _
    ByVal profileName As String, _
    ByRef foundAlias As String) As Variant

    Dim transformName As String
    Dim aliases As String
    Dim defaultValue As Variant
    Dim sourceValue As Variant

    transformName = UCase$( _
        SAPCFG_SafeText( _
            rule("Transform")))

    aliases = SAPCFG_SafeText( _
        rule("Source Aliases"))

    defaultValue = rule("Default Value")

    Select Case transformName

        Case "CONSTANT"

            SAPCFG_ResolveRuleValue = _
                defaultValue

        Case "FIRST_NONBLANK", "TEXT"

            sourceValue = SAPCFG_FirstSourceValue( _
                sourceData, _
                rowIndex, _
                sourceHeaderMap, _
                aliases, _
                foundAlias)

            If SAPCFG_IsBlank(sourceValue) Then
                sourceValue = defaultValue
            End If

            SAPCFG_ResolveRuleValue = sourceValue

        Case "NUMBER"

            sourceValue = SAPCFG_FirstSourceValue( _
                sourceData, _
                rowIndex, _
                sourceHeaderMap, _
                aliases, _
                foundAlias)

            If SAPCFG_IsBlank(sourceValue) Then
                sourceValue = defaultValue
            End If

            SAPCFG_ResolveRuleValue = _
                SAPCFG_ToNumber(sourceValue)

        Case "DATE"

            sourceValue = SAPCFG_FirstSourceValue( _
                sourceData, _
                rowIndex, _
                sourceHeaderMap, _
                aliases, _
                foundAlias)

            If SAPCFG_IsBlank(sourceValue) Then
                sourceValue = defaultValue
            End If

            SAPCFG_ResolveRuleValue = _
                SAPCFG_ToDateValue(sourceValue)

        Case "VALUE_MAP"

            sourceValue = SAPCFG_FirstSourceValue( _
                sourceData, _
                rowIndex, _
                sourceHeaderMap, _
                aliases, _
                foundAlias)

            SAPCFG_ResolveRuleValue = _
                SAPCFG_MapValue( _
                    valueRules, _
                    profileName, _
                    SAPCFG_SafeText( _
                        rule("Output Field")), _
                    sourceValue, _
                    defaultValue)

        Case Else

            sourceValue = SAPCFG_FirstSourceValue( _
                sourceData, _
                rowIndex, _
                sourceHeaderMap, _
                aliases, _
                foundAlias)

            If SAPCFG_IsBlank(sourceValue) Then
                sourceValue = defaultValue
            End If

            SAPCFG_ResolveRuleValue = sourceValue

    End Select

End Function


Private Function SAPCFG_FirstSourceValue( _
    ByRef sourceData As Variant, _
    ByVal rowIndex As Long, _
    ByVal headerMap As Object, _
    ByVal aliases As String, _
    ByRef foundAlias As String) As Variant

    Dim aliasArray As Variant
    Dim aliasItem As Variant
    Dim aliasKey As String
    Dim columnNumber As Long
    Dim candidateValue As Variant

    If Len(Trim$(aliases)) = 0 Then
        Exit Function
    End If

    aliasArray = Split(aliases, "|")

    For Each aliasItem In aliasArray

        aliasKey = SAPCFG_Canonical( _
            CStr(aliasItem))

        If headerMap.Exists(aliasKey) Then

            columnNumber = _
                CLng(headerMap(aliasKey))

            candidateValue = _
                sourceData( _
                    rowIndex, columnNumber)

            If Not SAPCFG_IsBlank( _
                candidateValue) Then

                foundAlias = Trim$(CStr(aliasItem))

                SAPCFG_FirstSourceValue = _
                    candidateValue

                Exit Function

            End If

        End If

    Next aliasItem

End Function


Private Function SAPCFG_MapValue( _
    ByVal valueRules As Collection, _
    ByVal profileName As String, _
    ByVal outputField As String, _
    ByVal sourceValue As Variant, _
    ByVal defaultValue As Variant) As Variant

    Dim rule As Object

    Dim sourceText As String
    Dim ruleProfile As String
    Dim ruleField As String
    Dim ruleSource As String
    Dim matchMode As String
    Dim isMatch As Boolean

    sourceText = _
        SAPCFG_Canonical(sourceValue)

    For Each rule In valueRules

        If SAPCFG_ToBoolean( _
            rule("Enabled"), False) Then

            ruleProfile = UCase$( _
                SAPCFG_SafeText( _
                    rule("Profile")))

            ruleField = SAPCFG_Canonical( _
                rule("Output Field"))

            If (ruleProfile = "*" Or _
                ruleProfile = UCase$(profileName)) And _
               ruleField = SAPCFG_Canonical( _
                    outputField) Then

                ruleSource = SAPCFG_Canonical( _
                    rule("Source Value"))

                matchMode = UCase$( _
                    SAPCFG_SafeText( _
                        rule("Match Mode")))

                isMatch = False

                Select Case matchMode

                    Case "CONTAINS"

                        isMatch = _
                            Len(ruleSource) > 0 And _
                            InStr( _
                                1, sourceText, _
                                ruleSource, _
                                vbTextCompare) > 0

                    Case Else

                        isMatch = _
                            sourceText = ruleSource

                End Select

                If isMatch Then

                    SAPCFG_MapValue = _
                        rule("Output Value")

                    Exit Function

                End If

            End If

        End If

    Next rule

    If Not SAPCFG_IsBlank(defaultValue) Then
        SAPCFG_MapValue = defaultValue
    Else
        SAPCFG_MapValue = sourceValue
    End If

End Function


Private Sub SAPCFG_SetMetadataValue( _
    ByRef outputData As Variant, _
    ByVal outputRow As Long, _
    ByVal masterMap As Object, _
    ByVal headerName As String, _
    ByVal outputValue As Variant)

    Dim headerKey As String

    headerKey = SAPCFG_Canonical(headerName)

    If masterMap.Exists(headerKey) Then

        outputData( _
            outputRow, _
            CLng(masterMap(headerKey))) = _
            outputValue

    End If

End Sub


'==========================================================
' LOCATION INFERENCE
'==========================================================
Private Function SAPCFG_InferLocation( _
    ByVal filePath As String, _
    ByVal sheetName As String) As String

    Dim ws As Worksheet
    Dim searchText As String
    Dim lastRow As Long
    Dim rowNumber As Long

    Dim rawLocation As String
    Dim rawState As String
    Dim locationKey As String
    Dim stateKey As String

    Dim foundLocation As String
    Dim matchCount As Long
    Dim isMatch As Boolean

    Set ws = SAPCFG_TrySheet( _
        ThisWorkbook, "Location_Config")

    If ws Is Nothing Then Exit Function

    searchText = SAPCFG_Canonical( _
        Dir$(filePath) & " " & sheetName)

    lastRow = ws.Cells( _
        ws.rows.Count, "E").End(xlUp).Row

    For rowNumber = 5 To lastRow

        rawLocation = SAPCFG_SafeText( _
            ws.Cells(rowNumber, "E").Value2)

        rawState = SAPCFG_SafeText( _
            ws.Cells(rowNumber, "B").Value2)

        locationKey = SAPCFG_Canonical(rawLocation)
        stateKey = SAPCFG_Canonical(rawState)

        isMatch = False

        If Len(locationKey) > 2 Then
            isMatch = InStr(1, searchText, _
                locationKey, vbTextCompare) > 0
        End If

        If Not isMatch And Len(stateKey) > 2 Then
            isMatch = InStr(1, searchText, _
                stateKey, vbTextCompare) > 0
        End If

        If isMatch Then

            If StrComp(foundLocation, rawLocation, _
                vbTextCompare) <> 0 Then

                foundLocation = rawLocation
                matchCount = matchCount + 1

            End If

        End If

    Next rowNumber

    If matchCount = 1 Then
        SAPCFG_InferLocation = foundLocation
    End If

End Function


Private Function SAPCFG_RequestLocation( _
    ByVal filePath As String, _
    ByVal sheetName As String) As String

    Dim response As Variant

    response = Application.InputBox( _
        Prompt:= _
            "The SAP source does not provide a usable " & _
            "LOCATION value." & vbCrLf & vbCrLf & _
            "File: " & Dir$(filePath) & vbCrLf & _
            "Sheet: " & sheetName & vbCrLf & vbCrLf & _
            "Enter the SAP location exactly as it appears " & _
            "in column E of the Location_Config sheet.", _
        Title:="Enter SAP Location", _
        Type:=2)

    If VarType(response) = vbBoolean Then

        If response = False Then

            Err.Raise _
                vbObjectError + 6411, _
                "SAPCFG_RequestLocation", _
                "SAP import was cancelled because LOCATION " & _
                "could not be determined."

        End If

    End If

    SAPCFG_RequestLocation = _
        Trim$(CStr(response))

    If Len(SAPCFG_RequestLocation) = 0 Then

        Err.Raise _
            vbObjectError + 6412, _
            "SAPCFG_RequestLocation", _
            "A nonblank SAP location is required."

    End If

End Function


'==========================================================
' COPY STAGE TO SAP DUMP
'==========================================================
Private Sub SAPCFG_CopyStageToTarget( _
    ByVal wsStage As Worksheet, _
    ByVal wsTarget As Worksheet, _
    ByVal chunkSize As Long)

    Dim lastRow As Long
    Dim lastColumn As Long

    Dim startRow As Long
    Dim endRow As Long
    Dim rowsInChunk As Long

    Dim dataValues As Variant

    lastRow = SAPCFG_LastUsedRow(wsStage)
    lastColumn = SAPCFG_LastUsedColumn(wsStage)

    If wsTarget.AutoFilterMode Then
        wsTarget.AutoFilterMode = False
    End If

    wsTarget.UsedRange.ClearContents

    For startRow = 1 To lastRow Step chunkSize

        endRow = Application.Min( _
            startRow + chunkSize - 1, _
            lastRow)

        rowsInChunk = endRow - startRow + 1

        dataValues = wsStage.Range( _
            wsStage.Cells(startRow, 1), _
            wsStage.Cells( _
                endRow, lastColumn)).Value2

        wsTarget.Cells( _
            startRow, 1).Resize( _
                rowsInChunk, _
                lastColumn).Value2 = dataValues

    Next startRow

End Sub


Private Sub SAPCFG_FormatTarget( _
    ByVal ws As Worksheet, _
    ByVal masterMap As Object)

    Dim lastRow As Long
    Dim lastColumn As Long

    lastRow = SAPCFG_LastUsedRow(ws)
    lastColumn = SAPCFG_LastUsedColumn(ws)

    With ws.Range( _
        ws.Cells(1, 1), _
        ws.Cells(1, lastColumn))

        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(29, 35, 48)
        .HorizontalAlignment = xlCenter
        .WrapText = True
        .AutoFilter

    End With

    ws.rows(1).RowHeight = 30

    SAPCFG_FormatColumnByHeader _
        ws, masterMap, "Document Date", _
        "dd-mmm-yyyy", 14

    SAPCFG_FormatColumnByHeader _
        ws, masterMap, "Original Invoice Date", _
        "dd-mmm-yyyy", 14

    SAPCFG_FormatColumnByHeader _
        ws, masterMap, "Imported On", _
        "dd-mmm-yyyy hh:mm", 20

    SAPCFG_FormatColumnByHeader _
        ws, masterMap, "Taxable Value", _
        "#,##0.00;[Red](#,##0.00);-", 15

    SAPCFG_FormatColumnByHeader _
        ws, masterMap, "IGST Amount", _
        "#,##0.00;[Red](#,##0.00);-", 15

    SAPCFG_FormatColumnByHeader _
        ws, masterMap, "CGST Amount", _
        "#,##0.00;[Red](#,##0.00);-", 15

    SAPCFG_FormatColumnByHeader _
        ws, masterMap, "SGST Amount", _
        "#,##0.00;[Red](#,##0.00);-", 15

    SAPCFG_FormatColumnByHeader _
        ws, masterMap, "CESS Amount", _
        "#,##0.00;[Red](#,##0.00);-", 15

    SAPCFG_FormatColumnByHeader _
        ws, masterMap, "Invoice Value", _
        "#,##0.00;[Red](#,##0.00);-", 15

    SAPCFG_SetColumnWidth _
        ws, masterMap, "LOCATION", 18

    SAPCFG_SetColumnWidth _
        ws, masterMap, "Invoice Type", 18

    SAPCFG_SetColumnWidth _
        ws, masterMap, "SAP Record Category", 18

    SAPCFG_SetColumnWidth _
        ws, masterMap, "Source File", 28

    SAPCFG_SetColumnWidth _
        ws, masterMap, "Source Sheet", 26

    SAPCFG_SetColumnWidth _
        ws, masterMap, "Batch ID", 23

    SAPCFG_SetColumnWidth _
        ws, masterMap, "Location Source", 24

    ws.Activate
    ws.Range("A1").Select

    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = 1
    ActiveWindow.FreezePanes = True
    ActiveWindow.DisplayGridlines = True

End Sub


Private Sub SAPCFG_FormatColumnByHeader( _
    ByVal ws As Worksheet, _
    ByVal masterMap As Object, _
    ByVal headerName As String, _
    ByVal numberFormat As String, _
    ByVal columnWidth As Double)

    Dim headerKey As String
    Dim columnNumber As Long

    headerKey = SAPCFG_Canonical(headerName)

    If masterMap.Exists(headerKey) Then

        columnNumber = CLng(masterMap(headerKey))

        ws.Columns(columnNumber).numberFormat = _
            numberFormat

        ws.Columns(columnNumber).columnWidth = _
            columnWidth

    End If

End Sub


Private Sub SAPCFG_SetColumnWidth( _
    ByVal ws As Worksheet, _
    ByVal masterMap As Object, _
    ByVal headerName As String, _
    ByVal columnWidth As Double)

    Dim headerKey As String

    headerKey = SAPCFG_Canonical(headerName)

    If masterMap.Exists(headerKey) Then

        ws.Columns( _
            CLng(masterMap(headerKey))) _
            .columnWidth = columnWidth

    End If

End Sub


'==========================================================
' CONTROL SHEET STATUS
'==========================================================
Private Sub SAPCFG_UpdateControlStatus( _
    ByVal ws As Worksheet, _
    ByVal profileName As String, _
    ByVal fileBatchText As String, _
    ByVal importDate As Date, _
    ByVal importedRows As Long, _
    ByVal statusText As String)

    Dim outputColumn As String

    If UCase$(profileName) = "CN_DN" Then
        outputColumn = "D"
    Else
        outputColumn = "B"
    End If

    ws.Range(outputColumn & "29").Value2 = _
        SAPCFG_LimitText(fileBatchText)

    If importDate > 0 Then

        ws.Range(outputColumn & "30").Value2 = _
            importDate

        ws.Range(outputColumn & "30").numberFormat = _
            "dd-mmm-yyyy hh:mm"

    End If

    ws.Range(outputColumn & "31").Value2 = _
        importedRows

    ws.Range(outputColumn & "31").numberFormat = _
        "#,##0"

    ws.Range(outputColumn & "32").Value2 = _
        SAPCFG_LimitText(statusText)

End Sub


'==========================================================
' CONFIGURATION READERS
'==========================================================
Private Function SAPCFG_LoadSettings() As Object

    Dim result As Object
    Dim ws As Worksheet
    Dim tableObject As ListObject
    Dim dataValues As Variant
    Dim rowNumber As Long
    Dim settingName As String

    Set result = _
        CreateObject("Scripting.Dictionary")

    result.CompareMode = vbTextCompare

    Set ws = ThisWorkbook.Worksheets(CFG_SHEET)

    Set tableObject = _
        ws.ListObjects(TBL_SETTINGS)

    If tableObject.DataBodyRange Is Nothing Then

        Set SAPCFG_LoadSettings = result
        Exit Function

    End If

    dataValues = _
        tableObject.DataBodyRange.Value2

    For rowNumber = 1 To UBound(dataValues, 1)

        settingName = SAPCFG_SafeText( _
            dataValues(rowNumber, 1))

        If Len(settingName) > 0 Then

            result(settingName) = _
                dataValues(rowNumber, 2)

        End If

    Next rowNumber

    Set SAPCFG_LoadSettings = result

End Function


Private Function SAPCFG_LoadProfile( _
    ByVal profileName As String) As Object

    Dim ws As Worksheet
    Dim tableObject As ListObject
    Dim dataValues As Variant

    Dim rowNumber As Long
    Dim result As Object

    Set ws = ThisWorkbook.Worksheets(CFG_SHEET)

    Set tableObject = _
        ws.ListObjects(TBL_PROFILES)

    If tableObject.DataBodyRange Is Nothing Then
        Exit Function
    End If

    dataValues = _
        tableObject.DataBodyRange.Value2

    For rowNumber = 1 To UBound(dataValues, 1)

        If StrComp( _
            SAPCFG_SafeText( _
                dataValues(rowNumber, 1)), _
            profileName, _
            vbTextCompare) = 0 Then

            Set result = _
                CreateObject("Scripting.Dictionary")

            result.CompareMode = vbTextCompare

            result("Profile") = _
                dataValues(rowNumber, 1)

            result("Enabled") = _
                dataValues(rowNumber, 2)

            result("Import Procedure") = _
                dataValues(rowNumber, 3)

            result("Record Category") = _
                dataValues(rowNumber, 4)

            result("Preferred Sheet") = _
                dataValues(rowNumber, 5)

            result("Required Header Groups") = _
                dataValues(rowNumber, 6)

            result("Location Aliases") = _
                dataValues(rowNumber, 7)

            result("Type Aliases") = _
                dataValues(rowNumber, 8)

            Set SAPCFG_LoadProfile = result
            Exit Function

        End If

    Next rowNumber

End Function


Private Function SAPCFG_LoadFieldRules( _
    ByVal profileName As String) As Collection

    Dim result As New Collection
    Dim ws As Worksheet
    Dim tableObject As ListObject
    Dim dataValues As Variant

    Dim rowNumber As Long
    Dim rule As Object

    Set ws = ThisWorkbook.Worksheets(CFG_SHEET)

    Set tableObject = _
        ws.ListObjects(TBL_FIELDS)

    If tableObject.DataBodyRange Is Nothing Then

        Set SAPCFG_LoadFieldRules = result
        Exit Function

    End If

    dataValues = _
        tableObject.DataBodyRange.Value2

    For rowNumber = 1 To UBound(dataValues, 1)

        If StrComp( _
            SAPCFG_SafeText( _
                dataValues(rowNumber, 1)), _
            profileName, _
            vbTextCompare) = 0 Then

            Set rule = _
                CreateObject("Scripting.Dictionary")

            rule.CompareMode = vbTextCompare

            rule("Profile") = _
                dataValues(rowNumber, 1)

            rule("Output Field") = _
                dataValues(rowNumber, 2)

            rule("Source Aliases") = _
                dataValues(rowNumber, 3)

            rule("Transform") = _
                dataValues(rowNumber, 4)

            rule("Default Value") = _
                dataValues(rowNumber, 5)

            rule("Required") = _
                dataValues(rowNumber, 6)

            rule("Notes") = _
                dataValues(rowNumber, 7)

            result.Add rule

        End If

    Next rowNumber

    Set SAPCFG_LoadFieldRules = result

End Function


Private Function SAPCFG_LoadValueRules( _
    ByVal profileName As String) As Collection

    Dim result As New Collection
    Dim ws As Worksheet
    Dim tableObject As ListObject
    Dim dataValues As Variant

    Dim rowNumber As Long
    Dim ruleProfile As String
    Dim rule As Object

    Set ws = ThisWorkbook.Worksheets(CFG_SHEET)

    Set tableObject = _
        ws.ListObjects(TBL_VALUES)

    If tableObject.DataBodyRange Is Nothing Then

        Set SAPCFG_LoadValueRules = result
        Exit Function

    End If

    dataValues = _
        tableObject.DataBodyRange.Value2

    For rowNumber = 1 To UBound(dataValues, 1)

        ruleProfile = UCase$( _
            SAPCFG_SafeText( _
                dataValues(rowNumber, 1)))

        If ruleProfile = "*" Or _
           ruleProfile = UCase$(profileName) Then

            Set rule = _
                CreateObject("Scripting.Dictionary")

            rule.CompareMode = vbTextCompare

            rule("Profile") = _
                dataValues(rowNumber, 1)

            rule("Output Field") = _
                dataValues(rowNumber, 2)

            rule("Source Value") = _
                dataValues(rowNumber, 3)

            rule("Output Value") = _
                dataValues(rowNumber, 4)

            rule("Match Mode") = _
                dataValues(rowNumber, 5)

            rule("Enabled") = _
                dataValues(rowNumber, 6)

            result.Add rule

        End If

    Next rowNumber

    Set SAPCFG_LoadValueRules = result

End Function


Private Function SAPCFG_SettingText( _
    ByVal settingName As String, _
    ByVal defaultValue As String) As String

    Dim settings As Object

    Set settings = SAPCFG_LoadSettings()

    SAPCFG_SettingText = _
        SAPCFG_DictionaryText( _
            settings, _
            settingName, _
            defaultValue)

End Function


'==========================================================
' FILE SELECTION
'==========================================================
Private Function SAPCFG_SelectFiles( _
    ByVal profileName As String) As Collection

    Dim dialogObject As FileDialog
    Dim result As New Collection
    Dim selectedItem As Variant

    Set dialogObject = _
        Application.FileDialog(3)

    With dialogObject

        .AllowMultiSelect = True

        If UCase$(profileName) = "CN_DN" Then

            .Title = _
                "Select SAP Credit / Debit Note File(s)"

        Else

            .Title = _
                "Select Regular SAP Invoice File(s)"

        End If

        .Filters.Clear

        .Filters.Add _
            "Excel and CSV files", _
            "*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv"

        If .Show <> -1 Then
            Exit Function
        End If

        For Each selectedItem In .SelectedItems
            result.Add CStr(selectedItem)
        Next selectedItem

    End With

    Set SAPCFG_SelectFiles = result

End Function


'==========================================================
' HEADER HELPERS
'==========================================================
Private Function SAPCFG_HeaderMap( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long) As Object

    Dim result As Object
    Dim lastColumn As Long
    Dim columnNumber As Long
    Dim headerKey As String

    Set result = _
        CreateObject("Scripting.Dictionary")

    result.CompareMode = vbTextCompare

    lastColumn = _
        SAPCFG_LastHeaderColumn( _
            ws, headerRow)

    For columnNumber = 1 To lastColumn

        headerKey = SAPCFG_Canonical( _
            ws.Cells( _
                headerRow, columnNumber).Value2)

        If Len(headerKey) > 0 Then

            If Not result.Exists(headerKey) Then

                result.Add _
                    headerKey, columnNumber

            End If

        End If

    Next columnNumber

    Set SAPCFG_HeaderMap = result

End Function


Private Function SAPCFG_LastHeaderColumn( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long) As Long

    SAPCFG_LastHeaderColumn = _
        ws.Cells( _
            headerRow, ws.Columns.Count) _
            .End(xlToLeft).Column

End Function


Private Function SAPCFG_LastUsedRow( _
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
        SAPCFG_LastUsedRow = 1
    Else
        SAPCFG_LastUsedRow = foundCell.Row
    End If

End Function


Private Function SAPCFG_LastUsedColumn( _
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
        SAPCFG_LastUsedColumn = 1
    Else
        SAPCFG_LastUsedColumn = foundCell.Column
    End If

End Function


'==========================================================
' ARRAY HELPERS
'==========================================================
Private Function SAPCFG_ArrayRowBlank( _
    ByRef sourceData As Variant, _
    ByVal rowIndex As Long, _
    ByVal lastColumn As Long) As Boolean

    Dim columnNumber As Long

    For columnNumber = 1 To lastColumn

        If Not SAPCFG_IsBlank( _
            sourceData( _
                rowIndex, columnNumber)) Then

            Exit Function

        End If

    Next columnNumber

    SAPCFG_ArrayRowBlank = True

End Function


Private Function SAPCFG_TrimOutputArray( _
    ByRef sourceData As Variant, _
    ByVal usedRows As Long, _
    ByVal usedColumns As Long) As Variant

    Dim result() As Variant
    Dim rowNumber As Long
    Dim columnNumber As Long

    ReDim result( _
        1 To usedRows, _
        1 To usedColumns)

    For rowNumber = 1 To usedRows

        For columnNumber = 1 To usedColumns

            result(rowNumber, columnNumber) = _
                sourceData( _
                    rowNumber, columnNumber)

        Next columnNumber

    Next rowNumber

    SAPCFG_TrimOutputArray = result

End Function


'==========================================================
' SHEET HELPERS
'==========================================================
Private Function SAPCFG_GetOrCreateSheet( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Worksheet

    Set SAPCFG_GetOrCreateSheet = _
        SAPCFG_TrySheet(wb, sheetName)

    If SAPCFG_GetOrCreateSheet Is Nothing Then

        Set SAPCFG_GetOrCreateSheet = _
            wb.Worksheets.Add( _
                After:=wb.Worksheets( _
                    wb.Worksheets.Count))

        SAPCFG_GetOrCreateSheet.name = _
            sheetName

    End If

End Function


Private Function SAPCFG_TrySheet( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Worksheet

    On Error Resume Next

    Set SAPCFG_TrySheet = _
        wb.Worksheets(sheetName)

    On Error GoTo 0

End Function


Private Sub SAPCFG_DeleteSheetIfExists( _
    ByVal wb As Workbook, _
    ByVal sheetName As String)

    Dim ws As Worksheet

    Set ws = SAPCFG_TrySheet( _
        wb, sheetName)

    If Not ws Is Nothing Then

        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True

    End If

End Sub


'==========================================================
' BUTTON HELPERS
'==========================================================
Private Sub SAPCFG_CreateButton( _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal anchorCell As Range, _
    ByVal captionText As String, _
    ByVal procedureName As String)

    Dim buttonShape As Shape
    Dim actionName As String

    On Error Resume Next
    ws.Shapes(shapeName).Delete
    On Error GoTo 0

    Set buttonShape = ws.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        anchorCell.Left, _
        anchorCell.Top, _
        anchorCell.Width, _
        28)

    actionName = _
        "'" & Replace( _
            ThisWorkbook.name, _
            "'", "''") & _
        "'!" & procedureName

    With buttonShape

        .name = shapeName
        .OnAction = actionName
        .Placement = xlFreeFloating

        .TextFrame.Characters.text = _
            captionText

        .TextFrame.Characters.Font.Bold = True
        .TextFrame.Characters.Font.Color = _
            RGB(255, 255, 255)

        .TextFrame.HorizontalAlignment = _
            xlHAlignCenter

        .TextFrame.VerticalAlignment = _
            xlVAlignCenter

        .Fill.ForeColor.RGB = _
            RGB(68, 114, 196)

        .Line.ForeColor.RGB = _
            RGB(31, 78, 121)

    End With

End Sub


'==========================================================
' TEXT, NUMBER AND VALUE HELPERS
'==========================================================
Private Function SAPCFG_Canonical( _
    ByVal inputValue As Variant) As String

    Dim sourceText As String
    Dim outputText As String
    Dim characterNumber As Long
    Dim currentCharacter As String

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    sourceText = UCase$( _
        Trim$(CStr(inputValue)))

    For characterNumber = 1 To Len(sourceText)

        currentCharacter = Mid$( _
            sourceText, _
            characterNumber, _
            1)

        If currentCharacter Like "[A-Z0-9]" Then
            outputText = outputText & currentCharacter
        End If

    Next characterNumber

    SAPCFG_Canonical = outputText

End Function


Private Function SAPCFG_SafeText( _
    ByVal inputValue As Variant) As String

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    SAPCFG_SafeText = _
        Trim$(CStr(inputValue))

End Function


Private Function SAPCFG_IsBlank( _
    ByVal inputValue As Variant) As Boolean

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        SAPCFG_IsBlank = True

    Else

        SAPCFG_IsBlank = _
            Len(Trim$(CStr(inputValue))) = 0

    End If

End Function


Private Function SAPCFG_ToNumber( _
    ByVal inputValue As Variant) As Double

    Dim numberText As String
    Dim negativeValue As Boolean

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    If IsNumeric(inputValue) Then

        SAPCFG_ToNumber = CDbl(inputValue)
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
        numberText, "INR", "", _
        1, -1, vbTextCompare)

    numberText = Replace(numberText, "(", "")
    numberText = Replace(numberText, ")", "")
    numberText = Trim$(numberText)

    If IsNumeric(numberText) Then

        SAPCFG_ToNumber = CDbl(numberText)

        If negativeValue Then

            SAPCFG_ToNumber = _
                -Abs(SAPCFG_ToNumber)

        End If

    End If

End Function


Private Function SAPCFG_ToDateValue( _
    ByVal inputValue As Variant) As Variant

    If SAPCFG_IsBlank(inputValue) Then
        Exit Function
    End If

    If VarType(inputValue) = vbDate Then

        SAPCFG_ToDateValue = _
            CDate(inputValue)

    ElseIf IsNumeric(inputValue) Then

        SAPCFG_ToDateValue = _
            inputValue

    ElseIf IsDate(inputValue) Then

        SAPCFG_ToDateValue = _
            CDate(inputValue)

    Else

        SAPCFG_ToDateValue = _
            inputValue

    End If

End Function


Private Function SAPCFG_ToBoolean( _
    ByVal inputValue As Variant, _
    ByVal defaultValue As Boolean) As Boolean

    Dim inputText As String

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        SAPCFG_ToBoolean = defaultValue
        Exit Function

    End If

    If VarType(inputValue) = vbBoolean Then

        SAPCFG_ToBoolean = CBool(inputValue)
        Exit Function

    End If

    inputText = UCase$( _
        Trim$(CStr(inputValue)))

    Select Case inputText

        Case "TRUE", "YES", "Y", "1"
            SAPCFG_ToBoolean = True

        Case "FALSE", "NO", "N", "0"
            SAPCFG_ToBoolean = False

        Case Else
            SAPCFG_ToBoolean = defaultValue

    End Select

End Function


'==========================================================
' DICTIONARY SETTING HELPERS
'==========================================================
Private Function SAPCFG_DictionaryText( _
    ByVal dictionary As Object, _
    ByVal settingName As String, _
    ByVal defaultValue As String) As String

    If dictionary.Exists(settingName) Then

        If Len(SAPCFG_SafeText( _
            dictionary(settingName))) > 0 Then

            SAPCFG_DictionaryText = _
                SAPCFG_SafeText( _
                    dictionary(settingName))

            Exit Function

        End If

    End If

    SAPCFG_DictionaryText = defaultValue

End Function


Private Function SAPCFG_DictionaryLong( _
    ByVal dictionary As Object, _
    ByVal settingName As String, _
    ByVal defaultValue As Long) As Long

    If dictionary.Exists(settingName) Then

        If IsNumeric( _
            dictionary(settingName)) Then

            SAPCFG_DictionaryLong = _
                CLng(dictionary(settingName))

            Exit Function

        End If

    End If

    SAPCFG_DictionaryLong = defaultValue

End Function


Private Function SAPCFG_DictionaryBoolean( _
    ByVal dictionary As Object, _
    ByVal settingName As String, _
    ByVal defaultValue As Boolean) As Boolean

    If dictionary.Exists(settingName) Then

        SAPCFG_DictionaryBoolean = _
            SAPCFG_ToBoolean( _
                dictionary(settingName), _
                defaultValue)

    Else

        SAPCFG_DictionaryBoolean = _
            defaultValue

    End If

End Function


'==========================================================
' GENERAL OUTPUT HELPERS
'==========================================================
Private Function SAPCFG_JoinFileNames( _
    ByVal files As Collection) As String

    Dim item As Variant
    Dim result As String

    For Each item In files

        If Len(result) > 0 Then
            result = result & "; "
        End If

        result = result & _
            Dir$(CStr(item))

    Next item

    SAPCFG_JoinFileNames = _
        SAPCFG_LimitText(result)

End Function


Private Function SAPCFG_LimitText( _
    ByVal inputText As String) As String

    If Len(inputText) > 32000 Then

        SAPCFG_LimitText = _
            Left$(inputText, 32000)

    Else

        SAPCFG_LimitText = inputText

    End If

End Function

