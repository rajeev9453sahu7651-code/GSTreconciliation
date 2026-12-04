Attribute VB_Name = "receivableimporter"
Option Explicit

Private Const CONTROL_SHEET As String = "Control"
Private Const MAP_FIRST_ROW As Long = 135
Private Const MAP_LAST_ROW As Long = 137

Public Sub Import_All_Receivable_Ledgers()

    Dim wbDest As Workbook
    Dim wbSource As Workbook

    Dim wsControl As Worksheet
    Dim wsSource As Worksheet
    Dim wsDest As Worksheet

    Dim sourcePath As String
    Dim importMode As String

    Dim headerRow As Long
    Dim validateHeaders As Boolean
    Dim preserveFormatting As Boolean
    Dim preserveHeaderRow As Boolean
    Dim createMissingDestinationSheets As Boolean
    Dim destinationWasCreated As Boolean
    Dim recalculateAfterImport As Boolean

    Dim taxNames(1 To 3) As String
    Dim destinationNames(1 To 3) As String
    Dim aliasLists(1 To 3) As String
    Dim sourceNames(1 To 3) As String

    Dim lastSourceRows(1 To 3) As Long
    Dim importedRows(1 To 3) As Long

    Dim usedSourceNames As Object

    Dim mapRow As Long
    Dim i As Long
    Dim lastDestRow As Long
    Dim lastImportedRow As Long

    Dim sourceData As Variant
    Dim validationDetail As String

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean

    Dim applicationStateSaved As Boolean
    Dim sourceOpened As Boolean
    Dim completedSuccessfully As Boolean

    Dim errorMessage As String
    Dim successMessage As String

    On Error GoTo ErrorHandler

    Set wbDest = ThisWorkbook

    If Not WorksheetExists(wbDest, CONTROL_SHEET) Then

        MsgBox "The Control sheet was not found.", vbCritical, "Importer Error"
        Exit Sub

    End If

    Set wsControl = wbDest.Worksheets(CONTROL_SHEET)

    sourcePath = PickSourceWorkbook()

    If Len(sourcePath) = 0 Then

        UpdateAudit wsControl, "CANCELLED", vbNullString, 0, 0, 0
        Exit Sub

    End If

    If Len(wbDest.Path) > 0 Then

        If StrComp(sourcePath, wbDest.FullName, vbTextCompare) = 0 Then

            UpdateAudit wsControl, "ERROR - DESTINATION FILE SELECTED", sourcePath, 0, 0, 0

            MsgBox "Please select a separate source workbook." & vbCrLf & vbCrLf & "The destination workbook cannot import from itself.", vbCritical, "Importer Error"

            Exit Sub

        End If

    End If

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts

    applicationStateSaved = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Opening receivable ledger source workbook..."

    Set wbSource = Workbooks.Open(fileName:=sourcePath, UpdateLinks:=0, ReadOnly:=True, IgnoreReadOnlyRecommended:=True, AddToMru:=False)

    sourceOpened = True

    headerRow = ControlLong(wsControl, "H126", 1, 1)
    importMode = UCase$(Trim$(textValue(wsControl.Range("H127").Value2)))
    validateHeaders = ControlBoolean(wsControl, "H128", True)
    preserveHeaderRow = ControlBoolean(wsControl, "H129", True)
    preserveFormatting = ControlBoolean(wsControl, "H130", True)
    recalculateAfterImport = ControlBoolean(wsControl, "H131", True)
    createMissingDestinationSheets = ControlBoolean(wsControl, "H133", True)

    If importMode <> "REPLACE" Then

        Err.Raise vbObjectError + 9601, "Import_All_Receivable_Ledgers", "Control!H127 must contain REPLACE."

    End If

    Set usedSourceNames = CreateObject("Scripting.Dictionary")
    usedSourceNames.CompareMode = vbTextCompare

    Application.StatusBar = "Validating all three receivable ledger sheets..."

    For i = 1 To 3

        mapRow = MAP_FIRST_ROW + i - 1

        taxNames(i) = Trim$(textValue(wsControl.Range("G" & mapRow).Value2))
        destinationNames(i) = Trim$(textValue(wsControl.Range("H" & mapRow).Value2))
        aliasLists(i) = Trim$(textValue(wsControl.Range("I" & mapRow).Value2))

        If Len(taxNames(i)) = 0 Then

            Err.Raise vbObjectError + 9602, "Import_All_Receivable_Ledgers", "Tax type is blank in Control!G" & mapRow & "."

        End If

        If Len(destinationNames(i)) = 0 Then

            Err.Raise vbObjectError + 9603, "Import_All_Receivable_Ledgers", "Destination sheet is blank in Control!H" & mapRow & "."

        End If

        validationDetail = vbNullString

        Set wsSource = FindSourceLedgerSheet(wbSource, aliasLists(i), taxNames(i), headerRow, validateHeaders, validationDetail)

        If wsSource Is Nothing Then

            Err.Raise vbObjectError + 9604, "Import_All_Receivable_Ledgers", "A valid source sheet was not found for " & taxNames(i) & "." & vbCrLf & vbCrLf & validationDetail

        End If

        If usedSourceNames.Exists(wsSource.name) Then

            Err.Raise vbObjectError + 9605, "Import_All_Receivable_Ledgers", "Source sheet '" & wsSource.name & "' was matched to more than one ledger."

        End If

        usedSourceNames.Add wsSource.name, True

        sourceNames(i) = wsSource.name
        lastSourceRows(i) = GetLastDataRow(wsSource, "A", "M")

        If lastSourceRows(i) <= headerRow Then

            Err.Raise vbObjectError + 9606, "Import_All_Receivable_Ledgers", "No ledger data was found in source sheet '" & wsSource.name & "'."

        End If

        importedRows(i) = lastSourceRows(i) - headerRow

    Next i

    UpdateAudit wsControl, "RUNNING", sourcePath, 0, 0, 0

    For i = 1 To 3

        Application.StatusBar = "Importing " & taxNames(i) & " receivable ledger..."

        Set wsSource = wbSource.Worksheets(sourceNames(i))

        destinationWasCreated = False

        If WorksheetExists(wbDest, destinationNames(i)) Then

            Set wsDest = wbDest.Worksheets(destinationNames(i))

        ElseIf createMissingDestinationSheets Then

            Set wsDest = CreateLedgerDestinationSheet( _
                wbDest, _
                destinationNames(i), _
                wsSource, _
                headerRow, _
                preserveFormatting)

            destinationWasCreated = True

        Else

            Err.Raise vbObjectError + 9607, _
                      "Import_All_Receivable_Ledgers", _
                      "Destination sheet not found: " & destinationNames(i)

        End If

        If destinationWasCreated Or Not preserveHeaderRow Then

            wsDest.Range("A1:M1").Value2 = _
                wsSource.Range("A" & headerRow & ":M" & headerRow).Value2

            If preserveFormatting Then

                wsSource.Range("A" & headerRow & ":M" & headerRow).Copy
                wsDest.Range("A1:M1").PasteSpecial Paste:=xlPasteFormats
                Application.CutCopyMode = False

            End If

        End If

        sourceData = wsSource.Range("A" & headerRow + 1 & ":M" & lastSourceRows(i)).Value2

        lastDestRow = GetLastDataRow(wsDest, "A", "M")

        If lastDestRow >= 2 Then

            wsDest.Range("A2:M" & lastDestRow).ClearContents

        End If

        wsDest.Range("A2").Resize(importedRows(i), 13).Value2 = sourceData

        lastImportedRow = importedRows(i) + 1

        If preserveFormatting Then

            ApplyLedgerFormats wsDest, lastImportedRow

        End If

    Next i

    If recalculateAfterImport Then

        Application.StatusBar = "Recalculating ECL schedules and dashboards..."
        Application.CalculateFullRebuild

    End If

    UpdateAudit wsControl, "SUCCESS", sourcePath, importedRows(1), importedRows(2), importedRows(3)

    completedSuccessfully = True

    successMessage = "Receivable ledger import completed successfully."
    successMessage = successMessage & vbCrLf & vbCrLf
    successMessage = successMessage & taxNames(1) & " rows: " & Format$(importedRows(1), "#,##0")
    successMessage = successMessage & vbCrLf
    successMessage = successMessage & taxNames(2) & " rows: " & Format$(importedRows(2), "#,##0")
    successMessage = successMessage & vbCrLf
    successMessage = successMessage & taxNames(3) & " rows: " & Format$(importedRows(3), "#,##0")
    successMessage = successMessage & vbCrLf & vbCrLf
    successMessage = successMessage & "The ECL schedules and dashboards have been recalculated."

CleanExit:

    On Error Resume Next

    If sourceOpened Then

        wbSource.Close SaveChanges:=False

    End If

    If applicationStateSaved Then

        Application.Calculation = oldCalculation
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEnableEvents
        Application.DisplayAlerts = oldDisplayAlerts

    End If

    Application.CutCopyMode = False
    Application.StatusBar = False

    On Error GoTo 0

    If completedSuccessfully Then

        MsgBox successMessage, vbInformation, "Import Complete"

    ElseIf Len(errorMessage) > 0 Then

        MsgBox errorMessage, vbCritical, "Importer Error"

    End If

    Exit Sub

ErrorHandler:

    errorMessage = "The receivable ledger import could not complete."
    errorMessage = errorMessage & vbCrLf & vbCrLf
    errorMessage = errorMessage & "Error " & Err.Number & ": " & Err.Description

    On Error Resume Next

    If Not wsControl Is Nothing Then

        UpdateAudit wsControl, "ERROR", sourcePath, 0, 0, 0

    End If

    On Error GoTo 0

    Resume CleanExit

End Sub

Private Function PickSourceWorkbook() As String

    Dim picker As Object

    Set picker = Application.FileDialog(3)

    With picker

        .Title = "Select the workbook containing IGST, CGST and SGST ledgers"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel Workbooks", "*.xlsx;*.xlsm;*.xlsb;*.xls"

        If .Show <> -1 Then

            PickSourceWorkbook = vbNullString
            Exit Function

        End If

        PickSourceWorkbook = CStr(.SelectedItems(1))

    End With

End Function

Private Function FindSourceLedgerSheet(ByVal wbSource As Workbook, ByVal aliasList As String, ByVal taxName As String, ByVal headerRow As Long, ByVal validateHeaders As Boolean, ByRef validationDetail As String) As Worksheet

    Dim aliases As Variant
    Dim aliasValue As Variant
    Dim wsCandidate As Worksheet
    Dim candidateDetail As String
    Dim normalizedTaxName As String
    Dim normalizedSheetName As String

    validationDetail = vbNullString

    aliases = Split(aliasList, "|")

    For Each aliasValue In aliases

        If Len(Trim$(CStr(aliasValue))) > 0 Then

            If WorksheetExists(wbSource, Trim$(CStr(aliasValue))) Then

                Set wsCandidate = wbSource.Worksheets(Trim$(CStr(aliasValue)))

                If validateHeaders Then

                    candidateDetail = vbNullString

                    If HeadersAreValid(wsCandidate, headerRow, candidateDetail) Then

                        Set FindSourceLedgerSheet = wsCandidate
                        Exit Function

                    Else

                        AppendText validationDetail, "Sheet '" & wsCandidate.name & "' failed header validation: " & candidateDetail

                    End If

                Else

                    Set FindSourceLedgerSheet = wsCandidate
                    Exit Function

                End If

            End If

        End If

    Next aliasValue

    normalizedTaxName = NormalizeToken(taxName)

    For Each wsCandidate In wbSource.Worksheets

        normalizedSheetName = NormalizeToken(wsCandidate.name)

        If InStr(1, normalizedSheetName, normalizedTaxName, vbTextCompare) > 0 Then

            If validateHeaders Then

                candidateDetail = vbNullString

                If HeadersAreValid(wsCandidate, headerRow, candidateDetail) Then

                    Set FindSourceLedgerSheet = wsCandidate
                    Exit Function

                Else

                    AppendText validationDetail, "Sheet '" & wsCandidate.name & "' failed header validation: " & candidateDetail

                End If

            Else

                Set FindSourceLedgerSheet = wsCandidate
                Exit Function

            End If

        End If

    Next wsCandidate

    If Len(validationDetail) = 0 Then

        validationDetail = "Accepted source sheet names: " & aliasList

    End If

    Set FindSourceLedgerSheet = Nothing

End Function

Private Function HeadersAreValid(ByVal wsSource As Worksheet, ByVal headerRow As Long, ByRef validationDetail As String) As Boolean

    Dim expectedHeaders As Variant
    Dim actualHeader As String
    Dim expectedHeader As String
    Dim columnNumber As Long
    Dim columnLabel As String

    expectedHeaders = Array("POSTINGDATE", "TRANSNO", "ORIGIN", "ORIGINNO", "OFFSETACCOUNT", "DETAILS", "CDLC", "CUMULATIVEBALANCELC", "DEBITLC", "CREDITLC", "DOCUMENTDATE", "BRANCH", "BLANKETAGREEMENT")

    validationDetail = vbNullString

    For columnNumber = 1 To 13

        expectedHeader = CStr(expectedHeaders(columnNumber - 1))
        actualHeader = NormalizeToken(wsSource.Cells(headerRow, columnNumber).Value2)

        If actualHeader <> expectedHeader Then

            columnLabel = GetColumnLetter(columnNumber)

            validationDetail = "Column " & columnLabel & _
                               " expected '" & expectedHeader & _
                               "' but found '" & actualHeader & "'."

            HeadersAreValid = False
            Exit Function

        End If

    Next columnNumber

    HeadersAreValid = True

End Function

Private Function NormalizeToken(ByVal inputValue As Variant) As String

    Dim sourceText As String
    Dim resultText As String
    Dim characterValue As String
    Dim characterNumber As Long
    Dim i As Long

    sourceText = UCase$(Trim$(textValue(inputValue)))

    For i = 1 To Len(sourceText)

        characterValue = Mid$(sourceText, i, 1)
        characterNumber = AscW(characterValue)

        If characterNumber >= 65 And characterNumber <= 90 Then

            resultText = resultText & characterValue

        ElseIf characterNumber >= 48 And characterNumber <= 57 Then

            resultText = resultText & characterValue

        End If

    Next i

    NormalizeToken = resultText

End Function

Private Function GetColumnLetter(ByVal columnNumber As Long) As String

    GetColumnLetter = Split( _
        Application.Cells(1, columnNumber).address( _
            RowAbsolute:=True, _
            ColumnAbsolute:=False), "$")(0)

End Function


Private Function CreateLedgerDestinationSheet( _
    ByVal wbDest As Workbook, _
    ByVal destinationName As String, _
    ByVal wsSource As Worksheet, _
    ByVal headerRow As Long, _
    ByVal preserveFormatting As Boolean) As Worksheet

    Dim wsNew As Worksheet
    Dim savedErrorNumber As Long
    Dim savedErrorDescription As String

    On Error GoTo CreateError

    Set wsNew = wbDest.Worksheets.Add( _
        After:=wbDest.Worksheets(wbDest.Worksheets.Count))

    wsNew.name = destinationName

    wsNew.Range("A1:M1").Value2 = _
        wsSource.Range("A" & headerRow & ":M" & headerRow).Value2

    If preserveFormatting Then

        'Copy header and first data-row formats as the template.
        wsSource.Range( _
            "A" & headerRow & ":M" & headerRow + 1).Copy

        wsNew.Range("A1:M2").PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False

    End If

    wsNew.Range("A1:M1").AutoFilter

    Set CreateLedgerDestinationSheet = wsNew
    Exit Function

CreateError:

    savedErrorNumber = Err.Number
    savedErrorDescription = Err.Description

    On Error Resume Next

    If Not wsNew Is Nothing Then
        Application.DisplayAlerts = False
        wsNew.Delete
        Application.DisplayAlerts = True
    End If

    On Error GoTo 0

    Err.Raise savedErrorNumber, _
              "CreateLedgerDestinationSheet", _
              "Could not create destination sheet '" & _
              destinationName & "': " & savedErrorDescription

End Function

Private Function GetLastDataRow(ByVal ws As Worksheet, ByVal firstColumn As String, ByVal lastColumn As String) As Long

    Dim searchRange As Range
    Dim foundCell As Range

    Set searchRange = ws.Range(firstColumn & ":" & lastColumn)

    Set foundCell = searchRange.Find(What:="*", After:=searchRange.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)

    If foundCell Is Nothing Then

        GetLastDataRow = 1

    Else

        GetLastDataRow = foundCell.Row

    End If

End Function

Private Function WorksheetExists(ByVal wb As Workbook, ByVal worksheetName As String) As Boolean

    Dim ws As Worksheet

    If Len(Trim$(worksheetName)) = 0 Then

        WorksheetExists = False
        Exit Function

    End If

    On Error Resume Next

    Set ws = wb.Worksheets(worksheetName)

    On Error GoTo 0

    WorksheetExists = Not ws Is Nothing

End Function

Private Function ControlBoolean(ByVal wsControl As Worksheet, ByVal cellAddress As String, ByVal defaultValue As Boolean) As Boolean

    Dim inputValue As Variant
    Dim inputText As String

    inputValue = wsControl.Range(cellAddress).Value2

    If IsError(inputValue) Then

        ControlBoolean = defaultValue
        Exit Function

    End If

    If IsEmpty(inputValue) Or IsNull(inputValue) Then

        ControlBoolean = defaultValue
        Exit Function

    End If

    If VarType(inputValue) = vbBoolean Then

        ControlBoolean = CBool(inputValue)
        Exit Function

    End If

    inputText = UCase$(Trim$(CStr(inputValue)))

    Select Case inputText

        Case "TRUE", "YES", "Y", "1"
            ControlBoolean = True

        Case "FALSE", "NO", "N", "0"
            ControlBoolean = False

        Case Else
            ControlBoolean = defaultValue

    End Select

End Function

Private Function ControlLong(ByVal wsControl As Worksheet, ByVal cellAddress As String, ByVal defaultValue As Long, ByVal minimumValue As Long) As Long

    Dim inputValue As Variant
    Dim resultValue As Long

    inputValue = wsControl.Range(cellAddress).Value2

    If IsError(inputValue) Then

        resultValue = defaultValue

    ElseIf IsEmpty(inputValue) Or IsNull(inputValue) Then

        resultValue = defaultValue

    ElseIf Not IsNumeric(inputValue) Then

        resultValue = defaultValue

    Else

        resultValue = CLng(Fix(CDbl(inputValue)))

    End If

    If resultValue < minimumValue Then

        resultValue = minimumValue

    End If

    ControlLong = resultValue

End Function

Private Function textValue(ByVal inputValue As Variant) As String

    If IsError(inputValue) Then

        textValue = vbNullString

    ElseIf IsEmpty(inputValue) Or IsNull(inputValue) Then

        textValue = vbNullString

    Else

        textValue = CStr(inputValue)

    End If

End Function

Private Sub ApplyLedgerFormats(ByVal wsDest As Worksheet, ByVal lastImportedRow As Long)

    If lastImportedRow < 2 Then Exit Sub

    wsDest.Range("A2:M2").Copy
    wsDest.Range("A2:M" & lastImportedRow).PasteSpecial Paste:=xlPasteFormats

    Application.CutCopyMode = False

    wsDest.Range("A2:A" & lastImportedRow).numberFormat = "dd-mmm-yyyy"
    wsDest.Range("K2:K" & lastImportedRow).numberFormat = "dd-mmm-yyyy"

    wsDest.Range("G2:J" & lastImportedRow).numberFormat = "#,##0.00;[Red](#,##0.00);-"

    wsDest.Range("A1:M1").AutoFilter

End Sub

Private Sub UpdateAudit(ByVal wsControl As Worksheet, ByVal statusText As String, ByVal sourcePath As String, ByVal igstRows As Long, ByVal cgstRows As Long, ByVal sgstRows As Long)

    wsControl.Range("H144").Value2 = statusText
    wsControl.Range("H145").value = Now
    wsControl.Range("H146").Value2 = sourcePath
    wsControl.Range("H147").Value2 = igstRows
    wsControl.Range("H148").Value2 = cgstRows
    wsControl.Range("H149").Value2 = sgstRows

    wsControl.Range("H145").numberFormat = "dd-mmm-yyyy hh:mm:ss"
    wsControl.Range("H147:H149").numberFormat = "#,##0"

End Sub

Private Sub AppendText(ByRef existingText As String, ByVal newText As String)

    If Len(Trim$(newText)) = 0 Then Exit Sub

    If Len(existingText) > 0 Then

        existingText = existingText & vbCrLf

    End If

    existingText = existingText & newText

End Sub

