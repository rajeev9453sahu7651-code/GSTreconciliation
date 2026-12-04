Attribute VB_Name = "export"
Option Explicit

'==============================================================
' EXPORT SELECTED WORKSHEETS AS A MACRO-FREE XLSX
'==============================================================
Public Sub Export_MacroFree_Copy()

    Dim wbSource As Workbook
    Dim wbExport As Workbook
    Dim ws As Worksheet

    Dim selectedSheets As Object
    Dim sheetSelection As Variant

    Dim formulaResponse As VbMsgBoxResult
    Dim replaceResponse As VbMsgBoxResult
    Dim keepFormulas As Boolean

    Dim savePath As Variant
    Dim suggestedPath As String
    Dim sourceExtension As String
    Dim baseName As String
    Dim tempFolder As String
    Dim tempPath As String

    Dim i As Long
    Dim errorMessage As String
    Dim brokenFormulaSheets As String

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim oldStatusBar As Variant
    Dim settingsStored As Boolean

    On Error GoTo ExportError

    Set wbSource = ThisWorkbook

    '----------------------------------------------------------
    ' Store current Excel settings
    '----------------------------------------------------------
    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts
    oldStatusBar = Application.StatusBar
    settingsStored = True

    '----------------------------------------------------------
    ' Ask which worksheets should be exported
    '----------------------------------------------------------
    sheetSelection = AskUserForExportSheets(wbSource)

    'Application.InputBox returns Boolean False when cancelled.
    If VarType(sheetSelection) = vbBoolean Then Exit Sub

    Set selectedSheets = ParseSheetSelection( _
                             wb:=wbSource, _
                             selectionText:=CStr(sheetSelection) _
                         )

    If selectedSheets Is Nothing Then Exit Sub

    If selectedSheets.Count = 0 Then

        MsgBox _
            "No worksheets were selected.", _
            vbExclamation, _
            "Export Cancelled"

        Exit Sub

    End If

    '----------------------------------------------------------
    ' Ask whether formulas should be retained
    '----------------------------------------------------------
    formulaResponse = MsgBox( _
        "Do you want to keep formulas in the exported workbook?" & _
        vbCrLf & vbCrLf & _
        "YES - Keep formulas" & vbCrLf & _
        "NO - Convert formulas to their current values" & vbCrLf & _
        "CANCEL - Stop the export" & _
        vbCrLf & vbCrLf & _
        "When keeping formulas, you must also select every sheet " & _
        "used by those formulas. Otherwise the export will stop " & _
        "if broken #REF! formulas are detected.", _
        vbYesNoCancel + vbQuestion, _
        "Formula Export Option" _
    )

    If formulaResponse = vbCancel Then Exit Sub

    keepFormulas = (formulaResponse = vbYes)

    '----------------------------------------------------------
    ' Build suggested output filename
    '----------------------------------------------------------
    baseName = wbSource.name

    If InStrRev(baseName, ".") > 0 Then

        sourceExtension = Mid$( _
                              baseName, _
                              InStrRev(baseName, ".") _
                          )

        baseName = Left$( _
                       baseName, _
                       InStrRev(baseName, ".") - 1 _
                   )

    Else

        sourceExtension = ".xlsm"

    End If

    suggestedPath = GetSuggestedExportPath( _
                        wbSource, _
                        baseName & _
                        "_Selected_Export_" & _
                        Format(Now, "yyyymmdd_hhnnss") & _
                        ".xlsx" _
                    )

    '----------------------------------------------------------
    ' Ask where the export should be saved
    '----------------------------------------------------------
    savePath = Application.GetSaveAsFilename( _
                    InitialFileName:=suggestedPath, _
                    FileFilter:= _
                        "Excel Workbook (*.xlsx), *.xlsx", _
                    Title:="Save Selected Worksheets" _
               )

    If VarType(savePath) = vbBoolean Then Exit Sub

    savePath = CStr(savePath)

    'Ensure XLSX extension.
    If LCase$(Right$(CStr(savePath), 5)) <> ".xlsx" Then
        savePath = CStr(savePath) & ".xlsx"
    End If

    'Prevent overwriting the source workbook.
    If Len(wbSource.Path) > 0 Then

        If StrComp( _
               CStr(savePath), _
               wbSource.FullName, _
               vbTextCompare _
           ) = 0 Then

            MsgBox _
                "Please select a different filename from the " & _
                "source workbook.", _
                vbExclamation, _
                "Export Cancelled"

            Exit Sub

        End If

    End If

    'Confirm replacement when file already exists.
    If FileExists(CStr(savePath)) Then

        replaceResponse = MsgBox( _
            "The selected export file already exists." & _
            vbCrLf & vbCrLf & _
            "Do you want to replace it?", _
            vbQuestion + vbYesNo, _
            "Confirm Replace" _
        )

        If replaceResponse <> vbYes Then Exit Sub

    End If

    '----------------------------------------------------------
    ' Optimize Excel during export
    '----------------------------------------------------------
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.StatusBar = _
        "Calculating workbook before export..."

    Application.Calculation = xlCalculationAutomatic
    Application.CalculateFullRebuild

    '----------------------------------------------------------
    ' Create temporary full copy
    '----------------------------------------------------------
    tempFolder = Environ$("TEMP")

    If Len(tempFolder) = 0 Then
        tempFolder = Application.DefaultFilePath
    End If

    If Len(tempFolder) = 0 Then
        Err.Raise _
            vbObjectError + 1000, _
            "Export_MacroFree_Copy", _
            "A temporary folder could not be identified."
    End If

    If Right$(tempFolder, 1) <> Application.PathSeparator Then
        tempFolder = tempFolder & Application.PathSeparator
    End If

    Randomize

    tempPath = tempFolder & _
               "~Selected_Export_" & _
               Format(Now, "yyyymmdd_hhnnss") & _
               "_" & _
               Format$(CLng(Rnd() * 1000000), "000000") & _
               sourceExtension

    wbSource.SaveCopyAs tempPath

    '----------------------------------------------------------
    ' Open temporary copy
    '----------------------------------------------------------
    Application.StatusBar = "Opening temporary export copy..."

    Set wbExport = Workbooks.Open( _
                        fileName:=tempPath, _
                        UpdateLinks:=0, _
                        ReadOnly:=False, _
                        AddToMru:=False _
                   )

    Application.Calculation = xlCalculationManual

    '----------------------------------------------------------
    ' Convert formulas to values, when requested
    '
    ' Conversion takes place before sheets are deleted so that
    ' formulas can obtain their final values from dependency
    ' sheets that may not be included in the export.
    '----------------------------------------------------------
    If Not keepFormulas Then

        Application.StatusBar = _
            "Converting formulas to values..."

        For Each ws In wbExport.Worksheets

            If selectedSheets.Exists(ws.name) Then
                FreezeWorksheetFormulas ws
            End If

        Next ws

    End If

    '----------------------------------------------------------
    ' Delete worksheets not selected by the user
    '----------------------------------------------------------
    Application.StatusBar = _
        "Removing unselected worksheets..."

    For i = wbExport.Worksheets.Count To 1 Step -1

        If Not selectedSheets.Exists( _
                   wbExport.Worksheets(i).name _
               ) Then

            wbExport.Worksheets(i).Delete

        End If

    Next i

    If wbExport.Worksheets.Count = 0 Then

        Err.Raise _
            vbObjectError + 1001, _
            "Export_MacroFree_Copy", _
            "The export does not contain any worksheets."

    End If

    '----------------------------------------------------------
    ' Remove buttons, controls and macro-assigned shapes
    '----------------------------------------------------------
    Application.StatusBar = _
        "Removing macro buttons and controls..."

    RemoveMacroButtonsAndControls wbExport

    '----------------------------------------------------------
    ' Remove broken workbook names
    '----------------------------------------------------------
    Application.StatusBar = _
        "Cleaning workbook names..."

    DeleteBrokenWorkbookNames wbExport

    '----------------------------------------------------------
    ' Check retained formulas for broken worksheet references
    '----------------------------------------------------------
    If keepFormulas Then

        Application.StatusBar = _
            "Checking formulas for broken references..."

        brokenFormulaSheets = _
            GetBrokenFormulaSheetList(wbExport)

        If Len(brokenFormulaSheets) > 0 Then

            Err.Raise _
                vbObjectError + 1002, _
                "Export_MacroFree_Copy", _
                "Keeping formulas created broken #REF! " & _
                "references on the following sheet(s):" & _
                vbCrLf & vbCrLf & _
                brokenFormulaSheets & _
                vbCrLf & _
                "Run the export again and select the required " & _
                "dependency sheets, or choose to convert " & _
                "formulas to values."

        End If

    Else

        'External links are no longer required after all
        'formulas have been converted to values.
        Application.StatusBar = _
            "Removing external workbook links..."

        BreakExcelWorkbookLinks wbExport

    End If

    '----------------------------------------------------------
    ' Remove existing output after replacement approval
    '----------------------------------------------------------
    If FileExists(CStr(savePath)) Then
        Kill CStr(savePath)
    End If

    '----------------------------------------------------------
    ' Save as macro-free XLSX
    '----------------------------------------------------------
    Application.StatusBar = _
        "Saving macro-free XLSX export..."

    wbExport.SaveAs _
        fileName:=CStr(savePath), _
        FileFormat:=xlOpenXMLWorkbook, _
        CreateBackup:=False, _
        Local:=True

    wbExport.Close SaveChanges:=False
    Set wbExport = Nothing

    'Remove temporary source copy.
    If FileExists(tempPath) Then
        Kill tempPath
    End If

    '----------------------------------------------------------
    ' Restore Excel settings
    '----------------------------------------------------------
    RestoreExcelSettings _
        oldCalculation, _
        oldScreenUpdating, _
        oldEnableEvents, _
        oldDisplayAlerts, _
        oldStatusBar

    MsgBox _
        "The selected worksheets were exported successfully." & _
        vbCrLf & vbCrLf & _
        "Worksheets exported: " & selectedSheets.Count & _
        vbCrLf & _
        "Formula treatment: " & _
        IIf( _
            keepFormulas, _
            "Formulas retained", _
            "Formulas converted to values" _
        ) & _
        vbCrLf & _
        "File type: Macro-free XLSX" & _
        vbCrLf & vbCrLf & _
        "Saved as:" & vbCrLf & _
        CStr(savePath), _
        vbInformation, _
        "Export Complete"

    Exit Sub

'==============================================================
' ERROR HANDLER
'==============================================================
ExportError:

    errorMessage = Err.Description

    On Error Resume Next

    If Not wbExport Is Nothing Then
        wbExport.Close SaveChanges:=False
    End If

    If Len(tempPath) > 0 Then

        If FileExists(tempPath) Then
            Kill tempPath
        End If

    End If

    If settingsStored Then

        RestoreExcelSettings _
            oldCalculation, _
            oldScreenUpdating, _
            oldEnableEvents, _
            oldDisplayAlerts, _
            oldStatusBar

    End If

    On Error GoTo 0

    MsgBox _
        "The export could not be completed." & _
        vbCrLf & vbCrLf & _
        "Reason: " & errorMessage, _
        vbCritical, _
        "Export Error"

End Sub

'==============================================================
' ASK USER WHICH WORKSHEETS TO EXPORT
'==============================================================
Private Function AskUserForExportSheets( _
    ByVal wb As Workbook _
) As Variant

    Dim userEntry As Variant

    'Display worksheet names separately so the InputBox prompt
    'does not become too long.
    ShowWorksheetList wb

    userEntry = Application.InputBox( _
        Prompt:= _
            "Enter worksheet numbers to export." & _
            vbCrLf & vbCrLf & _
            "Examples:" & vbCrLf & _
            "1,3,5" & vbCrLf & _
            "2-6" & vbCrLf & _
            "1,4-7,10" & vbCrLf & _
            "ALL", _
        Title:="Select Worksheets to Export", _
        Default:="ALL", _
        Type:=2 _
    )

    AskUserForExportSheets = userEntry

End Function

'==============================================================
' DISPLAY NUMBERED WORKSHEET LIST
'==============================================================
Private Sub ShowWorksheetList( _
    ByVal wb As Workbook _
)

    Dim ws As Worksheet
    Dim messageChunk As String
    Dim sheetLine As String
    Dim sheetNumber As Long
    Dim partNumber As Long

    partNumber = 1
    messageChunk = "Available worksheets:" & vbCrLf & vbCrLf

    For Each ws In wb.Worksheets

        If ws.Visible = xlSheetVisible Then

            sheetNumber = sheetNumber + 1

            sheetLine = CStr(sheetNumber) & ". " & _
                        ws.name & vbCrLf

            'Split long lists into multiple message boxes.
            If Len(messageChunk) + Len(sheetLine) > 900 Then

                MsgBox _
                    messageChunk, _
                    vbInformation, _
                    "Worksheet List - Part " & partNumber

                partNumber = partNumber + 1
                messageChunk = vbNullString

            End If

            messageChunk = messageChunk & sheetLine

        End If

    Next ws

    If Len(messageChunk) > 0 Then

        MsgBox _
            messageChunk, _
            vbInformation, _
            "Worksheet List - Part " & partNumber

    End If

End Sub

'==============================================================
' PARSE THE USER'S WORKSHEET SELECTION
'==============================================================
Private Function ParseSheetSelection( _
    ByVal wb As Workbook, _
    ByVal selectionText As String _
) As Object

    Dim selectedSheets As Object
    Dim selectionParts As Variant
    Dim rangeParts As Variant
    Dim ws As Worksheet

    Dim visibleSheets As Object
    Dim itemText As String
    Dim startNumber As Long
    Dim endNumber As Long
    Dim sheetNumber As Long
    Dim temporaryNumber As Long
    Dim i As Long

    Set selectedSheets = _
        CreateObject("Scripting.Dictionary")

    selectedSheets.CompareMode = vbTextCompare

    '--------------------------------------------------------
    ' Build a numbered list of visible sheets only, so the
    ' numbering matches what ShowWorksheetList displayed.
    '--------------------------------------------------------
    Set visibleSheets = CreateObject("Scripting.Dictionary")

    For Each ws In wb.Worksheets

        If ws.Visible = xlSheetVisible Then
            visibleSheets.Add visibleSheets.Count + 1, ws.name
        End If

    Next ws

    selectionText = Trim$(selectionText)
    selectionText = Replace(selectionText, " ", vbNullString)
    selectionText = Replace(selectionText, ";", ",")

    If Len(selectionText) = 0 Then
        GoTo InvalidSelection
    End If

    'Select every visible worksheet.
    If UCase$(selectionText) = "ALL" Then

        For Each ws In wb.Worksheets

            If ws.Visible = xlSheetVisible Then
                AddSheetToSelection selectedSheets, ws
            End If

        Next ws

        Set ParseSheetSelection = selectedSheets
        Exit Function

    End If

    selectionParts = Split(selectionText, ",")

    For i = LBound(selectionParts) To UBound(selectionParts)

        itemText = Trim$(CStr(selectionParts(i)))

        If Len(itemText) = 0 Then
            GoTo InvalidSelection
        End If

        'Selection contains a range such as 3-7.
        If InStr(1, itemText, "-", vbBinaryCompare) > 0 Then

            rangeParts = Split(itemText, "-")

            If UBound(rangeParts) <> 1 Then
                GoTo InvalidSelection
            End If

            If Not TryGetWholeNumber( _
                       CStr(rangeParts(0)), _
                       startNumber _
                   ) Then

                GoTo InvalidSelection

            End If

            If Not TryGetWholeNumber( _
                       CStr(rangeParts(1)), _
                       endNumber _
                   ) Then

                GoTo InvalidSelection

            End If

            'Allow reversed ranges such as 7-3.
            If startNumber > endNumber Then

                temporaryNumber = startNumber
                startNumber = endNumber
                endNumber = temporaryNumber

            End If

            If startNumber < 1 Or _
               endNumber > visibleSheets.Count Then

                GoTo InvalidSelection

            End If

            For sheetNumber = startNumber To endNumber

                AddSheetToSelection _
                    selectedSheets, _
                    wb.Worksheets(CStr(visibleSheets(sheetNumber)))

            Next sheetNumber

        Else

            'Selection contains one worksheet number.
            If Not TryGetWholeNumber( _
                       itemText, _
                       sheetNumber _
                   ) Then

                GoTo InvalidSelection

            End If

            If sheetNumber < 1 Or _
               sheetNumber > visibleSheets.Count Then

                GoTo InvalidSelection

            End If

            AddSheetToSelection _
                selectedSheets, _
                wb.Worksheets(CStr(visibleSheets(sheetNumber)))

        End If

    Next i

    Set ParseSheetSelection = selectedSheets
    Exit Function

InvalidSelection:

    MsgBox _
        "The worksheet selection is invalid." & _
        vbCrLf & vbCrLf & _
        "Use one of these formats:" & vbCrLf & _
        "1,3,5" & vbCrLf & _
        "2-6" & vbCrLf & _
        "1,4-7,10" & vbCrLf & _
        "ALL", _
        vbExclamation, _
        "Invalid Selection"

    Set ParseSheetSelection = Nothing

End Function

'==============================================================
' VALIDATE AND RETURN A WHOLE NUMBER
'==============================================================
Private Function TryGetWholeNumber( _
    ByVal numberText As String, _
    ByRef resultNumber As Long _
) As Boolean

    Dim numericValue As Double

    numberText = Trim$(numberText)

    If Len(numberText) = 0 Then Exit Function
    If Not IsNumeric(numberText) Then Exit Function

    numericValue = CDbl(numberText)

    If numericValue <> Fix(numericValue) Then Exit Function

    If numericValue < -2147483648# Or _
       numericValue > 2147483647# Then

        Exit Function

    End If

    resultNumber = CLng(numericValue)
    TryGetWholeNumber = True

End Function

'==============================================================
' ADD WORKSHEET TO SELECTION DICTIONARY
'==============================================================
Private Sub AddSheetToSelection( _
    ByVal selectedSheets As Object, _
    ByVal ws As Worksheet _
)

    If Not selectedSheets.Exists(ws.name) Then

        selectedSheets.Add _
            key:=ws.name, _
            item:=True

    End If

End Sub

'==============================================================
' CONVERT WORKSHEET FORMULAS TO CURRENT VALUES
'==============================================================
Private Sub FreezeWorksheetFormulas( _
    ByVal ws As Worksheet _
)

    Dim formulaCells As Range
    Dim formulaArea As Range
    Dim conversionError As Long
    Dim conversionDescription As String

    Set formulaCells = Nothing

    On Error Resume Next

    Set formulaCells = _
        ws.UsedRange.SpecialCells(xlCellTypeFormulas)

    On Error GoTo 0

    If formulaCells Is Nothing Then Exit Sub

    For Each formulaArea In formulaCells.Areas

        conversionError = 0
        conversionDescription = vbNullString

        'First attempt: direct values assignment.
        On Error Resume Next

        formulaArea.Value2 = formulaArea.Value2

        conversionError = Err.Number
        conversionDescription = Err.Description
        Err.Clear

        On Error GoTo 0

        'Fallback: copy and paste values.
        If conversionError <> 0 Then

            conversionError = 0
            conversionDescription = vbNullString

            On Error Resume Next

            formulaArea.Copy
            formulaArea.PasteSpecial Paste:=xlPasteValues
            Application.CutCopyMode = False

            conversionError = Err.Number
            conversionDescription = Err.Description
            Err.Clear

            On Error GoTo 0

        End If

        If conversionError <> 0 Then

            Err.Raise _
                vbObjectError + 1100, _
                "FreezeWorksheetFormulas", _
                "Formulas could not be converted on sheet '" & _
                ws.name & "', range " & _
                formulaArea.address(False, False) & "." & _
                vbCrLf & _
                conversionDescription

        End If

    Next formulaArea

    Application.CutCopyMode = False

End Sub

'==============================================================
' REMOVE BUTTONS, FORM CONTROLS AND ACTIVEX CONTROLS
'==============================================================
Private Sub RemoveMacroButtonsAndControls( _
    ByVal wb As Workbook _
)

    Dim ws As Worksheet
    Dim shp As Shape
    Dim oleObj As OLEObject
    Dim actionName As String
    Dim i As Long

    For Each ws In wb.Worksheets

        'Remove ActiveX controls while preserving other
        'embedded OLE objects.
        For i = ws.OLEObjects.Count To 1 Step -1

            Set oleObj = Nothing

            On Error Resume Next
            Set oleObj = ws.OLEObjects(i)
            On Error GoTo 0

            If Not oleObj Is Nothing Then

                On Error Resume Next

                If oleObj.OLEType = xlOLEControl Then
                    oleObj.Delete
                End If

                On Error GoTo 0

            End If

        Next i

        'Remove Forms controls and macro-assigned shapes.
        For i = ws.Shapes.Count To 1 Step -1

            Set shp = Nothing

            On Error Resume Next
            Set shp = ws.Shapes(i)
            On Error GoTo 0

            If Not shp Is Nothing Then

                If shp.Type = msoFormControl Then

                    On Error Resume Next
                    shp.Delete
                    On Error GoTo 0

                ElseIf shp.Type = msoGroup Then

                    If ShapeOrGroupHasMacroAction(shp) Then

                        On Error Resume Next
                        shp.Delete
                        On Error GoTo 0

                    End If

                Else

                    actionName = vbNullString

                    On Error Resume Next
                    actionName = shp.OnAction
                    On Error GoTo 0

                    If Len(Trim$(actionName)) > 0 Then

                        On Error Resume Next
                        shp.Delete
                        On Error GoTo 0

                    End If

                End If

            End If

        Next i

    Next ws

End Sub

'==============================================================
' CHECK SHAPE OR GROUP FOR MACRO ACTION
'==============================================================
Private Function ShapeOrGroupHasMacroAction( _
    ByVal shp As Shape _
) As Boolean

    Dim childShape As Shape
    Dim actionName As String
    Dim i As Long

    actionName = vbNullString

    On Error Resume Next
    actionName = shp.OnAction
    On Error GoTo 0

    If Len(Trim$(actionName)) > 0 Then

        ShapeOrGroupHasMacroAction = True
        Exit Function

    End If

    If shp.Type <> msoGroup Then Exit Function

    For i = 1 To shp.GroupItems.Count

        Set childShape = Nothing

        On Error Resume Next
        Set childShape = shp.GroupItems.item(i)
        On Error GoTo 0

        If Not childShape Is Nothing Then

            If ShapeOrGroupHasMacroAction(childShape) Then

                ShapeOrGroupHasMacroAction = True
                Exit Function

            End If

        End If

    Next i

End Function

'==============================================================
' DELETE BROKEN WORKBOOK AND WORKSHEET NAMES
'==============================================================
Private Sub DeleteBrokenWorkbookNames( _
    ByVal wb As Workbook _
)

    Dim nm As name
    Dim refersToText As String
    Dim i As Long

    For i = wb.names.Count To 1 Step -1

        Set nm = Nothing
        refersToText = vbNullString

        On Error Resume Next

        Set nm = wb.names(i)

        If Not nm Is Nothing Then
            refersToText = nm.RefersTo
        End If

        On Error GoTo 0

        If InStr( _
               1, _
               refersToText, _
               "#REF!", _
               vbTextCompare _
           ) > 0 Then

            On Error Resume Next
            nm.Delete
            On Error GoTo 0

        End If

    Next i

End Sub

'==============================================================
' FIND SHEETS CONTAINING BROKEN #REF! FORMULAS
'==============================================================
Private Function GetBrokenFormulaSheetList( _
    ByVal wb As Workbook _
) As String

    Dim ws As Worksheet
    Dim formulaCells As Range
    Dim formulaArea As Range
    Dim foundCell As Range
    Dim resultText As String

    For Each ws In wb.Worksheets

        Set formulaCells = Nothing
        Set foundCell = Nothing

        On Error Resume Next

        Set formulaCells = _
            ws.UsedRange.SpecialCells(xlCellTypeFormulas)

        On Error GoTo 0

        If Not formulaCells Is Nothing Then

            For Each formulaArea In formulaCells.Areas

                Set foundCell = Nothing

                On Error Resume Next

                Set foundCell = formulaArea.Find( _
                    What:="#REF!", _
                    LookIn:=xlFormulas, _
                    LookAt:=xlPart, _
                    SearchOrder:=xlByRows, _
                    SearchDirection:=xlNext, _
                    MatchCase:=False _
                )

                On Error GoTo 0

                If Not foundCell Is Nothing Then

                    resultText = resultText & _
                                 "- " & ws.name & _
                                 " (" & _
                                 foundCell.address(False, False) & _
                                 ")" & vbCrLf

                    Exit For

                End If

            Next formulaArea

        End If

    Next ws

    GetBrokenFormulaSheetList = resultText

End Function

'==============================================================
' BREAK REMAINING EXCEL WORKBOOK LINKS
'==============================================================
Private Sub BreakExcelWorkbookLinks( _
    ByVal wb As Workbook _
)

    Dim externalLinks As Variant
    Dim i As Long

    externalLinks = Empty

    On Error Resume Next

    externalLinks = _
        wb.LinkSources(Type:=xlLinkTypeExcelLinks)

    On Error GoTo 0

    If IsArray(externalLinks) Then

        For i = LBound(externalLinks) To UBound(externalLinks)

            On Error Resume Next

            wb.BreakLink _
                name:=CStr(externalLinks(i)), _
                Type:=xlLinkTypeExcelLinks

            On Error GoTo 0

        Next i

    ElseIf Not IsEmpty(externalLinks) Then

        If Len(CStr(externalLinks)) > 0 Then

            On Error Resume Next

            wb.BreakLink _
                name:=CStr(externalLinks), _
                Type:=xlLinkTypeExcelLinks

            On Error GoTo 0

        End If

    End If

End Sub

'==============================================================
' BUILD SUGGESTED EXPORT PATH
'==============================================================
Private Function GetSuggestedExportPath( _
    ByVal wb As Workbook, _
    ByVal exportFileName As String _
) As String

    Dim exportFolder As String

    exportFolder = wb.Path

    'URL-based SharePoint or OneDrive paths may not work as the
    'initial filename in every Excel version.
    If Len(exportFolder) = 0 Or _
       InStr(1, exportFolder, "://", vbTextCompare) > 0 Then

        exportFolder = Application.DefaultFilePath

    End If

    If Len(exportFolder) = 0 Then

        GetSuggestedExportPath = exportFileName

    Else

        If Right$(exportFolder, 1) <> _
           Application.PathSeparator Then

            exportFolder = exportFolder & _
                           Application.PathSeparator

        End If

        GetSuggestedExportPath = _
            exportFolder & exportFileName

    End If

End Function

'==============================================================
' CHECK WHETHER FILE EXISTS
'==============================================================
Private Function FileExists( _
    ByVal filePath As String _
) As Boolean

    Dim foundFileName As String

    On Error Resume Next

    foundFileName = Dir$(filePath)
    FileExists = (Len(foundFileName) > 0)

    On Error GoTo 0

End Function

'==============================================================
' RESTORE EXCEL APPLICATION SETTINGS
'==============================================================
Private Sub RestoreExcelSettings( _
    ByVal savedCalculation As XlCalculation, _
    ByVal savedScreenUpdating As Boolean, _
    ByVal savedEnableEvents As Boolean, _
    ByVal savedDisplayAlerts As Boolean, _
    ByVal savedStatusBar As Variant _
)

    On Error Resume Next

    Application.Calculation = savedCalculation
    Application.ScreenUpdating = savedScreenUpdating
    Application.EnableEvents = savedEnableEvents
    Application.DisplayAlerts = savedDisplayAlerts
    Application.StatusBar = savedStatusBar
    Application.CutCopyMode = False

    On Error GoTo 0

End Sub



