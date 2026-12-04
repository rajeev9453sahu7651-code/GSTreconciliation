Attribute VB_Name = "Install_State_Reco_SAP_btn"
Option Explicit

Private Const SAP_SOURCE_SHEET As String = "SAP Dump"
Private Const STATE_CONTROL_SHEET As String = "State_Reco_Control"

Private Const FIRST_MAPPING_ROW As Long = 12
Private Const FALLBACK_LAST_MAPPING_ROW As Long = 27

Private Const SELECTOR_HEADER_ROW As Long = 41
Private Const FIRST_SELECTOR_ROW As Long = 42

Private Const COL_CHECKBOX As Long = 1       'A
Private Const COL_LOCATION As Long = 2       'B
Private Const COL_MAPPED_STATE As Long = 3   'C
Private Const COL_SELECTED As Long = 4       'D
Private Const COL_NOTES As Long = 5          'E
Private Const COL_CHECKBOX_NAME As Long = 6  'F
Private Const COL_ROW_COUNT As Long = 7      'G

Private Const CHECKBOX_PREFIX As String = _
    "chkStateLocation_"


'==========================================================
' INSTALL / REFRESH BUTTONS
'==========================================================
Public Sub Install_State_Reco_Button()

    Dim ws As Worksheet

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets( _
        STATE_CONTROL_SHEET)

    'Main button near the top of the control sheet.
    SEL_CreateButton _
        ws, _
        "btnCreateStateSAPExtract", _
        "Select Locations / Create Extract", _
        "Open_State_Location_Selector", _
        ws.Range("B4").Left, _
        ws.Range("B4").Top, _
        ws.Range("B4:E4").Width, _
        28, _
        RGB(68, 114, 196)

    'Button used after selecting locations.
    SEL_CreateButton _
        ws, _
        "btnExtractSelectedLocations", _
        "Extract Selected Locations", _
        "Extract_Selected_State_Locations", _
        ws.Range("D37").Left, _
        ws.Range("D37").Top, _
        ws.Range("D37:G37").Width, _
        24, _
        RGB(0, 112, 192)

    SEL_CreateButton _
        ws, _
        "btnSelectAllStateLocations", _
        "Select All", _
        "Select_All_State_Locations", _
        ws.Range("D38").Left, _
        ws.Range("D38").Top, _
        ws.Range("D38:E38").Width, _
        22, _
        RGB(112, 173, 71)

    SEL_CreateButton _
        ws, _
        "btnClearStateLocations", _
        "Clear All", _
        "Clear_State_Location_Selection", _
        ws.Range("F38").Left, _
        ws.Range("F38").Top, _
        ws.Range("F38:G38").Width, _
        22, _
        RGB(127, 127, 127)

    MsgBox _
        "The multi-location SAP extract buttons " & _
        "have been installed.", _
        vbInformation, _
        "State SAP Extract"

    Exit Sub

ErrorHandler:

    MsgBox _
        "The buttons could not be installed." & _
        vbCrLf & vbCrLf & _
        Err.Description, _
        vbCritical, _
        "State SAP Extract"

End Sub


'==========================================================
' COMPATIBILITY WRAPPER
'
' Existing buttons and Import_SAP_Dump may still call this
' procedure. It now opens the checkbox selector.
'==========================================================
Public Sub Create_State_Wise_SAP_Extract()

    Open_State_Location_Selector

End Sub


'==========================================================
' BUILD AND DISPLAY LOCATION CHECKBOXES
'==========================================================
Public Sub Open_State_Location_Selector()

    Dim wb As Workbook
    Dim wsSource As Worksheet
    Dim wsControl As Worksheet

    Dim locationCounts As Object
    Dim locationMap As Object

    Dim locationValues As Variant
    Dim locationList() As String

    Dim lastSourceRow As Long
    Dim locationColumn As Long
    Dim lastMappingRow As Long
    Dim lastClearRow As Long

    Dim sourceIndex As Long
    Dim selectorRow As Long
    Dim mappingRow As Long
    Dim itemIndex As Long

    Dim locationName As String
    Dim mappedState As String
    Dim checkboxName As String
    Dim actionName As String
    Dim item As Variant

    Dim selectorBox As CheckBox

    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim settingsChanged As Boolean

    On Error GoTo ErrorHandler

    Set wb = ThisWorkbook
    Set wsSource = wb.Worksheets(SAP_SOURCE_SHEET)
    Set wsControl = wb.Worksheets( _
        STATE_CONTROL_SHEET)

    locationColumn = SEL_FindHeaderColumn( _
        wsSource, "LOCATION")

    If locationColumn = 0 Then

        Err.Raise _
            vbObjectError + 5201, _
            "Open_State_Location_Selector", _
            "The LOCATION column was not found " & _
            "on SAP Dump."

    End If

    lastSourceRow = SEL_LastUsedRow(wsSource)

    If lastSourceRow < 2 Then

        Err.Raise _
            vbObjectError + 5202, _
            "Open_State_Location_Selector", _
            "SAP Dump does not contain any data rows."

    End If

    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.StatusBar = _
        "Preparing SAP location selector..."

    settingsChanged = True

    Set locationCounts = _
        CreateObject("Scripting.Dictionary")

    Set locationMap = _
        CreateObject("Scripting.Dictionary")

    locationCounts.CompareMode = vbTextCompare
    locationMap.CompareMode = vbTextCompare

    '------------------------------------------------------
    ' Read unique nonblank LOCATION values and row counts
    '------------------------------------------------------
    locationValues = wsSource.Range( _
        wsSource.Cells(2, locationColumn), _
        wsSource.Cells(lastSourceRow, locationColumn) _
    ).Value2

    For sourceIndex = 1 To UBound(locationValues, 1)

        locationName = SEL_CleanText( _
            locationValues(sourceIndex, 1))

        If Len(locationName) > 0 Then

            If locationCounts.Exists(locationName) Then

                locationCounts(locationName) = _
                    CLng(locationCounts(locationName)) + 1

            Else

                locationCounts.Add locationName, 1

            End If

        End If

    Next sourceIndex

    If locationCounts.Count = 0 Then

        Err.Raise _
            vbObjectError + 5203, _
            "Open_State_Location_Selector", _
            "No nonblank SAP LOCATION values were found."

    End If

    '------------------------------------------------------
    ' Read the existing location-to-state mapping
    '------------------------------------------------------
    lastMappingRow = SEL_LastMappingRow(wsControl)

    For mappingRow = FIRST_MAPPING_ROW _
        To lastMappingRow

        locationName = SEL_CleanText( _
            wsControl.Cells( _
                mappingRow, "A").Value2)

        mappedState = SEL_CleanText( _
            wsControl.Cells( _
                mappingRow, "B").Value2)

        If Len(locationName) > 0 And _
           Len(mappedState) > 0 Then

            locationMap(locationName) = mappedState

        End If

    Next mappingRow

    '------------------------------------------------------
    ' Sort the unique locations
    '------------------------------------------------------
    ReDim locationList(1 To locationCounts.Count)

    itemIndex = 0

    For Each item In locationCounts.keys

        itemIndex = itemIndex + 1
        locationList(itemIndex) = CStr(item)

    Next item

    SEL_SortTextArray locationList

    '------------------------------------------------------
    ' Remove old checkbox objects and selector rows
    '------------------------------------------------------
    SEL_DeleteSelectorCheckBoxes wsControl

    lastClearRow = Application.Max( _
        100, _
        wsControl.Cells( _
            wsControl.rows.Count, _
            COL_LOCATION).End(xlUp).Row, _
        wsControl.Cells( _
            wsControl.rows.Count, _
            COL_ROW_COUNT).End(xlUp).Row)

    wsControl.Range( _
        wsControl.Cells( _
            FIRST_SELECTOR_ROW, COL_CHECKBOX), _
        wsControl.Cells( _
            lastClearRow, COL_ROW_COUNT) _
    ).ClearContents

    '------------------------------------------------------
    ' Build checkbox selector rows
    '------------------------------------------------------
    actionName = SEL_ActionName( _
        "Update_State_Location_Selection_Status")

    For itemIndex = LBound(locationList) _
        To UBound(locationList)

        selectorRow = _
            FIRST_SELECTOR_ROW + itemIndex - 1

        locationName = locationList(itemIndex)

        If locationMap.Exists(locationName) Then

            mappedState = _
                CStr(locationMap(locationName))

        Else

            mappedState = "Unmapped"

        End If

        checkboxName = _
            CHECKBOX_PREFIX & _
            Format$(selectorRow, "0000")

        With wsControl

            .Cells(selectorRow, COL_LOCATION).Value2 = _
                locationName

            .Cells(selectorRow, COL_MAPPED_STATE).Value2 = _
                mappedState

            .Cells(selectorRow, COL_SELECTED).Value2 = _
                False

            If mappedState = "Unmapped" Then

                .Cells(selectorRow, COL_NOTES).Value2 = _
                    "No reference mapping; location can " & _
                    "still be selected."

            Else

                .Cells(selectorRow, COL_NOTES).Value2 = _
                    "Reference mapping only."

            End If

            .Cells( _
                selectorRow, _
                COL_CHECKBOX_NAME).Value2 = _
                checkboxName

            .Cells( _
                selectorRow, _
                COL_ROW_COUNT).Value2 = _
                CLng(locationCounts(locationName))

            .Cells( _
                selectorRow, _
                COL_ROW_COUNT).numberFormat = _
                "#,##0"

            .rows(selectorRow).RowHeight = 20

        End With

        Set selectorBox = wsControl.CheckBoxes.Add( _
            wsControl.Cells( _
                selectorRow, COL_CHECKBOX).Left + 6, _
            wsControl.Cells( _
                selectorRow, COL_CHECKBOX).Top + 3, _
            14, _
            14)

        With selectorBox

            .name = checkboxName
            .caption = vbNullString

            .LinkedCell = _
                "'" & Replace( _
                    wsControl.name, "'", "''") & _
                "'!" & _
                wsControl.Cells( _
                    selectorRow, _
                    COL_SELECTED).address

            .OnAction = actionName
            .value = xlOff
            .Placement = xlMoveAndSize
            .PrintObject = False

        End With

    Next itemIndex

    If Len(SEL_CleanText( _
        wsControl.Range("B37").Value2)) = 0 Then

        wsControl.Range("B37").Value2 = _
            SEL_CleanText(wsControl.Range("B5").Value2)

    End If

    SEL_CreateSelectorButtons wsControl

    Update_State_Location_Selection_Status

    wsControl.Activate
    Application.GoTo wsControl.Range("A36"), True

SafeExit:

    On Error Resume Next

    If settingsChanged Then

        Application.ScreenUpdating = _
            oldScreenUpdating

        Application.EnableEvents = _
            oldEnableEvents

    End If

    Application.StatusBar = False

    On Error GoTo 0

    Exit Sub

ErrorHandler:

    MsgBox _
        "The SAP location selector could not be created." & _
        vbCrLf & vbCrLf & _
        Err.Description, _
        vbCritical, _
        "SAP Location Selector"

    Resume SafeExit

End Sub


'==========================================================
' EXTRACT SELECTED LOCATIONS
'==========================================================
Public Sub Extract_Selected_State_Locations()

    Dim wb As Workbook
    Dim wsSource As Worksheet
    Dim wsControl As Worksheet
    Dim wsOutput As Worksheet

    Dim selectedLocations As Object

    Dim sourceData As Variant
    Dim outputData() As Variant

    Dim lastSourceRow As Long
    Dim lastSourceColumn As Long
    Dim lastSelectorRow As Long
    Dim locationColumn As Long

    Dim selectorRow As Long
    Dim sourceRow As Long
    Dim outputRow As Long
    Dim columnNumber As Long
    Dim matchingRows As Long

    Dim selectedState As String
    Dim locationName As String
    Dim outputSheetName As String
    Dim answer As VbMsgBoxResult

    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean

    Dim settingsChanged As Boolean
    Dim completedSuccessfully As Boolean
    Dim errorMessage As String

    On Error GoTo ErrorHandler

    Set wb = ThisWorkbook
    Set wsSource = wb.Worksheets(SAP_SOURCE_SHEET)
    Set wsControl = wb.Worksheets( _
        STATE_CONTROL_SHEET)

    selectedState = SEL_CleanText( _
        wsControl.Range("B37").Value2)

    If Len(selectedState) = 0 Then

        MsgBox _
            "Enter the output state name in " & _
            "State_Reco_Control cell B37.", _
            vbExclamation, _
            "State Name Required"

        Exit Sub

    End If

    Set selectedLocations = _
        CreateObject("Scripting.Dictionary")

    selectedLocations.CompareMode = vbTextCompare

    lastSelectorRow = wsControl.Cells( _
        wsControl.rows.Count, _
        COL_LOCATION).End(xlUp).Row

    For selectorRow = FIRST_SELECTOR_ROW _
        To lastSelectorRow

        locationName = SEL_CleanText( _
            wsControl.Cells( _
                selectorRow, _
                COL_LOCATION).Value2)

        If Len(locationName) > 0 Then

            If SEL_ToBoolean( _
                wsControl.Cells( _
                    selectorRow, _
                    COL_SELECTED).Value2) Then

                selectedLocations(locationName) = True

            End If

        End If

    Next selectorRow

    If selectedLocations.Count = 0 Then

        MsgBox _
            "Select at least one SAP LOCATION checkbox.", _
            vbExclamation, _
            "No Locations Selected"

        Exit Sub

    End If

    locationColumn = SEL_FindHeaderColumn( _
        wsSource, "LOCATION")

    If locationColumn = 0 Then

        Err.Raise _
            vbObjectError + 5301, _
            "Extract_Selected_State_Locations", _
            "The LOCATION column was not found " & _
            "on SAP Dump."

    End If

    lastSourceRow = SEL_LastUsedRow(wsSource)
    lastSourceColumn = SEL_LastUsedColumn(wsSource)

    sourceData = wsSource.Range( _
        wsSource.Cells(1, 1), _
        wsSource.Cells( _
            lastSourceRow, _
            lastSourceColumn) _
    ).Value2

    '------------------------------------------------------
    ' Count matching source rows
    '------------------------------------------------------
    For sourceRow = 2 To lastSourceRow

        locationName = SEL_CleanText( _
            sourceData(sourceRow, locationColumn))

        If selectedLocations.Exists(locationName) Then
            matchingRows = matchingRows + 1
        End If

    Next sourceRow

    If matchingRows = 0 Then

        Err.Raise _
            vbObjectError + 5302, _
            "Extract_Selected_State_Locations", _
            "No SAP rows matched the selected locations."

    End If

    If matchingRows + 1 > wsSource.rows.Count Then

        Err.Raise _
            vbObjectError + 5303, _
            "Extract_Selected_State_Locations", _
            "The selected data exceeds Excel's row limit."

    End If

    outputSheetName = SEL_SafeSheetName( _
        "SAP_" & selectedState)

    Set wsOutput = SEL_TrySheet( _
        wb, outputSheetName)

    If Not wsOutput Is Nothing Then

        answer = MsgBox( _
            "Sheet '" & outputSheetName & _
            "' already exists." & vbCrLf & vbCrLf & _
            "Replace it with the new selected-location " & _
            "extract?", _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            "Replace State Extract")

        If answer <> vbYes Then Exit Sub

    End If

    '------------------------------------------------------
    ' Build output array:
    '   Column A = State
    '   Columns B onward = original SAP Dump columns
    '------------------------------------------------------
    ReDim outputData( _
        1 To matchingRows + 1, _
        1 To lastSourceColumn + 1)

    outputData(1, 1) = "State"

    For columnNumber = 1 To lastSourceColumn

        outputData(1, columnNumber + 1) = _
            sourceData(1, columnNumber)

    Next columnNumber

    outputRow = 1

    For sourceRow = 2 To lastSourceRow

        locationName = SEL_CleanText( _
            sourceData(sourceRow, locationColumn))

        If selectedLocations.Exists(locationName) Then

            outputRow = outputRow + 1

            outputData(outputRow, 1) = _
                selectedState

            For columnNumber = 1 To lastSourceColumn

                outputData( _
                    outputRow, _
                    columnNumber + 1) = _
                    sourceData( _
                        sourceRow, _
                        columnNumber)

            Next columnNumber

        End If

    Next sourceRow

    '------------------------------------------------------
    ' Store Excel settings
    '------------------------------------------------------
    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts

    settingsChanged = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = _
        "Creating " & outputSheetName & "..."

    '------------------------------------------------------
    ' Replace existing output only after array is complete
    '------------------------------------------------------
    If Not wsOutput Is Nothing Then

        wsControl.Activate

        Application.DisplayAlerts = False
        wsOutput.Delete
        Application.DisplayAlerts = oldDisplayAlerts

        Set wsOutput = Nothing

    End If

    Set wsOutput = wb.Worksheets.Add( _
        After:=wsSource)

    wsOutput.name = outputSheetName

    wsOutput.Range("A1").Resize( _
        matchingRows + 1, _
        lastSourceColumn + 1).Value2 = outputData

    '------------------------------------------------------
    ' Copy source presentation
    '------------------------------------------------------
    wsSource.Range( _
        wsSource.Cells(1, 1), _
        wsSource.Cells( _
            1, lastSourceColumn)).Copy

    wsOutput.Range("B1").PasteSpecial _
        Paste:=xlPasteFormats

    wsSource.Range("A1").Copy

    wsOutput.Range("A1").PasteSpecial _
        Paste:=xlPasteFormats

    Application.CutCopyMode = False

    wsOutput.Columns(1).columnWidth = 18
    wsOutput.Columns(1).numberFormat = "@"

    For columnNumber = 1 To lastSourceColumn

        wsOutput.Columns( _
            columnNumber + 1).columnWidth = _
            wsSource.Columns( _
                columnNumber).columnWidth

        If lastSourceRow >= 2 Then

            wsOutput.Columns( _
                columnNumber + 1).numberFormat = _
                wsSource.Cells( _
                    2, columnNumber).numberFormat

        End If

    Next columnNumber

    With wsOutput.Range( _
        wsOutput.Cells(1, 1), _
        wsOutput.Cells( _
            matchingRows + 1, _
            lastSourceColumn + 1))

        .AutoFilter

    End With

    wsOutput.rows(1).Font.Bold = True
    wsOutput.rows(1).WrapText = True

    '------------------------------------------------------
    ' Update control sheet
    '------------------------------------------------------
    wsControl.Range("B5").Value2 = selectedState
    wsControl.Range("B9").Value2 = outputSheetName

    wsControl.Range("B38").Value2 = _
        Format$(selectedLocations.Count, "#,##0") & _
        " location(s) extracted; " & _
        Format$(matchingRows, "#,##0") & _
        " SAP row(s) written to " & _
        outputSheetName & "."

    wsOutput.Activate
    wsOutput.Range("A1").Select

    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = 1
    ActiveWindow.FreezePanes = True
    ActiveWindow.DisplayGridlines = True

    completedSuccessfully = True

SafeExit:

    On Error Resume Next

    If settingsChanged Then

        Application.Calculation = oldCalculation
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEnableEvents
        Application.DisplayAlerts = oldDisplayAlerts

    End If

    Application.StatusBar = False
    Application.CutCopyMode = False

    On Error GoTo 0

    If completedSuccessfully Then

        MsgBox _
            "The state SAP extract was created." & _
            vbCrLf & vbCrLf & _
            "State: " & selectedState & vbCrLf & _
            "Locations selected: " & _
            Format$(selectedLocations.Count, "#,##0") & _
            vbCrLf & _
            "Rows extracted: " & _
            Format$(matchingRows, "#,##0") & _
            vbCrLf & _
            "Sheet: " & outputSheetName, _
            vbInformation, _
            "State SAP Extract"

    ElseIf Len(errorMessage) > 0 Then

        MsgBox _
            "The state SAP extract could not be created." & _
            vbCrLf & vbCrLf & _
            errorMessage, _
            vbCritical, _
            "State SAP Extract"

    End If

    Exit Sub

ErrorHandler:

    errorMessage = Err.Description
    Resume SafeExit

End Sub


'==========================================================
' SELECT ALL / CLEAR ALL
'==========================================================
Public Sub Select_All_State_Locations()

    SEL_SetAllLocationSelections True

End Sub


Public Sub Clear_State_Location_Selection()

    SEL_SetAllLocationSelections False

End Sub


Private Sub SEL_SetAllLocationSelections( _
    ByVal selectedValue As Boolean)

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowNumber As Long
    Dim checkboxName As String

    Set ws = ThisWorkbook.Worksheets( _
        STATE_CONTROL_SHEET)

    lastRow = ws.Cells( _
        ws.rows.Count, _
        COL_LOCATION).End(xlUp).Row

    For rowNumber = FIRST_SELECTOR_ROW To lastRow

        If Len(SEL_CleanText( _
            ws.Cells( _
                rowNumber, _
                COL_LOCATION).Value2)) > 0 Then

            ws.Cells( _
                rowNumber, _
                COL_SELECTED).Value2 = selectedValue

            checkboxName = SEL_CleanText( _
                ws.Cells( _
                    rowNumber, _
                    COL_CHECKBOX_NAME).Value2)

            If Len(checkboxName) > 0 Then

                On Error Resume Next

                If selectedValue Then
                    ws.CheckBoxes(checkboxName).value = xlOn
                Else
                    ws.CheckBoxes(checkboxName).value = xlOff
                End If

                On Error GoTo 0

            End If

        End If

    Next rowNumber

    Update_State_Location_Selection_Status

End Sub


'==========================================================
' UPDATE CHECKBOX SELECTION STATUS
'==========================================================
Public Sub Update_State_Location_Selection_Status()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowNumber As Long
    Dim selectedCount As Long
    Dim totalCount As Long

    Set ws = ThisWorkbook.Worksheets( _
        STATE_CONTROL_SHEET)

    lastRow = ws.Cells( _
        ws.rows.Count, _
        COL_LOCATION).End(xlUp).Row

    For rowNumber = FIRST_SELECTOR_ROW To lastRow

        If Len(SEL_CleanText( _
            ws.Cells( _
                rowNumber, _
                COL_LOCATION).Value2)) > 0 Then

            totalCount = totalCount + 1

            If SEL_ToBoolean( _
                ws.Cells( _
                    rowNumber, _
                    COL_SELECTED).Value2) Then

                selectedCount = selectedCount + 1

            End If

        End If

    Next rowNumber

    ws.Range("B38").Value2 = _
        Format$(selectedCount, "#,##0") & _
        " of " & _
        Format$(totalCount, "#,##0") & _
        " SAP locations selected."

End Sub


'==========================================================
' BUTTON HELPERS
'==========================================================
Private Sub SEL_CreateSelectorButtons( _
    ByVal ws As Worksheet)

    SEL_CreateButton _
        ws, _
        "btnExtractSelectedLocations", _
        "Extract Selected Locations", _
        "Extract_Selected_State_Locations", _
        ws.Range("D37").Left, _
        ws.Range("D37").Top, _
        ws.Range("D37:G37").Width, _
        24, _
        RGB(0, 112, 192)

    SEL_CreateButton _
        ws, _
        "btnSelectAllStateLocations", _
        "Select All", _
        "Select_All_State_Locations", _
        ws.Range("D38").Left, _
        ws.Range("D38").Top, _
        ws.Range("D38:E38").Width, _
        22, _
        RGB(112, 173, 71)

    SEL_CreateButton _
        ws, _
        "btnClearStateLocations", _
        "Clear All", _
        "Clear_State_Location_Selection", _
        ws.Range("F38").Left, _
        ws.Range("F38").Top, _
        ws.Range("F38:G38").Width, _
        22, _
        RGB(127, 127, 127)
        
End Sub


Private Sub SEL_CreateButton( _
    ByVal ws As Worksheet, _
    ByVal shapeName As String, _
    ByVal captionText As String, _
    ByVal procedureName As String, _
    ByVal shapeLeft As Double, _
    ByVal shapeTop As Double, _
    ByVal shapeWidth As Double, _
    ByVal shapeHeight As Double, _
    ByVal fillColor As Long)

    Dim buttonShape As Shape

    On Error Resume Next
    ws.Shapes(shapeName).Delete
    On Error GoTo 0

    Set buttonShape = ws.Shapes.AddShape( _
        msoShapeRoundedRectangle, _
        shapeLeft, _
        shapeTop, _
        shapeWidth, _
        shapeHeight)

    With buttonShape

        .name = shapeName
        .OnAction = SEL_ActionName(procedureName)

        .TextFrame.Characters.text = captionText
        .TextFrame.Characters.Font.Bold = True
        .TextFrame.Characters.Font.Color = _
            RGB(255, 255, 255)

        .TextFrame.HorizontalAlignment = _
            xlHAlignCenter

        .TextFrame.VerticalAlignment = _
            xlVAlignCenter

        .Fill.ForeColor.RGB = fillColor
        .Line.ForeColor.RGB = RGB(31, 78, 121)
        .Placement = xlMoveAndSize

    End With

End Sub


Private Function SEL_ActionName( _
    ByVal procedureName As String) As String

    SEL_ActionName = _
        "'" & Replace( _
            ThisWorkbook.name, "'", "''") & _
        "'!" & procedureName

End Function


Private Sub SEL_DeleteSelectorCheckBoxes( _
    ByVal ws As Worksheet)

    Dim checkboxIndex As Long
    Dim checkboxName As String

    For checkboxIndex = ws.CheckBoxes.Count _
        To 1 Step -1

        checkboxName = _
            ws.CheckBoxes(checkboxIndex).name

        If Left$( _
            checkboxName, _
            Len(CHECKBOX_PREFIX)) = _
            CHECKBOX_PREFIX Then

            ws.CheckBoxes(checkboxIndex).Delete

        End If

    Next checkboxIndex

End Sub


'==========================================================
' GENERAL HELPERS
'==========================================================
Private Function SEL_LastMappingRow( _
    ByVal ws As Worksheet) As Long

    Dim rowNumber As Long
    Dim lastRow As Long

    lastRow = ws.Cells( _
        ws.rows.Count, "A").End(xlUp).Row

    For rowNumber = FIRST_MAPPING_ROW To lastRow

        If SEL_CanonicalText( _
            ws.Cells(rowNumber, "A").Value2) = _
            "SAPIMPORTSTATUS" Then

            SEL_LastMappingRow = rowNumber - 1
            Exit Function

        End If

    Next rowNumber

    SEL_LastMappingRow = _
        FALLBACK_LAST_MAPPING_ROW

End Function


Private Function SEL_FindHeaderColumn( _
    ByVal ws As Worksheet, _
    ByVal headerText As String) As Long

    Dim lastColumn As Long
    Dim columnNumber As Long
    Dim targetKey As String

    targetKey = SEL_CanonicalText(headerText)

    lastColumn = ws.Cells( _
        1, ws.Columns.Count).End(xlToLeft).Column

    For columnNumber = 1 To lastColumn

        If SEL_CanonicalText( _
            ws.Cells(1, columnNumber).Value2) = _
            targetKey Then

            SEL_FindHeaderColumn = columnNumber
            Exit Function

        End If

    Next columnNumber

End Function


Private Function SEL_LastUsedRow( _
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
        SEL_LastUsedRow = 1
    Else
        SEL_LastUsedRow = foundCell.Row
    End If

End Function


Private Function SEL_LastUsedColumn( _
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
        SEL_LastUsedColumn = 1
    Else
        SEL_LastUsedColumn = foundCell.Column
    End If

End Function


Private Function SEL_TrySheet( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Worksheet

    On Error Resume Next
    Set SEL_TrySheet = wb.Worksheets(sheetName)
    On Error GoTo 0

End Function


Private Function SEL_CleanText( _
    ByVal inputValue As Variant) As String

    Dim outputText As String

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    outputText = Trim$(CStr(inputValue))
    outputText = Replace( _
        outputText, ChrW(160), " ")

    Do While InStr(outputText, "  ") > 0

        outputText = Replace( _
            outputText, "  ", " ")

    Loop

    SEL_CleanText = outputText

End Function


Private Function SEL_CanonicalText( _
    ByVal inputValue As Variant) As String

    Dim sourceText As String
    Dim outputText As String
    Dim characterNumber As Long
    Dim currentCharacter As String

    sourceText = UCase$( _
        SEL_CleanText(inputValue))

    For characterNumber = 1 To Len(sourceText)

        currentCharacter = Mid$( _
            sourceText, characterNumber, 1)

        If currentCharacter Like "[A-Z0-9]" Then

            outputText = _
                outputText & currentCharacter

        End If

    Next characterNumber

    SEL_CanonicalText = outputText

End Function


Private Function SEL_ToBoolean( _
    ByVal inputValue As Variant) As Boolean

    If IsError(inputValue) Or _
       IsEmpty(inputValue) Or _
       IsNull(inputValue) Then

        Exit Function

    End If

    If VarType(inputValue) = vbBoolean Then

        SEL_ToBoolean = CBool(inputValue)
        Exit Function

    End If

    Select Case UCase$(Trim$(CStr(inputValue)))

        Case "TRUE", "YES", "Y", "1", "ON"
            SEL_ToBoolean = True

    End Select

End Function


Private Function SEL_SafeSheetName( _
    ByVal proposedName As String) As String

    Dim invalidCharacter As Variant

    For Each invalidCharacter In _
        Array("\", "/", "?", "*", "[", "]", ":")

        proposedName = Replace( _
            proposedName, _
            CStr(invalidCharacter), _
            "-")

    Next invalidCharacter

    proposedName = Trim$(proposedName)

    If Len(proposedName) > 31 Then
        proposedName = Left$(proposedName, 31)
    End If

    SEL_SafeSheetName = proposedName

End Function


Private Sub SEL_SortTextArray( _
    ByRef values() As String)

    Dim firstIndex As Long
    Dim secondIndex As Long
    Dim temporaryValue As String

    For firstIndex = LBound(values) _
        To UBound(values) - 1

        For secondIndex = firstIndex + 1 _
            To UBound(values)

            If StrComp( _
                values(firstIndex), _
                values(secondIndex), _
                vbTextCompare) > 0 Then

                temporaryValue = _
                    values(firstIndex)

                values(firstIndex) = _
                    values(secondIndex)

                values(secondIndex) = _
                    temporaryValue

            End If

        Next secondIndex

    Next firstIndex

End Sub

