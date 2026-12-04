Attribute VB_Name = "modLocalSourceImportReset"
    Option Explicit

Private Const LOCAL_MISSING As String = "Missing Records"
Private Const LOCAL_TAKEN As String = "Action Taken Records"
Private Const LOCAL_PENDING As String = "Action Pending Records"
Private Const LOCAL_SUMMARY As String = "Sum_GSTR2B_Imported"
Private Const LOCAL_SAP As String = "GSTR2_Credit_Debit_Note"

'Run this separately before beginning a new return period.
Public Sub Reset_Reconciliation_For_New_Run()

    Dim wsControl As Worksheet
    Dim wsRecon As Worksheet
    Dim lastRow As Long
    Dim oldCalc As XlCalculation
    Dim oldScreen As Boolean
    Dim oldEvents As Boolean
    Dim answer As VbMsgBoxResult

    Set wsControl = ThisWorkbook.Worksheets("Control")
    Set wsRecon = ThisWorkbook.Worksheets("Reconciliation")

    answer = MsgBox( _
        "This will clear the prior reconciliation output, Dashboard source totals, " & _
        "run summary and all locally imported source-sheet data." & vbCrLf & vbCrLf & _
        "Continue?", _
        vbQuestion + vbYesNo, _
        "Reset Reconciliation")

    If answer <> vbYes Then Exit Sub

    oldCalc = Application.Calculation
    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents

    On Error GoTo ResetError

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Resetting reconciliation workbook..."

    If LSR_ControlBoolean("I43", True) Then
        lastRow = LSR_LastUsedRow(wsRecon)

        If lastRow >= 2 Then
            With wsRecon.Range("A2:BI" & lastRow)
                .ClearContents
                .FormatConditions.Delete
                .Interior.Pattern = xlNone
                .Font.Color = RGB(0, 0, 0)
                .Font.Bold = False
            End With
        End If
    End If

    'Clear prior imported summary values and previous run statistics.
    wsControl.Range("I33:K34").ClearContents
    wsControl.Range("I37:I39").ClearContents
    wsControl.Range("E20:E29").ClearContents

    LSR_ResetLocalSheet LOCAL_MISSING, _
        "Run TCSION_Correct_Reconciliation to import the next Missing Records sheet."

    LSR_ResetLocalSheet LOCAL_TAKEN, _
        "Run TCSION_Correct_Reconciliation to import the next Action Taken Records sheet."

    LSR_ResetLocalSheet LOCAL_PENDING, _
        "Run TCSION_Correct_Reconciliation to import the next Action Pending Records sheet."

    LSR_ResetLocalSheet LOCAL_SUMMARY, _
        "Run TCSION_Correct_Reconciliation to import the next Sum_GSTR2B source sheet."

    LSR_ResetLocalSheet LOCAL_SAP, _
        "Run SAP_Validate_CN_DN_Register only when BOA CN/DN classification validation is required."

    Refresh_Dashboard_After_Run

    Application.Calculation = oldCalc
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    Application.StatusBar = False

    MsgBox "The workbook is ready for a new reconciliation run.", _
           vbInformation, "Reset Complete"
    Exit Sub

ResetError:
    Application.Calculation = oldCalc
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    Application.StatusBar = False

    MsgBox "Reset could not be completed:" & vbCrLf & Err.Description, _
           vbCritical, "Reset Reconciliation"
End Sub

'Call this from TCSION_Correct_Reconciliation immediately after ValidateLayout.
Public Sub TCSION_Import_Local_Source_Sheets(ByVal sourceBook As Workbook)

    Dim sourceSummary As Worksheet
    Dim retainedSummary As Worksheet
    Dim retainSheets As Boolean
    Dim replaceSheets As Boolean

    retainSheets = LSR_ControlBoolean("I42", True)
    replaceSheets = LSR_ControlBoolean("I44", True)

    Set sourceSummary = LSR_FindSheetByPrefix(sourceBook, "Sum_GSTR2B")

    If sourceSummary Is Nothing Then
        Err.Raise vbObjectError + 8201, _
                  "TCSION_Import_Local_Source_Sheets", _
                  "No worksheet beginning with 'Sum_GSTR2B' was found in the selected TCS iON export."
    End If

    If retainSheets Then
        Application.StatusBar = "Copying TCS iON source sheets into the reconciliation workbook..."

        LSR_CopySheet sourceBook.Worksheets("Missing Records"), _
                      LOCAL_MISSING, replaceSheets

        LSR_CopySheet sourceBook.Worksheets("Action Taken Records"), _
                      LOCAL_TAKEN, replaceSheets

        LSR_CopySheet sourceBook.Worksheets("Action Pending Records"), _
                      LOCAL_PENDING, replaceSheets

        LSR_CopySheet sourceSummary, LOCAL_SUMMARY, replaceSheets
        Set retainedSummary = ThisWorkbook.Worksheets(LOCAL_SUMMARY)
    Else
        Set retainedSummary = sourceSummary
    End If

    LSR_UpdateControlSummary retainedSummary, sourceBook.name, sourceSummary.name
End Sub

'Call this from SAP_Validate_CN_DN_Register after SAP_FindRegisterSheet succeeds.
Public Sub SAP_Import_Local_Register( _
    ByVal sourceBook As Workbook, _
    ByVal sourceSheet As Worksheet)

    If Not LSR_ControlBoolean("I42", True) Then Exit Sub

    Application.StatusBar = "Copying SAP credit/debit note register into this workbook..."

    LSR_CopySheet sourceSheet, LOCAL_SAP, _
                  LSR_ControlBoolean("I44", True)
End Sub

'Call after the main TCS iON macro and after the optional SAP BOA macro finish writing.
Public Sub Refresh_Dashboard_After_Run()

    On Error Resume Next
    ThisWorkbook.Worksheets("Control").Calculate
    ThisWorkbook.Worksheets("Reconciliation").Calculate
    ThisWorkbook.Worksheets("Dashboard").Calculate
    Application.CalculateFull
    On Error GoTo 0
End Sub

Private Sub LSR_CopySheet( _
    ByVal sourceSheet As Worksheet, _
    ByVal targetName As String, _
    ByVal replaceExisting As Boolean)

    Dim existingSheet As Worksheet
    Dim copiedSheet As Worksheet
    Dim oldAlerts As Boolean

    Set existingSheet = LSR_TrySheet(ThisWorkbook, targetName)

    If Not existingSheet Is Nothing Then
        If Not replaceExisting Then
            Err.Raise vbObjectError + 8202, _
                      "LSR_CopySheet", _
                      "Local source sheet '" & targetName & _
                      "' already exists. Run Reset_Reconciliation_For_New_Run " & _
                      "or set Control!I44 to TRUE."
        End If

        oldAlerts = Application.DisplayAlerts
        Application.DisplayAlerts = False
        ThisWorkbook.Worksheets("Control").Activate
        existingSheet.Delete
        Application.DisplayAlerts = oldAlerts
    End If

    sourceSheet.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    Set copiedSheet = ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    copiedSheet.name = targetName
End Sub

Private Sub LSR_UpdateControlSummary( _
    ByVal wsSummary As Worksheet, _
    ByVal sourceWorkbookName As String, _
    ByVal originalSummaryName As String)

    Dim wsControl As Worksheet
    Dim totalRow As Long
    Dim purchaseGroupCell As Range
    Dim gstrGroupCell As Range
    Dim purchaseFirstCol As Long
    Dim purchaseLastCol As Long
    Dim gstrFirstCol As Long
    Dim gstrLastCol As Long
    Dim lastCol As Long
    Dim purchaseIGST As Long
    Dim purchaseCGST As Long
    Dim purchaseSGST As Long
    Dim gstrIGST As Long
    Dim gstrCGST As Long
    Dim gstrSGST As Long

    Set wsControl = ThisWorkbook.Worksheets("Control")

    Set purchaseGroupCell = LSR_FindNormalizedCell( _
        wsSummary, "Purchase Register", 1, 15, 1, LSR_LastUsedColumn(wsSummary))

    Set gstrGroupCell = LSR_FindNormalizedCell( _
        wsSummary, "GSTR2B", 1, 15, 1, LSR_LastUsedColumn(wsSummary))

    If purchaseGroupCell Is Nothing Or gstrGroupCell Is Nothing Then
        Err.Raise vbObjectError + 8203, _
                  "LSR_UpdateControlSummary", _
                  "Purchase Register and GSTR2B grouped headers were not found in '" & _
                  wsSummary.name & "'."
    End If

    totalRow = LSR_FindTotalTransactionsRow(wsSummary)

    If totalRow = 0 Then
        Err.Raise vbObjectError + 8204, _
                  "LSR_UpdateControlSummary", _
                  "The Total Transactions row was not found in '" & wsSummary.name & "'."
    End If

    lastCol = LSR_LastUsedColumn(wsSummary)

    If purchaseGroupCell.Column < gstrGroupCell.Column Then
        purchaseFirstCol = purchaseGroupCell.Column
        purchaseLastCol = gstrGroupCell.Column - 1
        gstrFirstCol = gstrGroupCell.Column
        gstrLastCol = lastCol
    Else
        gstrFirstCol = gstrGroupCell.Column
        gstrLastCol = purchaseGroupCell.Column - 1
        purchaseFirstCol = purchaseGroupCell.Column
        purchaseLastCol = lastCol
    End If

    purchaseIGST = LSR_FindHeaderColumnInBlock( _
        wsSummary, "IGST Amount Paid", purchaseGroupCell.Row, _
        purchaseGroupCell.Row + 3, purchaseFirstCol, purchaseLastCol)

    purchaseCGST = LSR_FindHeaderColumnInBlock( _
        wsSummary, "CGST Amount Paid", purchaseGroupCell.Row, _
        purchaseGroupCell.Row + 3, purchaseFirstCol, purchaseLastCol)

    purchaseSGST = LSR_FindHeaderColumnInBlock( _
        wsSummary, "SGST Amount Paid", purchaseGroupCell.Row, _
        purchaseGroupCell.Row + 3, purchaseFirstCol, purchaseLastCol)

    gstrIGST = LSR_FindHeaderColumnInBlock( _
        wsSummary, "IGST Amount Paid", gstrGroupCell.Row, _
        gstrGroupCell.Row + 3, gstrFirstCol, gstrLastCol)

    gstrCGST = LSR_FindHeaderColumnInBlock( _
        wsSummary, "CGST Amount Paid", gstrGroupCell.Row, _
        gstrGroupCell.Row + 3, gstrFirstCol, gstrLastCol)

    gstrSGST = LSR_FindHeaderColumnInBlock( _
        wsSummary, "SGST Amount Paid", gstrGroupCell.Row, _
        gstrGroupCell.Row + 3, gstrFirstCol, gstrLastCol)

    If purchaseIGST = 0 Or purchaseCGST = 0 Or purchaseSGST = 0 Or _
       gstrIGST = 0 Or gstrCGST = 0 Or gstrSGST = 0 Then

        Err.Raise vbObjectError + 8205, _
                  "LSR_UpdateControlSummary", _
                  "One or more IGST/CGST/SGST Amount Paid columns were not found under the grouped headers."
    End If

    'GSTR2B opening totals: Control I33:K33
    wsControl.Range("I33").Value2 = _
        LSR_ToNumber(wsSummary.Cells(totalRow, gstrIGST).Value2)

    wsControl.Range("J33").Value2 = _
        LSR_ToNumber(wsSummary.Cells(totalRow, gstrCGST).Value2)

    wsControl.Range("K33").Value2 = _
        LSR_ToNumber(wsSummary.Cells(totalRow, gstrSGST).Value2)

    'Purchase Register / Books opening totals: Control I34:K34
    wsControl.Range("I34").Value2 = _
        LSR_ToNumber(wsSummary.Cells(totalRow, purchaseIGST).Value2)

    wsControl.Range("J34").Value2 = _
        LSR_ToNumber(wsSummary.Cells(totalRow, purchaseCGST).Value2)

    wsControl.Range("K34").Value2 = _
        LSR_ToNumber(wsSummary.Cells(totalRow, purchaseSGST).Value2)

    wsControl.Range("I37").Value2 = sourceWorkbookName
    wsControl.Range("I38").Value2 = originalSummaryName
    wsControl.Range("I39").value = Now
    wsControl.Range("I39").numberFormat = "dd-mmm-yyyy hh:mm"

    Refresh_Dashboard_After_Run
End Sub

Private Function LSR_FindSheetByPrefix( _
    ByVal workbookObject As Workbook, _
    ByVal namePrefix As String) As Worksheet

    Dim ws As Worksheet

    For Each ws In workbookObject.Worksheets
        If UCase$(Left$(ws.name, Len(namePrefix))) = UCase$(namePrefix) Then
            Set LSR_FindSheetByPrefix = ws
            Exit Function
        End If
    Next ws
End Function

Private Function LSR_TrySheet( _
    ByVal workbookObject As Workbook, _
    ByVal sheetName As String) As Worksheet

    On Error Resume Next
    Set LSR_TrySheet = workbookObject.Worksheets(sheetName)
    On Error GoTo 0
End Function

Private Function LSR_FindNormalizedCell( _
    ByVal ws As Worksheet, _
    ByVal targetText As String, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal firstColumn As Long, _
    ByVal lastColumn As Long) As Range

    Dim r As Long
    Dim c As Long
    Dim targetKey As String

    targetKey = LSR_CanonicalText(targetText)

    For r = firstRow To lastRow
        For c = firstColumn To lastColumn
            If LSR_CanonicalText(ws.Cells(r, c).Value2) = targetKey Then
                Set LSR_FindNormalizedCell = ws.Cells(r, c)
                Exit Function
            End If
        Next c
    Next r
End Function

Private Function LSR_FindHeaderColumnInBlock( _
    ByVal ws As Worksheet, _
    ByVal headerText As String, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal firstColumn As Long, _
    ByVal lastColumn As Long) As Long

    Dim foundHeader As Range

    Set foundHeader = LSR_FindNormalizedCell( _
        ws, headerText, firstRow, lastRow, firstColumn, lastColumn)

    If Not foundHeader Is Nothing Then
        LSR_FindHeaderColumnInBlock = foundHeader.Column
    End If
End Function

Private Function LSR_FindTotalTransactionsRow(ByVal ws As Worksheet) As Long

    Dim lastRow As Long
    Dim searchLastColumn As Long
    Dim r As Long
    Dim c As Long
    Dim cellKey As String

    lastRow = LSR_LastUsedRow(ws)
    searchLastColumn = LSR_LastUsedColumn(ws)
    If searchLastColumn > 8 Then searchLastColumn = 8

    For r = 1 To lastRow
        For c = 1 To searchLastColumn
            cellKey = LSR_CanonicalText(ws.Cells(r, c).Value2)

            If cellKey = "TOTALTRANSACTIONS" Or _
               cellKey = "TOTALTRANSACTION" Then

                LSR_FindTotalTransactionsRow = r
                Exit Function
            End If
        Next c
    Next r
End Function

Private Sub LSR_ResetLocalSheet( _
    ByVal sheetName As String, _
    ByVal instructionText As String)

    Dim ws As Worksheet

    Set ws = LSR_TrySheet(ThisWorkbook, sheetName)

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.name = sheetName
    Else
        ws.Cells.Clear
    End If

    ws.Range("A1").value = "LOCAL SOURCE SHEET"
    ws.Range("A2").value = "Status"
    ws.Range("B2").value = "Awaiting import"
    ws.Range("A3").value = "Instruction"
    ws.Range("B3").value = instructionText

    With ws.Range("A1:C1")
        .Interior.Color = RGB(29, 35, 48)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With

    ws.Columns("A:A").columnWidth = 22
    ws.Columns("B:B").columnWidth = 75
    ws.Range("A1:C3").WrapText = True
End Sub

Private Function LSR_ControlBoolean( _
    ByVal cellAddress As String, _
    ByVal defaultValue As Boolean) As Boolean

    Dim inputValue As Variant
    Dim inputText As String

    inputValue = ThisWorkbook.Worksheets("Control").Range(cellAddress).Value2

    If IsError(inputValue) Or IsEmpty(inputValue) Then
        LSR_ControlBoolean = defaultValue
        Exit Function
    End If

    If VarType(inputValue) = vbBoolean Then
        LSR_ControlBoolean = CBool(inputValue)
        Exit Function
    End If

    inputText = UCase$(Trim$(CStr(inputValue)))

    Select Case inputText
        Case "TRUE", "YES", "Y", "1"
            LSR_ControlBoolean = True
        Case "FALSE", "NO", "N", "0"
            LSR_ControlBoolean = False
        Case Else
            LSR_ControlBoolean = defaultValue
    End Select
End Function

Private Function LSR_CanonicalText(ByVal inputValue As Variant) As String

    Dim sourceText As String
    Dim outputText As String
    Dim i As Long
    Dim currentCharacter As String

    If IsError(inputValue) Or IsEmpty(inputValue) Or IsNull(inputValue) Then Exit Function

    sourceText = UCase$(Trim$(CStr(inputValue)))

    For i = 1 To Len(sourceText)
        currentCharacter = Mid$(sourceText, i, 1)
        If currentCharacter Like "[A-Z0-9]" Then
            outputText = outputText & currentCharacter
        End If
    Next i

    LSR_CanonicalText = outputText
End Function

Private Function LSR_ToNumber(ByVal inputValue As Variant) As Double

    Dim numberText As String
    Dim negativeValue As Boolean

    If IsError(inputValue) Or IsEmpty(inputValue) Or IsNull(inputValue) Then Exit Function

    If IsNumeric(inputValue) Then
        LSR_ToNumber = CDbl(inputValue)
        Exit Function
    End If

    numberText = Trim$(CStr(inputValue))
    If Len(numberText) = 0 Or numberText = "-" Then Exit Function

    negativeValue = Left$(numberText, 1) = "(" And Right$(numberText, 1) = ")"

    numberText = Replace(numberText, ",", "")
    numberText = Replace(numberText, ChrW(8377), "")
    numberText = Replace(numberText, "INR", "", 1, -1, vbTextCompare)
    numberText = Replace(numberText, "(", "")
    numberText = Replace(numberText, ")", "")
    numberText = Trim$(numberText)

    If IsNumeric(numberText) Then
        LSR_ToNumber = CDbl(numberText)
        If negativeValue Then LSR_ToNumber = -Abs(LSR_ToNumber)
    End If
End Function

Private Function LSR_LastUsedRow(ByVal ws As Worksheet) As Long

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
        LSR_LastUsedRow = 1
    Else
        LSR_LastUsedRow = lastCell.Row
    End If
End Function

Private Function LSR_LastUsedColumn(ByVal ws As Worksheet) As Long

    Dim lastCell As Range

    Set lastCell = ws.Cells.Find( _
        What:="*", _
        After:=ws.Cells(1, 1), _
        LookIn:=xlFormulas, _
        LookAt:=xlPart, _
        SearchOrder:=xlByColumns, _
        SearchDirection:=xlPrevious, _
        MatchCase:=False)

    If lastCell Is Nothing Then
        LSR_LastUsedColumn = 1
    Else
        LSR_LastUsedColumn = lastCell.Column
    End If
End Function
