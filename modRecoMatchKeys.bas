Attribute VB_Name = "modRecoMatchKeys"
Option Explicit

'===========================================================
' modRecoMatchKeys  -  shared match-key helpers
'
' Import this module FIRST. The patched modules call it:
'   modTCSIONReconciliation_SAP_Fuzzy_v2  (Audit Vendor, vendor->GSTIN)
'   modBankVendorStatus
'   modGSTINZeroNetMatch                  (keyed matching passes)
'
' What it provides
'   MK_VendorCanon / MK_VendorSimilarity / MK_VendorsAgree
'       Vendor-name key that ignores case, punctuation, "&"/AND,
'       Pvt/Private/Ltd/Limited, "M/S", singular/plural, ENGG.,
'       "(P)", and tolerates small spelling mistakes.
'   MK_DocKey
'       Relaxed document-number key: removes financial-year
'       segments (25-26, 2025-26) and leading zeros.
'           ACC/26-27/00189 = ACC/26-27/189 = ACC189
'           INV-0001        = INV/1         = INV1
'   MK_PAN / MK_SamePAN / MK_IsValidGSTIN
'   MK_BuildVendorMaster / MK_ResolveGSTIN
'       Vendor name -> GSTIN, learnt from rows that carry both.
'       Used when one side has the vendor name but no GSTIN.
'   MK_AuditVendor
'       Value for column AS (Audit Vendor). Shows ONE name when
'       the two names are the same vendor.
'   MK_FixAuditVendorColumn  (macro)
'       Cleans the "SAP: ... | GSTR-2B: ..." text already in AS.
'===========================================================

Private Const FUZZY_GSTIN_SIM As Double = 0.92
Private Const AUDIT_VENDOR_SIM As Double = 0.85

Private gTokenCache As Object
Private gResolveCache As Object
Private gRxMS As Object


'===========================================================
' BASIC TEXT HELPERS
'===========================================================
Public Function MK_Text(ByVal v As Variant) As String

    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function

    MK_Text = Trim$(CStr(v))

End Function


Public Function MK_AlphaNum(ByVal v As Variant) As String

    Dim s As String
    Dim i As Long
    Dim c As Long
    Dim buf As String

    s = UCase$(MK_Text(v))

    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Then
            buf = buf & Mid$(s, i, 1)
        End If
    Next i

    MK_AlphaNum = buf

End Function


Private Function MK_IsDigit(ByVal ch As String) As Boolean

    If Len(ch) = 0 Then Exit Function
    MK_IsDigit = (AscW(ch) >= 48 And AscW(ch) <= 57)

End Function


'===========================================================
' GSTIN / PAN
'===========================================================
Public Function MK_IsValidGSTIN(ByVal v As Variant) As Boolean

    Dim g As String

    g = MK_AlphaNum(v)
    If Len(g) <> 15 Then Exit Function

    MK_IsValidGSTIN = (g Like _
        "##[A-Z][A-Z][A-Z][A-Z][A-Z]####[A-Z][A-Z0-9]Z[A-Z0-9]")

End Function


Public Function MK_PAN(ByVal v As Variant) As String

    Dim g As String

    g = MK_AlphaNum(v)
    If Len(g) = 15 Then MK_PAN = Mid$(g, 3, 10)

End Function


Public Function MK_SamePAN(ByVal a As Variant, ByVal b As Variant) As Boolean

    Dim pa As String
    Dim pb As String

    pa = MK_PAN(a)
    pb = MK_PAN(b)

    MK_SamePAN = (Len(pa) > 0 And pa = pb)

End Function


'===========================================================
' VENDOR NAME KEY
'===========================================================
Private Function MK_IsNoiseWord(ByVal w As String) As Boolean

    Select Case w
        Case "PRIVATE", "PVT", "LIMITED", "LTD", "LLP", "INDIA", _
             "CO", "COMPANY", "THE", "AND", "OPC", "LT", "PL"
            MK_IsNoiseWord = True
    End Select

End Function


Private Function MK_NormaliseWord(ByVal w As String) As String

    'Plural -> singular first.
    If Len(w) > 5 And Right$(w, 3) = "IES" Then
        w = Left$(w, Len(w) - 3) & "Y"
    ElseIf Len(w) > 3 And Right$(w, 1) = "S" And _
           Right$(w, 2) <> "SS" Then
        w = Left$(w, Len(w) - 1)
    End If

    Select Case w
        Case "CORPORATION"
            w = "CORP"
        Case "ENGG", "ENGR", "ENGRG"
            w = "ENGINEERING"
    End Select

    MK_NormaliseWord = w

End Function


'Space-separated canonical tokens.
Public Function MK_VendorTokenString(ByVal vendorName As Variant) As String

    Dim raw As String
    Dim s As String
    Dim clean As String
    Dim i As Long
    Dim c As Long
    Dim ch As String
    Dim parts() As String
    Dim n As Long
    Dim w As String
    Dim result As String

    raw = MK_Text(vendorName)
    If Len(raw) = 0 Then Exit Function

    If gTokenCache Is Nothing Then
        Set gTokenCache = CreateObject("Scripting.Dictionary")
    End If

    If gTokenCache.Exists(raw) Then
        MK_VendorTokenString = CStr(gTokenCache(raw))
        Exit Function
    End If

    If gRxMS Is Nothing Then
        Set gRxMS = CreateObject("VBScript.RegExp")
        gRxMS.Global = False
        gRxMS.IgnoreCase = True
        gRxMS.Pattern = "^\s*M\s*/\s*S[\.\s]"
    End If

    s = UCase$(raw)
    s = gRxMS.Replace(s, " ")
    s = Replace(s, "&", " AND ")
    s = Replace(s, "(P)", " PRIVATE ")

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        c = AscW(ch)
        If (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Then
            clean = clean & ch
        Else
            clean = clean & " "
        End If
    Next i

    parts = Split(Trim$(clean), " ")

    For n = LBound(parts) To UBound(parts)

        w = parts(n)

        If Len(w) > 0 Then
            If Not MK_IsNoiseWord(w) Then
                If Len(result) > 0 Then result = result & " "
                result = result & MK_NormaliseWord(w)
            End If
        End If

    Next n

    gTokenCache(raw) = result
    MK_VendorTokenString = result

End Function


Public Function MK_VendorCanon(ByVal vendorName As Variant) As String

    MK_VendorCanon = Replace(MK_VendorTokenString(vendorName), " ", "")

End Function


Private Function MK_Lev(ByVal a As String, ByVal b As String) As Long

    Dim la As Long
    Dim lb As Long
    Dim i As Long
    Dim j As Long
    Dim cost As Long
    Dim m As Long
    Dim t As Long
    Dim prev() As Long
    Dim cur() As Long

    la = Len(a)
    lb = Len(b)

    If la = 0 Then MK_Lev = lb: Exit Function
    If lb = 0 Then MK_Lev = la: Exit Function

    ReDim prev(0 To lb)
    ReDim cur(0 To lb)

    For j = 0 To lb
        prev(j) = j
    Next j

    For i = 1 To la

        cur(0) = i

        For j = 1 To lb

            If Mid$(a, i, 1) = Mid$(b, j, 1) Then
                cost = 0
            Else
                cost = 1
            End If

            m = prev(j) + 1
            t = cur(j - 1) + 1
            If t < m Then m = t
            t = prev(j - 1) + cost
            If t < m Then m = t

            cur(j) = m

        Next j

        For j = 0 To lb
            prev(j) = cur(j)
        Next j

    Next i

    MK_Lev = prev(lb)

End Function


Private Function MK_TokenSubset( _
    ByVal ta As String, _
    ByVal tb As String) As Boolean

    Dim a() As String
    Dim b() As String
    Dim small() As String
    Dim big() As String
    Dim i As Long
    Dim j As Long
    Dim hits As Long
    Dim found As Boolean

    If Len(ta) = 0 Or Len(tb) = 0 Then Exit Function

    a = Split(ta, " ")
    b = Split(tb, " ")

    If UBound(a) <= UBound(b) Then
        small = a
        big = b
    Else
        small = b
        big = a
    End If

    'A one-word name is never treated as a subset of another.
    If UBound(small) < 1 Then Exit Function

    For i = LBound(small) To UBound(small)

        found = False

        For j = LBound(big) To UBound(big)
            If small(i) = big(j) Then
                found = True
                Exit For
            End If
        Next j

        If found Then hits = hits + 1

    Next i

    MK_TokenSubset = (hits = UBound(small) + 1)

End Function


'0 = unrelated ... 1 = same vendor.
Public Function MK_VendorSimilarity( _
    ByVal nameA As Variant, _
    ByVal nameB As Variant) As Double

    Dim ta As String
    Dim tb As String
    Dim ca As String
    Dim cb As String
    Dim longest As Long
    Dim r As Double

    ta = MK_VendorTokenString(nameA)
    tb = MK_VendorTokenString(nameB)

    ca = Replace(ta, " ", "")
    cb = Replace(tb, " ", "")

    If Len(ca) = 0 Or Len(cb) = 0 Then Exit Function

    If ca = cb Then
        MK_VendorSimilarity = 1#
        Exit Function
    End If

    If Len(ca) > 80 Then ca = Left$(ca, 80)
    If Len(cb) > 80 Then cb = Left$(cb, 80)

    longest = Len(ca)
    If Len(cb) > longest Then longest = Len(cb)

    r = 1# - CDbl(MK_Lev(ca, cb)) / CDbl(longest)

    'Same words plus a branch / place suffix.
    If MK_TokenSubset(ta, tb) Then
        If r < 0.9 Then r = 0.9
    End If

    MK_VendorSimilarity = r

End Function


'True only when both names exist and look like the same vendor.
Public Function MK_VendorsAgree( _
    ByVal nameA As Variant, _
    ByVal nameB As Variant, _
    ByVal minSimilarity As Double) As Boolean

    MK_VendorsAgree = (MK_VendorSimilarity(nameA, nameB) >= minSimilarity)

End Function


'True when at least one name exists and the names do NOT agree.
Public Function MK_VendorNamesDiffer( _
    ByVal nameA As Variant, _
    ByVal nameB As Variant) As Boolean

    If Len(MK_VendorCanon(nameA)) = 0 And _
       Len(MK_VendorCanon(nameB)) = 0 Then Exit Function

    MK_VendorNamesDiffer = Not MK_VendorsAgree( _
        nameA, nameB, AUDIT_VENDOR_SIM)

End Function


'===========================================================
' DOCUMENT NUMBER KEY
'===========================================================
Private Function MK_YearLenOK( _
    ByVal s As String, _
    ByVal pos As Long, _
    ByVal runLen As Long) As Boolean

    If runLen = 2 Then
        MK_YearLenOK = True
    ElseIf runLen = 4 Then
        MK_YearLenOK = (Mid$(s, pos, 2) = "20")
    End If

End Function


'Removes consecutive-year segments such as 25-26, 2025-26, 25/2026.
Private Function MK_StripFY(ByVal s As String) As String

    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim m As Long
    Dim l1 As Long
    Dim l2 As Long
    Dim y1 As Long
    Dim y2 As Long
    Dim atStart As Boolean
    Dim skipped As Boolean
    Dim out As String

    n = Len(s)
    i = 1

    Do While i <= n

        skipped = False

        If MK_IsDigit(Mid$(s, i, 1)) Then

            If i = 1 Then
                atStart = True
            Else
                atStart = Not MK_IsDigit(Mid$(s, i - 1, 1))
            End If

            If atStart Then

                j = i
                Do While j <= n
                    If Not MK_IsDigit(Mid$(s, j, 1)) Then Exit Do
                    j = j + 1
                Loop
                l1 = j - i

                k = j
                Do While k <= n
                    If Mid$(s, k, 1) <> " " Then Exit Do
                    k = k + 1
                Loop

                If k <= n Then
                    If Mid$(s, k, 1) = "-" Or Mid$(s, k, 1) = "/" Then

                        k = k + 1
                        Do While k <= n
                            If Mid$(s, k, 1) <> " " Then Exit Do
                            k = k + 1
                        Loop

                        m = k
                        Do While m <= n
                            If Not MK_IsDigit(Mid$(s, m, 1)) Then Exit Do
                            m = m + 1
                        Loop
                        l2 = m - k

                        If MK_YearLenOK(s, i, l1) And _
                           MK_YearLenOK(s, k, l2) Then

                            y1 = CLng(Right$(Mid$(s, i, l1), 2))
                            y2 = CLng(Right$(Mid$(s, k, l2), 2))

                            If ((y1 + 1) Mod 100) = y2 Then
                                i = m
                                skipped = True
                            End If

                        End If

                    End If
                End If

            End If

        End If

        If Not skipped Then
            out = out & Mid$(s, i, 1)
            i = i + 1
        End If

    Loop

    MK_StripFY = out

End Function


'Drops leading zeros of every digit run (A000014 -> A14).
'An all-zero run keeps one zero.
Private Function MK_TrimZeroRuns(ByVal s As String) As String

    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim c As String
    Dim out As String
    Dim atStart As Boolean
    Dim followedByDigit As Boolean

    n = Len(s)
    i = 1

    Do While i <= n

        c = Mid$(s, i, 1)
        atStart = False

        If c = "0" Then
            If i = 1 Then
                atStart = True
            Else
                atStart = Not MK_IsDigit(Mid$(s, i - 1, 1))
            End If
        End If

        If atStart Then

            j = i
            Do While j <= n
                If Mid$(s, j, 1) <> "0" Then Exit Do
                j = j + 1
            Loop

            If j <= n Then
                followedByDigit = MK_IsDigit(Mid$(s, j, 1))
            Else
                followedByDigit = False
            End If

            If Not followedByDigit Then out = out & "0"
            i = j

        Else

            out = out & c
            i = i + 1

        End If

    Loop

    MK_TrimZeroRuns = out

End Function


Public Function MK_DocKey(ByVal docNo As Variant) As String

    Dim raw As String
    Dim a As String
    Dim t As String

    raw = MK_Text(docNo)
    If Len(raw) = 0 Then Exit Function

    a = MK_AlphaNum(MK_StripFY(UCase$(raw)))
    If Len(a) = 0 Then a = MK_AlphaNum(raw)

    t = MK_TrimZeroRuns(a)
    If Len(t) = 0 Then t = a

    MK_DocKey = t

End Function


'===========================================================
' VENDOR NAME -> GSTIN MASTER
'===========================================================
'Reads Supplier GSTIN - BOA / GSTN (H:I) and Vendor - BOA / GSTN
'(J:K) from the Reconciliation sheet. A vendor key that maps to
'more than one GSTIN is stored as #AMBIGUOUS and never inferred.
Public Function MK_BuildVendorMaster(ByVal ws As Worksheet) As Object

    Dim master As Object
    Dim lastRow As Long
    Dim data As Variant
    Dim r As Long
    Dim k As Long
    Dim g As String
    Dim canon As String

    Set master = CreateObject("Scripting.Dictionary")
    master.CompareMode = vbTextCompare

    Set gResolveCache = CreateObject("Scripting.Dictionary")

    lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).Row

    If lastRow >= 2 Then

        data = ws.Range(ws.Cells(2, 8), ws.Cells(lastRow, 11)).Value2

        If IsArray(data) Then

            For r = 1 To UBound(data, 1)

                For k = 0 To 1

                    g = MK_AlphaNum(data(r, 1 + k))
                    canon = MK_VendorCanon(data(r, 3 + k))

                    If Len(canon) > 0 And MK_IsValidGSTIN(g) Then

                        If Not master.Exists(canon) Then
                            master.Add canon, g
                        ElseIf CStr(master(canon)) <> g Then
                            master(canon) = "#AMBIGUOUS"
                        End If

                    End If

                Next k

            Next r

        End If

    End If

    Set MK_BuildVendorMaster = master

End Function


Public Sub MK_ResetResolveCache()
    Set gResolveCache = Nothing
End Sub


'Returns "" when the vendor is unknown or maps to several GSTINs.
Public Function MK_ResolveGSTIN( _
    ByVal master As Object, _
    ByVal vendorName As Variant) As String

    Dim canon As String
    Dim key As Variant
    Dim hit As String
    Dim sim As Double
    Dim longest As Long
    Dim result As String
    Dim ambiguous As Boolean

    If master Is Nothing Then Exit Function

    canon = MK_VendorCanon(vendorName)
    If Len(canon) = 0 Then Exit Function

    If gResolveCache Is Nothing Then
        Set gResolveCache = CreateObject("Scripting.Dictionary")
    End If

    If gResolveCache.Exists(canon) Then
        MK_ResolveGSTIN = CStr(gResolveCache(canon))
        Exit Function
    End If

    If master.Exists(canon) Then

        hit = CStr(master(canon))
        If hit <> "#AMBIGUOUS" Then result = hit

    ElseIf Len(canon) >= 6 Then

        'Near-exact spelling variants only.
        For Each key In master.keys

            If Len(CStr(key)) >= 6 Then

                If Abs(Len(CStr(key)) - Len(canon)) <= 4 Then

                    longest = Len(CStr(key))
                    If Len(canon) > longest Then longest = Len(canon)

                    sim = 1# - CDbl(MK_Lev(CStr(key), canon)) / CDbl(longest)

                    If sim >= FUZZY_GSTIN_SIM Then

                        hit = CStr(master(key))

                        If hit = "#AMBIGUOUS" Then
                            ambiguous = True
                        ElseIf Len(result) = 0 Then
                            result = hit
                        ElseIf result <> hit Then
                            ambiguous = True
                        End If

                    End If

                End If

            End If

        Next key

        If ambiguous Then result = vbNullString

    End If

    gResolveCache(canon) = result
    MK_ResolveGSTIN = result

End Function


'===========================================================
' COLUMN AS - AUDIT VENDOR
'===========================================================
'One name when both names are the same vendor; both names only
'when they are really different.
'  - same canonical key                -> A name
'  - same GSTIN / same PAN             -> A name (GSTIN identifies the vendor)
'  - similarity >= 0.85 (typos etc.)   -> A name
Public Function MK_AuditVendor( _
    ByVal nameA As String, _
    ByVal nameB As String, _
    ByVal gstinA As String, _
    ByVal gstinB As String, _
    Optional ByVal labelA As String = "SAP", _
    Optional ByVal labelB As String = "GSTR-2B") As String

    Dim ga As String
    Dim gb As String

    nameA = Trim$(nameA)
    nameB = Trim$(nameB)

    If Len(nameA) = 0 Then MK_AuditVendor = nameB: Exit Function
    If Len(nameB) = 0 Then MK_AuditVendor = nameA: Exit Function

    If MK_VendorCanon(nameA) = MK_VendorCanon(nameB) Then
        MK_AuditVendor = nameA
        Exit Function
    End If

    ga = MK_AlphaNum(gstinA)
    gb = MK_AlphaNum(gstinB)

    If Len(ga) > 0 And ga = gb Then
        MK_AuditVendor = nameA
        Exit Function
    End If

    If MK_SamePAN(ga, gb) Then
        MK_AuditVendor = nameA
        Exit Function
    End If

    If MK_VendorsAgree(nameA, nameB, AUDIT_VENDOR_SIM) Then
        MK_AuditVendor = nameA
        Exit Function
    End If

    MK_AuditVendor = labelA & ": " & nameA & " | " & labelB & ": " & nameB

End Function


Private Function MK_FindHeaderRow( _
    ByVal ws As Worksheet, _
    ByVal headerText As String, _
    ByRef headerCol As Long) As Long

    Dim r As Long
    Dim c As Long
    Dim lastCol As Long
    Dim target As String

    target = UCase$(Trim$(headerText))

    For r = 1 To 5

        lastCol = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column

        For c = 1 To lastCol
            If UCase$(MK_Text(ws.Cells(r, c).Value2)) = target Then
                headerCol = c
                MK_FindHeaderRow = r
                Exit Function
            End If
        Next c

    Next r

End Function


Private Function MK_FindHeaderCol( _
    ByVal ws As Worksheet, _
    ByVal headerRow As Long, _
    ByVal headerText As String) As Long

    Dim c As Long
    Dim lastCol As Long
    Dim target As String

    target = UCase$(Trim$(headerText))
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        If UCase$(MK_Text(ws.Cells(headerRow, c).Value2)) = target Then
            MK_FindHeaderCol = c
            Exit Function
        End If
    Next c

End Function


Private Function MK_ColumnToArray( _
    ByVal ws As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal col As Long) As Variant

    Dim v As Variant
    Dim one() As Variant

    v = ws.Range(ws.Cells(firstRow, col), ws.Cells(lastRow, col)).Value2

    If IsArray(v) Then
        MK_ColumnToArray = v
    Else
        ReDim one(1 To 1, 1 To 1)
        one(1, 1) = v
        MK_ColumnToArray = one
    End If

End Function


'===========================================================
' MACRO: clean the existing "SAP: ... | GSTR-2B: ..." values
'
' Run once on a workbook that was already produced by the old
' TCS module. New TCS runs write the clean value directly.
'===========================================================
Public Sub MK_FixAuditVendorColumn()

    Const GST_TAG As String = " | GSTR-2B: "

    Dim ws As Worksheet
    Dim hdrRow As Long
    Dim colVendor As Long
    Dim colSupplier As Long
    Dim colRemarks As Long
    Dim lastRow As Long
    Dim vendorArr As Variant
    Dim supplierArr As Variant
    Dim remarksArr As Variant
    Dim i As Long
    Dim t As String
    Dim p As Long
    Dim nameA As String
    Dim nameB As String
    Dim g As String
    Dim newValue As String
    Dim rewritten As Long
    Dim kept As Long
    Dim oldCalc As XlCalculation
    Dim changedCalc As Boolean

    On Error GoTo EH

    Set ws = ThisWorkbook.Worksheets("Reconciliation")

    hdrRow = MK_FindHeaderRow(ws, "Audit Vendor", colVendor)

    If hdrRow = 0 Then
        MsgBox "Column 'Audit Vendor' was not found on the " & _
               "Reconciliation sheet.", vbExclamation, "Audit Vendor"
        Exit Sub
    End If

    colSupplier = MK_FindHeaderCol(ws, hdrRow, "Audit Supplier GSTIN")
    colRemarks = MK_FindHeaderCol(ws, hdrRow, "Aggregation Remarks")

    lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).Row
    If lastRow <= hdrRow Then Exit Sub

    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    changedCalc = True

    vendorArr = MK_ColumnToArray(ws, hdrRow + 1, lastRow, colVendor)

    If colSupplier > 0 Then
        supplierArr = MK_ColumnToArray(ws, hdrRow + 1, lastRow, colSupplier)
    End If

    If colRemarks > 0 Then
        remarksArr = MK_ColumnToArray(ws, hdrRow + 1, lastRow, colRemarks)
    End If

    For i = 1 To UBound(vendorArr, 1)

        t = MK_Text(vendorArr(i, 1))

        If Left$(t, 5) = "SAP: " Then

            p = InStr(1, t, GST_TAG, vbBinaryCompare)

            If p > 6 Then

                nameA = Mid$(t, 6, p - 6)
                nameB = Mid$(t, p + Len(GST_TAG))

                g = vbNullString
                If colSupplier > 0 Then g = MK_Text(supplierArr(i, 1))

                'Both names sit on one aggregation key, so they share
                'the Audit Supplier GSTIN.
                newValue = MK_AuditVendor(nameA, nameB, g, g)

                If newValue <> t Then

                    vendorArr(i, 1) = newValue
                    rewritten = rewritten + 1

                    If colRemarks > 0 Then
                        If MK_VendorCanon(nameA) <> MK_VendorCanon(nameB) Then
                            remarksArr(i, 1) = MK_AppendText( _
                                MK_Text(remarksArr(i, 1)), _
                                "Vendor name differs (SAP: " & nameA & _
                                " | GSTR-2B: " & nameB & _
                                "); SAP name shown")
                        End If
                    End If

                Else
                    kept = kept + 1
                End If

            End If

        End If

    Next i

    ws.Range(ws.Cells(hdrRow + 1, colVendor), _
             ws.Cells(lastRow, colVendor)).Value2 = vendorArr

    If colRemarks > 0 Then
        ws.Range(ws.Cells(hdrRow + 1, colRemarks), _
                 ws.Cells(lastRow, colRemarks)).Value2 = remarksArr
    End If

    Application.Calculation = oldCalc
    Application.ScreenUpdating = True

    MsgBox "Audit Vendor cleaned." & vbCrLf & vbCrLf & _
           "Rewritten to one name: " & Format$(rewritten, "#,##0") & vbCrLf & _
           "Left as two names (different vendors): " & _
           Format$(kept, "#,##0"), vbInformation, "Audit Vendor"

    Exit Sub

EH:

    If changedCalc Then
        Application.Calculation = oldCalc
        Application.ScreenUpdating = True
    End If

    MsgBox "Audit Vendor cleanup failed:" & vbCrLf & Err.Description, _
           vbCritical, "Audit Vendor"

End Sub


Public Function MK_AppendText( _
    ByVal existingText As String, _
    ByVal newText As String) As String

    If Len(newText) = 0 Then
        MK_AppendText = existingText
    ElseIf Len(existingText) = 0 Then
        MK_AppendText = newText
    ElseIf InStr(1, existingText, newText, vbTextCompare) > 0 Then
        MK_AppendText = existingText
    Else
        MK_AppendText = existingText & "; " & newText
    End If

End Function
