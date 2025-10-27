Attribute VB_Name = "Module1"
Sub AddRefCostsToNewBill()
    Dim wsRef As Worksheet, wsBill As Worksheet
    Dim refDict As Object
    Dim lastRefRow As Long, lastBillRow As Long
    Dim i As Long
    Dim itsb As String

    Set wsRef = ThisWorkbook.Sheets("Reference")
    Set wsBill = ThisWorkbook.Sheets("New Bill")
    Set refDict = CreateObject("Scripting.Dictionary")

    ' Build dictionary from Reference sheet
    lastRefRow = wsRef.Cells(wsRef.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastRefRow
        itsb = CleanITSB(wsRef.Cells(i, "A").Value)
        If Len(itsb) > 0 And Not refDict.exists(itsb) Then
            refDict.Add itsb, wsRef.Cells(i, "O").Value ' Assuming Ref Cost is in column N
        End If
    Next i

    ' Write Reference Cost to column P in New Bill
    lastBillRow = wsBill.Cells(wsBill.Rows.Count, "A").End(xlUp).Row
    For i = 2 To lastBillRow
        itsb = CleanITSB(wsBill.Cells(i, "A").Value)
        If refDict.exists(itsb) Then
            wsBill.Cells(i, "P").Value = refDict(itsb)
        Else
            With wsBill.Cells(i, "P")
                .Value = "Not Found"
                .Interior.Color = RGB(255, 0, 0)
            End With
        End If
    Next i
    
    ' Check which ITSBs from Reference are on the New Bill
    Dim billDict As Object
    Set billDict = CreateObject("Scripting.Dictionary")
    
    ' Build dictionary from New Bill
    For i = 2 To lastBillRow
        itsb = CleanITSB(wsBill.Cells(i, "A").Value)
        If Len(itsb) > 0 And Not billDict.exists(itsb) Then
            billDict.Add itsb, True
        End If
    Next i
    
    ' Write status to column S in Reference sheet
    For i = 2 To lastRefRow
        itsb = CleanITSB(wsRef.Cells(i, "A").Value)
        If Len(itsb) > 0 Then
            With wsRef.Cells(i, "S")
                If billDict.exists(itsb) Then
                    .Value = "On the new bill"
                    .Interior.Color = RGB(198, 239, 206)
                Else
                    .Value = "Missing from new bill"
                    .Interior.Color = RGB(255, 199, 206)
                End If
            End With
        End If
    Next i
    
    MsgBox "Reference costs added to New Bill!"
    Call CompareMonthlyToReferenceCost
End Sub

Function CleanITSB(rawVal As Variant) As String
    Dim cleaned As String
    Dim matches As Object
    Dim regex As Object

    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = "ITSB[- ]?\d+"
    regex.IgnoreCase = True
    regex.Global = False

    cleaned = CStr(rawVal)

    If regex.test(cleaned) Then
        Set matches = regex.Execute(cleaned)
        cleaned = UCase(Replace(matches(0), "-", ""))
        cleaned = Replace(cleaned, " ", "")
        CleanITSB = cleaned
    Else
        CleanITSB = ""
    End If
End Function
Sub ClearColumnSInActiveCircuits()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Reference")
    
    ' Clear contents in column S from row 2 down
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "S").End(xlUp).Row
    
    If lastRow >= 2 Then
        ws.Range("S2:S" & lastRow).Clear
    End If
    
    MsgBox "Column S has been cleared from row 2 down in 'Reference'."
End Sub
Sub CompareMonthlyToReferenceCost()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim monthlyCost As Variant, refCost As Variant
    Dim i As Long

    Set ws = ThisWorkbook.Sheets("New Bill")
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    For i = 2 To lastRow
        monthlyCost = ws.Cells(i, "O").Value
        refCost = ws.Cells(i, "P").Value

        With ws.Cells(i, "Q")
            If IsNumeric(monthlyCost) And IsNumeric(refCost) Then
                If monthlyCost = refCost Then
                    .Value = "Match"
                    .Interior.ColorIndex = xlNone ' No fill
                Else
                    .Value = "No match"
                    .Interior.Color = RGB(255, 192, 0) ' Orange
                End If
            Else
                .Value = "Missing data"
                .Interior.Color = RGB(217, 217, 217) ' Light gray
            End If
        End With
    Next i

    MsgBox "Comparison complete in column Q!"
End Sub
Sub ClearNewBillSheet()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim response As VbMsgBoxResult

    response = MsgBox("Are you sure you want to clear the New Bill sheet from row 2 down?", vbYesNo + vbQuestion, "Confirm Clear")

    If response = vbYes Then
        Set ws = ThisWorkbook.Sheets("New Bill")
        lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

        If lastRow >= 2 Then
            ws.Rows("2:" & lastRow).Clear
        End If

        MsgBox "New Bill sheet cleared from row 2 down."
    Else
        MsgBox "Clear operation cancelled."
    End If
End Sub





