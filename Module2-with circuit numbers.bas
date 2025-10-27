Attribute VB_Name = "Module2"
'Module with circuit number comparaison
Sub AddRefCostsToNewBillwithCircuitNB()
    Dim wsRef As Worksheet, wsBill As Worksheet
    Dim refDict As Object
    Dim lastRefRow As Long, lastBillRow As Long
    Dim i As Long
    Dim circuitNum As String

    Set wsRef = ThisWorkbook.Sheets("Reference")
    Set wsBill = ThisWorkbook.Sheets("New Bill")
    Set refDict = CreateObject("Scripting.Dictionary")

    ' Build dictionary from Reference sheet using circuit numbers from column I
    lastRefRow = wsRef.Cells(wsRef.Rows.Count, "I").End(xlUp).Row
    For i = 2 To lastRefRow
        circuitNum = Trim(wsRef.Cells(i, "I").Value)
        If Len(circuitNum) > 0 And Not refDict.exists(circuitNum) Then
            refDict.Add circuitNum, wsRef.Cells(i, "O").Value ' Assuming Ref Cost is in column O
        End If
    Next i

    ' Write Reference Cost to column P in New Bill
    lastBillRow = wsBill.Cells(wsBill.Rows.Count, "I").End(xlUp).Row
    For i = 2 To lastBillRow
        circuitNum = Trim(wsBill.Cells(i, "I").Value)
        If refDict.exists(circuitNum) Then
            wsBill.Cells(i, "P").Value = refDict(circuitNum)
        Else
            With wsBill.Cells(i, "P")
                .Value = "Not Found"
                .Interior.Color = RGB(255, 0, 0)
            End With
        End If
    Next i

    ' Check which circuit numbers from Reference are on the New Bill
    Dim billDict As Object
    Set billDict = CreateObject("Scripting.Dictionary")

    ' Build dictionary from New Bill
    For i = 2 To lastBillRow
        circuitNum = Trim(wsBill.Cells(i, "I").Value)
        If Len(circuitNum) > 0 And Not billDict.exists(circuitNum) Then
            billDict.Add circuitNum, True
        End If
    Next i

    ' Write status to column S in Reference sheet
    For i = 2 To lastRefRow
        circuitNum = Trim(wsRef.Cells(i, "I").Value)
        If Len(circuitNum) > 0 Then
            With wsRef.Cells(i, "S")
                If billDict.exists(circuitNum) Then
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
