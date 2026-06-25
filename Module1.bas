Attribute VB_Name = "Module1"
Sub SubmitData()

    Dim wsForm As Worksheet
    Dim wsDB As Worksheet
    Dim NextRow As Long
    Dim StoreName As String
    Dim ProductName As String
    

    Set wsForm = Worksheets("input")
    Set wsDB = Worksheets("database store")
    StoreName = GetStoreName(wsForm.Range("C3").Value, wsForm.Range("C4").Value)
ProductName = GetProductName(wsForm.Range("C5").Value)
If StoreName = "NOT FOUND" Then
    MsgBox "Store Code not found!", vbExclamation
    Exit Sub
End If

If ProductName = "NOT FOUND" Then
    MsgBox "Product Code not found!", vbExclamation
    Exit Sub
End If

    NextRow = wsDB.Cells(wsDB.Rows.Count, "A").End(xlUp).Row + 1
If Not IsDate(wsForm.Range("C2").Value) Then
    MsgBox "Please enter a valid date (e.g. 15-Jun-2026).", vbExclamation
    Exit Sub
End If

wsDB.Cells(NextRow, 1).Value = CDate(wsForm.Range("C2").Value)
wsDB.Cells(NextRow, 1).NumberFormat = "dd-mmm-yyyy"

    wsDB.Cells(NextRow, 1).Value = CDate(wsForm.Range("C2").Value)
    wsDB.Cells(NextRow, 1).NumberFormat = "dd-mmm-yyyy"
    wsDB.Cells(NextRow, 2).Value = wsForm.Range("C3").Value
    wsDB.Cells(NextRow, 3).Value = wsForm.Range("C4").Value
    wsDB.Cells(NextRow, 4).Value = StoreName
    wsDB.Cells(NextRow, 5).Value = wsForm.Range("C5").Value
    wsDB.Cells(NextRow, 6).Value = ProductName
    wsDB.Cells(NextRow, 7).Value = wsForm.Range("C6").Value
    wsDB.Cells(NextRow, 8).Value = wsForm.Range("C7").Value
    

    wsForm.Range("C2:C7").ClearContents
    
    
    
    MsgBox "Data Submitted Successfully!"

End Sub

Function GetStoreName(Brand As String, StoreCode As String) As String

    Dim ws As Worksheet
    Dim LastRow As Long
    Dim i As Long

    Set ws = Worksheets("List")

    LastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    For i = 2 To LastRow

        If Trim(UCase(ws.Cells(i, 1).Value)) = Trim(UCase(Brand)) And _
            Trim(UCase(ws.Cells(i, 2).Value)) = Trim(UCase(StoreCode)) Then
            
            GetStoreName = ws.Cells(i, 3).Value
            Exit Function
            
        End If
    
    Next i
    
    GetStoreName = "NOT FOUND"
    
End Function

Function GetProductName(ProductCode As String) As String

    Dim ws As Worksheet
    Dim LastRow As Long
    Dim i As Long

    Set ws = Worksheets("List")

    LastRow = ws.Cells(ws.Rows.Count, "E").End(xlUp).Row

    For i = 2 To LastRow

        If Trim(UCase(ws.Cells(i, 5).Value)) = Trim(UCase(ProductCode)) Then

            GetProductName = ws.Cells(i, 6).Value
            Exit Function

        End If

    Next i

    GetProductName = "NOT FOUND"

End Function

