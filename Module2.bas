Attribute VB_Name = "Module2"
'=========================
' MAIN
'=========================
Sub GenerateReports()

    Dim wsDB As Worksheet
    Dim LastRow As Long
    Dim r As Long

    Dim BrandDict As Object
    Dim Brand As Variant

    Set wsDB = Worksheets("database store")

    Set BrandDict = CreateObject("Scripting.Dictionary")

    LastRow = wsDB.Cells(wsDB.Rows.Count, "A").End(xlUp).Row

    For r = 2 To LastRow

        If wsDB.Cells(r, 2).Value <> "" Then

            If Not BrandDict.Exists(wsDB.Cells(r, 2).Value) Then

                BrandDict.Add wsDB.Cells(r, 2).Value, 1

            End If

        End If

    Next r

    For Each Brand In BrandDict.Keys

        CreateBrandSheet CStr(Brand)

    Next Brand

End Sub
'=========================
' BRAND
'=========================
Sub CreateBrandSheet(BrandName As String)

    Dim wsDB As Worksheet
    Dim wsReport As Worksheet

    Dim LastRow As Long
    Dim r As Long

    Dim StoreDict As Object
    Dim StoreName As Variant

    Set wsDB = Worksheets("database store")

    On Error Resume Next
    Application.DisplayAlerts = False
    Worksheets(BrandName).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsReport = Worksheets.Add
    wsReport.Name = BrandName

    Set StoreDict = CreateObject("Scripting.Dictionary")

    LastRow = wsDB.Cells(wsDB.Rows.Count, "A").End(xlUp).Row

    For r = 2 To LastRow

        If wsDB.Cells(r, 2).Value = BrandName Then

            If Not StoreDict.Exists(wsDB.Cells(r, 4).Value) Then

                StoreDict.Add wsDB.Cells(r, 4).Value, 1

            End If

        End If

    Next r

    Dim CurrentRow As Long

CurrentRow = 1

For Each StoreName In StoreDict.Keys

    BuildStoreTable wsReport, _
                    BrandName, _
                    CStr(StoreName), _
                    CurrentRow

Next StoreName

End Sub
'=========================
' STORE
'=========================
Sub BuildStoreTable(wsReport As Worksheet, _
                    BrandName As String, _
                    StoreName As String, _
                    ByRef CurrentRow As Long)

    Dim wsDB As Worksheet
    Dim LastRow As Long
    Dim r As Long

    Dim DateDict As Object
    Dim Dt As Variant

    Set wsDB = Worksheets("database store")

    Set DateDict = CreateObject("Scripting.Dictionary")

    LastRow = wsDB.Cells(wsDB.Rows.Count, "A").End(xlUp).Row

    '--------------------------------------
    ' Store Title
    '--------------------------------------
    wsReport.Cells(CurrentRow, 1).Value = "Store : " & StoreName
    wsReport.Cells(CurrentRow, 1).Font.Bold = True
    wsReport.Cells(CurrentRow, 1).Font.Size = 14

    CurrentRow = CurrentRow + 1

    '--------------------------------------
    ' Header
    '--------------------------------------
    wsReport.Cells(CurrentRow, 1).Value = "Date"
    wsReport.Cells(CurrentRow, 1).Font.Bold = True

    CurrentRow = CurrentRow + 1

    '--------------------------------------
    ' Collect Dates
    '--------------------------------------
    For r = 2 To LastRow

        If wsDB.Cells(r, 2).Value = BrandName _
        And wsDB.Cells(r, 4).Value = StoreName Then

            If Not DateDict.Exists(CLng(wsDB.Cells(r, 1).Value)) Then
                DateDict.Add CLng(wsDB.Cells(r, 1).Value), wsDB.Cells(r, 1).Value
            End If

        End If

    Next r

    '--------------------------------------
    ' Write Dates
    '--------------------------------------
   Dim DateArray() As Variant
Dim i As Long

ReDim DateArray(0 To DateDict.Count - 1)

i = 0

For Each Dt In DateDict.Keys

    DateArray(i) = Dt
    i = i + 1

Next Dt

'Sort dates
Call QuickSortDates(DateArray, LBound(DateArray), UBound(DateArray))

For i = LBound(DateArray) To UBound(DateArray)

    wsReport.Cells(CurrentRow, 1).Value = CDate(DateArray(i))
    wsReport.Cells(CurrentRow, 1).NumberFormat = "dd-mmm-yyyy"

    CurrentRow = CurrentRow + 1

Next i

    CurrentRow = CurrentRow + 2

End Sub
    '--------------------------------------
    ' Sort Dates
    '--------------------------------------
Sub QuickSortDates(arr As Variant, First As Long, Last As Long)

    Dim Low As Long
    Dim High As Long
    Dim Mid As Variant
    Dim Temp As Variant

    Low = First
    High = Last
    Mid = arr((First + Last) \ 2)

    Do While Low <= High

        Do While arr(Low) < Mid
            Low = Low + 1
        Loop

        Do While arr(High) > Mid
            High = High - 1
        Loop

        If Low <= High Then

            Temp = arr(Low)
            arr(Low) = arr(High)
            arr(High) = Temp

            Low = Low + 1
            High = High - 1

        End If

    Loop

    If First < High Then QuickSortDates arr, First, High
    If Low < Last Then QuickSortDates arr, Low, Last

End Sub
