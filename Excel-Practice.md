Option Explicit

Sub CopyIt()
Dim Sh As Worksheet
Dim Loc As Range
Dim LocName As Range
Dim Value As Integer
Dim MySheet As String
Dim Count As Integer
Dim CusName As String
Count = 2
MySheet = ActiveSheet.Name
For Each Sh In ThisWorkbook.Worksheets
    With Sh.UsedRange
        Set Loc = .Cells.Find(What:="Subtotal")
        If Not Loc Is Nothing Then
        Value = Loc.Previous.Value
        If Sh.Name <> MySheet And Sh.Name <> "Org 11" And Sh.Name <> "Org 18" Then
        Sheets(MySheet).Cells(Count + 1, "C").Value = Value
        Set LocName = .Cells.Find(What:="Name")
        Sheets(MySheet).Cells(Count + 1, "B").Value = "None"
        If Not LocName Is Nothing Then
        CusName = LocName.Offset(1).Value
        Sheets(MySheet).Cells(Count + 1, "B").Value = CusName
        End If
        Call geteachbook(Sh.Name, MySheet, Count, Loc.Row)
        Count = Count + 1
        End If
        End If
    End With
    Set Loc = Nothing
    Set LocName = Nothing
Next
End Sub
Sub geteachbook(getsheet As String, summarysheet As String, WriteRow As Integer, LastReadRow As Integer)
Dim Loc As Range
Dim LocBook As Range
Dim i As Integer
Dim BookName As String
    With Sheets(getsheet).UsedRange
        Set Loc = .Cells.Find(What:="Qty")
        If Not Loc Is Nothing Then
        If Loc.Row > 15 Then
         For i = (Loc.Row + 1) To (LastReadRow - 1)
         BookName = Sheets(getsheet).Cells(i, "B").Value
         With Sheets(summarysheet).UsedRange
                 Set LocBook = .Cells.Find(What:=BookName)
        If Not LocBook Is Nothing Then
            LocBook.Offset(WriteRow).Value = Sheets(getsheet).Cells(i, "E").Value
            End If
         End With
          Next i
        End If
        End If
    End With
End Sub



Sub SearchAllSheets()
    Dim ws As Worksheet
    Dim rFound As Range
    Dim strName As String
     
    On Error Resume Next
    strName = InputBox("What Name?")
    If strName = "" Then Exit Sub
    For Each ws In Worksheets
        With ws.UsedRange
            Set rFound = .Find(What:=strName, After:=.Cells(1, 1), LookIn:=xlValues, LookAt:=xlWhole)
            If Not rFound Is Nothing Then
                Application.GoTo rFound, True
                Exit Sub
            End If
        End With
    Next ws
    On Error GoTo 0
     
     MsgBox "Value not found"
End Sub

Sub CopyIt1()
    Dim ws As Worksheet
    Application.ScreenUpdating = False
    For Each ws In ActiveWorkbook.Worksheets
        If ws.Name <> "Summary" Then
            ws.Range("A17:N154").Copy
            Sheets("Master").Cells(Rows.Count, "A").End(xlUp).Offset(1).PasteSpecial xlPasteValues
        End If
    Next
    Application.ScreenUpdating = True
End Sub


Sub FindAndExecute()

Dim Sh As Worksheet
Dim Loc As Range

For Each Sh In ThisWorkbook.Worksheets
    With Sh.UsedRange
        Set Loc = .Cells.Find(What:="Question?")
        If Not Loc Is Nothing Then
            Do Until Loc Is Nothing
                Loc.Value = "Answered!"
                Set Loc = .FindNext(Loc)
            Loop
        End If
    End With
    Set Loc = Nothing
Next

End Sub


