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
        If Sh.Name <> MySheet Then
        Sheets(MySheet).Cells(Count, "B").Value = Value
        Set LocName = .Cells.Find(What:="Name")
        Sheets(MySheet).Cells(Count, "A").Value = "None"
        If Not LocName Is Nothing Then
        CusName = LocName.Offset(1).Value
        Sheets(MySheet).Cells(Count, "A").Value = CusName
        End If
        Count = Count + 1
        End If
        End If
    End With
    Set Loc = Nothing
    Set LocName = Nothing
Next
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
                Application.Goto rFound, True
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
