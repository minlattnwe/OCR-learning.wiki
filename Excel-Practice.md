Option Explicit
'Private Sub Worksheet_SelectionChange(ByVal Target As Range)
''Updateby Extendoffice 20161109
'    Application.ScreenUpdating = False
'    On Error Resume Next
'    If Target.Column = 2 Then
'        Sheets(Target.Value).Visible = xlSheetVisible
'        Sheets(Target.Value).Select
'    End If
'    Application.ScreenUpdating = True
'End Sub

Private Sub Worksheet_FollowHyperlink(ByVal Target As Hyperlink)
   'Updateby Extendoffice 20161109
    Application.ScreenUpdating = False
    Dim strLinkSheet As String
    If InStr(Target.SubAddress, "!") > 0 Then
        strLinkSheet = Left(Target.SubAddress, InStr(1, Target.SubAddress, "!") - 1)
        strLinkSheet = Trim(Replace(strLinkSheet, "'", "", 1, 2))
    Else
        strLinkSheet = Target.SubAddress
    End If
    Sheets(strLinkSheet).Visible = True
    Sheets(strLinkSheet).Select
    Application.ScreenUpdating = True
End Sub
 
'Private Sub Worksheet_Activate()
'    On Error Resume Next
'    Sheets(ActiveCell.Value2).Visible = False
'End Sub
Sub CopyIt()
Dim Sh As Worksheet
Dim Loc As Range
Dim LocName As Range
Dim Value As Integer
Dim MySheet As String
Dim Count As Integer
Dim CusName As String
Dim LocRow As Integer
LocRow = 40
Count = 2
MySheet = ActiveSheet.Name
ActiveSheet.Range("B3:V1000").ClearContents
For Each Sh In ThisWorkbook.Worksheets
    With Sh.UsedRange

        If Sh.Name <> MySheet And Sh.Name <> "Org 11" And Sh.Name <> "Org 18" And Sh.Name <> "books" And Sh.Name <> "Taw win Tun" _
        And Sh.Name <> "Customer" Then
        Set LocName = .Cells.Find(What:="Name")
        Set Loc = .Cells.Find(What:="Subtotal")
        Value = 10000
        If Not Loc Is Nothing Then
        Value = Loc.Previous.Value
        LocRow = Loc.Row
        End If
        If Not LocName Is Nothing Then
        CusName = LocName.Offset(1).Value
        If CusName <> "" Then
        Sheets(MySheet).Hyperlinks.Add _
        Anchor:=Sheets(MySheet).Cells(Count + 1, "B"), _
        Address:="", _
        SubAddress:="'" & Sh.Name & "'" & "!A1", _
        TextToDisplay:=CusName
        Call geteachbook(Sh.Name, MySheet, Count, LocRow)
        Call AddCustomer(CusName)
        Sheets(MySheet).Cells(Count + 1, "C").Value = Value
        Count = Count + 1
        Sh.Visible = xlSheetVeryHidden
        End If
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

Sub GotoSummary()
ActiveSheet.Visible = xlSheetVeryHidden
Worksheets("Overview").Visible = True
Worksheets("Overview").Activate
End Sub

Sub AddCustomer(Name As String)
Dim Loc As Range
Dim LocBook As Range
Dim Row As Integer
Dim i As Integer
Dim BookName As String
    With Sheets("Customer").Range("B2:B1000")
        Set Loc = .Cells.Find(What:=Name)
        If Loc Is Nothing Then
        Row = ActiveWorkbook.Worksheets("Customer").Range("B" & Rows.Count).End(xlUp).Row
        Sheets("Customer").Cells(1, "B").Offset(Row).Value = Name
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

Sub CreateIndexSheet()
    Dim wSheet As Worksheet
    ActiveWorkbook.Sheets.Add(Before:=Worksheets(1)).Name = "Contents" 'Call whatever you like
    Range("A1").Select
    Application.ScreenUpdating = False 'Prevents seeing all the flashing as it updates the sheet
    For Each wSheet In Worksheets
        ActiveSheet.Hyperlinks.Add Anchor:=Selection, Address:="", SubAddress:=wSheet.Name & "!A1", TextToDisplay:=wSheet.Name
        ActiveCell.Offset(1, 0).Select 'Moves down a row
    Next
    Range("A1").EntireColumn.AutoFit
    Range("A1").EntireRow.Delete 'Remove content sheet from content list
    Application.ScreenUpdating = True
        ActiveSheet.Range("B" & lastrow).End(xlUp).Offset(4).Hyperlinks.Add Anchor:=Sheets(CodeName).Cells(1, 1), _
                  Address:="", SubAddress:=Sh, TextToDisplay:=CodeName
    ActiveSheet.Hyperlinks.Add Anchor:=Selection, Address:="", SubAddress:="'" & wSheet.Name & "'" & "!A1", TextToDisplay:=wSheet.Name
End Sub
