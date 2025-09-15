VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Workbook_Open()

Call OptimizeCode_Begin

    If ActiveWindow.SelectedSheets.Count > 1 Then
        ActiveWindow.SelectedSheets(1).Select
    End If
    
    Dim Sh As Worksheet

    For Each Sh In ThisWorkbook.Worksheets
        Sh.Protect UserInterfaceOnly:=True
    Next Sh
    
    Dim CurrentDay As Date
    Dim Currentyear As String
    Currentyear = Year(Date)
    CurrentDay = DateSerial(Year(Now), Month(Now), 1)
    
    If CurrentDay = DateSerial(Year(Now), Month(Now), Day(Now)) Then
        Call Auto_Create_New_Move_Old
    Else
    End If

Call OptimizeCode_End
    
End Sub
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
On Error Resume Next
     If Sh.Name = "Import Patient Information" Then
        With Manual_Info_Entry
            .Show (0)
        End With
     Else
         With Manual_Info_Entry
             .Hide
         End With
         With Update_Notes
               .Hide
         End With
     End If
On Error GoTo 0
End Sub
