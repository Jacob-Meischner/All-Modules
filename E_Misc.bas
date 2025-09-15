Attribute VB_Name = "E_Misc"
Sub UTIOpenRerunSheet()

Call OptimizeCode_Begin
Dim Ret, checkifOpen As Workbook

    Set checkifOpen = Workbooks.Open(rrFilePath)
    Ret = IsWorkBookOpenNow(rrFilePath)
        
        isExit = False
        
        If checkifOpen.ReadOnly = True Then
            MsgBox ("Rerun file is currently opened by another user." & vbNewLine & vbNewLine & "Have the other user close the file and try again.")
                
                isExit = True
            Exit Sub
        ElseIf Ret = True Then
            isExit = False
        Else
            Workbooks.Open (rrFilePath)
        End If
Call OptimizeCode_End

End Sub
Sub UTIRerunSheetSave()
    Call OptimizeCode_Begin
        With Workbooks(rrFileName)
            .Save
        End With
    Call OptimizeCode_End
End Sub
Sub OptimizeCode_Begin()

Application.ScreenUpdating = False
Application.EnableEvents = False
Application.Calculation = xlCalculationManual
End Sub
Sub OptimizeCode_End()

Application.ScreenUpdating = True
Application.EnableEvents = True
Application.Calculation = xlCalculationAutomatic

End Sub
Function IsWorkBookOpenNow(fileName As String) As Boolean
    Dim ff As Long, ErrNo As Long

    On Error Resume Next
    ff = FreeFile()
    Open fileName For Input Lock Read As #ff
    Close ff
    ErrNo = Err
    On Error GoTo 0

    Select Case ErrNo
    Case 0:    IsWorkBookOpenNow = False
    Case 70:   IsWorkBookOpenNow = True
    Case Else: Error ErrNo
    End Select
End Function

