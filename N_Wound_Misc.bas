Attribute VB_Name = "N_Wound_Misc"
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
Sub checkConnectedDrive(driveCheck As String)

Dim isDriveConnected

     isExit = False
     
Set isDriveConnected = CreateObject("Scripting.FileSystemObject")
     
     If isDriveConnected.DriveExists(driveCheck) = True Then
          
     Else
          MsgBox driveCheck & " drive is currently disconnected."
'          isExit = True        'if the drive is not found then the boolean is changed to true and this automatically cancels the rest of the code after importing data
          Exit Sub
     End If

End Sub
Sub WoundOpenRerunSheet(whatDrive As String)

Call OptimizeCode_Begin

Dim Ret, checkifOpen As Workbook

     Call checkConnectedDrive(whatDrive) 'check to see if whatDrive is connected
     
     If isExit = False Then
     
     Else
          isExit = True
          Exit Sub
     End If

    Set checkifOpen = Workbooks.Open(rrFilePath)
    Ret = IsWorkBookOpenNow(rrFilePath)
        
        If checkifOpen.ReadOnly = True Then
            MsgBox ("File is currently opened by another user." & vbNewLine & vbNewLine & "Have the other user close the file and try again.")
               isExit = True
               Exit Sub
        ElseIf Ret = True Then
            isExit = False
        Else
            Workbooks.Open (rrFilePath)
        End If
        
Call OptimizeCode_End

End Sub
Sub WoundRerunSheetSave()
     With Workbooks(rrFileName)
         .Save
     End With
End Sub
