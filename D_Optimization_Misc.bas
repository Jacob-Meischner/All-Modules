Attribute VB_Name = "D_Optimization_Misc"
Public Sub OptimizeCode_Begin()
     Application.ScreenUpdating = False
     Application.EnableEvents = False
     Application.Calculation = xlManual
End Sub
Public Sub OptimizeCode_End()
     Application.ScreenUpdating = True
     Application.EnableEvents = True
     Application.Calculation = xlAutomatic
End Sub
Function IsWorkBookOpenNow(FileName As String) As Boolean
    Dim ff As Long, ErrNo As Long

    On Error Resume Next
    ff = FreeFile()
    Open FileName For Input Lock Read As #ff
    Close ff
    ErrNo = Err
    On Error GoTo 0

    Select Case ErrNo
    Case 0:    IsWorkBookOpenNow = False
    Case 70:   IsWorkBookOpenNow = True
    Case Else: Error ErrNo
    End Select
End Function
Function CountCellsByColor(rData As Range, cellRefColor As Range) As Long
    Dim indRefColor As Long
    Dim cellCurrent As Range
    Dim cntRes As Long
 
    Application.Volatile
    cntRes = 0
    indRefColor = cellRefColor.Cells(1, 1).Interior.Color
    For Each cellCurrent In rData
        If indRefColor = cellCurrent.Interior.Color Then
            cntRes = cntRes + 1
        End If
    Next cellCurrent
 
    CountCellsByColor = cntRes
End Function
