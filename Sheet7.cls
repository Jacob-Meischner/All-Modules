VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet7"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Generate_Reruns_Click()
    Call Generate_RR
End Sub
Private Sub Export_Normal_Reruns_Click()
    Call rrWBopen
        If isExit = True Then Exit Sub
    Call Export_Norm_RR
    Call rrWBsave
End Sub

Private Sub Export_Bordered_Reruns_Click()
    Call rrWBopen
        If isExit = True Then Exit Sub
    Call Export_Bordered_RR
    Call rrWBsave
End Sub
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)

If (Len(Target.Value) = 0 Or Target.Row < 5) Then Exit Sub
     Call rrWBopen
     E_Rerun_Sheet_Names.FindName Target.Value
End Sub
Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)

If Selection.Row >= 5 And (Selection.Column = 1 Or Selection.Column = 4 Or Selection.Column = 7 Or Selection.Column = 10) Then
    With Target.Font
        .Strikethrough = Not .Strikethrough
    End With
    With Target.Offset(0, 1).Font
        .Strikethrough = Not .Strikethrough
    End With
    Cancel = True
End If
End Sub
Public Sub Worksheet_SelectionChange(ByVal Target As Range)
ActiveSheet.Calculate
End Sub
