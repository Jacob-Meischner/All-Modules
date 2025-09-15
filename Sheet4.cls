VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Public Sub Worksheet_SelectionChange(ByVal Target As Range)
     ActiveSheet.Calculate
End Sub
Private Sub Negative_Click()
     Call Negative_QC
End Sub
Public Sub Positive_Rack3_Click()
     Call Positive_Result
End Sub
Public Sub Positive_Cluster_Rack3_Click()
     Call Positive_Cluster
End Sub
Public Sub N_Pos_Rack3_Click()
     Call N_Pos
End Sub
Public Sub S_Pos_Rack3_Click()
     Call S_Pos
End Sub
Public Sub ORF_Pos_Rack3_Click()
     Call ORF_Pos
End Sub
Public Sub MS2_Rack3_Click()
     Call MS2
End Sub
Public Sub Analytical_Recheck_Rack3_Click()
     Call Analytical_Recheck
End Sub
Public Sub Rerack_Rack3_Click()
     Call Rerack
End Sub
Public Sub Add_RR_Border_Rack3_Click()
     Call Add_RR_Border
End Sub
Public Sub Remove_RR_Border_Rack3_Click()
     Call Remove_RR_Border
End Sub
Private Sub Rejection_Rack3_Click()
     Call Reject_Result
End Sub
Private Sub No_Fill_Rack3_Click()
     Call No_Fill_Result
End Sub
Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)

If Target.Column > 2 And Target.Column < 15 And Target.Row > 5 And Target.Row < 14 Then
    With Target.Borders(xlDiagonalUp)
        If Not .LineStyle = xlContinuous Then
            .Weight = xlThick
            .LineStyle = xlContinuous
        ElseIf .LineStyle = xlContinuous Then
            .LineStyle = xlLineStyleNone
        End If
    End With
End If
Cancel = True
End Sub

