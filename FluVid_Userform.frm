VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FluVid_Userform 
   Caption         =   "Result Panel"
   ClientHeight    =   7545
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9825.001
   OleObjectBlob   =   "FluVid_Userform.frx":0000
End
Attribute VB_Name = "FluVid_Userform"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub Analytical_Recheck_Click()
     Call Analytical_Recheck_result
End Sub
Public Sub Inf_A_Click()
     Call infA_result
End Sub
Private Sub Inf_B_Click()
     Call infB_result
End Sub
Public Sub infA_infB_Click()
     Call infA_infB_result
End Sub
Public Sub infa_infb_RSV_Click()
    Call RSV_infa_infb_Result
End Sub
Public Sub infA_infB_Sars2_Click()
     Call infA_infB_sars2_result
End Sub
Public Sub infa_infb_sars2_RSV_Click()
    Call RSV_infa_infb_sars2_Result
End Sub
Public Sub infa_RSV_Click()
    Call RSV_infa_Result
End Sub
Public Sub infA_Sars2_Click()
     Call infA_sars2_result
End Sub
Public Sub infa_sars2_RSV_Click()
    Call RSV_infa_sars2_Result
End Sub
Public Sub infb_RSV_Click()
    Call RSV_infb_Result
End Sub
Public Sub infB_Sars2_Click()
     Call infB_sars2_result
End Sub
Public Sub infb_sars2_RSV_Click()
    Call RSV_infb_sars2_Result
End Sub
Public Sub Invalid_Click()
     Call Invalid_Result
End Sub
Public Sub Positive_Cluster_Click()
     Call Cluster_result
End Sub
Public Sub Reject_Click()
     Call Rejection_Result
End Sub
Public Sub Remove_Color_Click()
     Call RemoveColor_result
End Sub
Public Sub Rerack_Click()
    Call Rerack_result
End Sub
Public Sub RSV_Click()
    Call RSV_Result
End Sub
Public Sub sars_2_Click()
     Call sars2_result
End Sub
Public Sub sars2_RSV_Click()
    Call RSV_sars2_Result
End Sub
Public Sub UserForm_Initialize()
     Call OptimizeCode_Begin
     
          Me.Top = Application.Top + (Application.UsableHeight / 1) - (Me.Height / 1.14)       'loads userform to left side of screen where excel is located - MOVE UP - Number goes towards 0
          Me.Left = Application.Left + (Application.UsableWidth / 1) - (Me.Width / 0.99)     'adjusting me.height & me.width manipulates height + width. - MOVE LEFT - Towards 0

    With Me.Inf_A       'INF-A Button
        .BackColor = infaColor
        .ForeColor = whiteFont
    End With
    With Me.Inf_B       'INF-B Button
        .BackColor = infbColor
        .ForeColor = blackFont
    End With
    With Me.sars_2      'Sars2 Button
        .BackColor = sars2Color
        .ForeColor = whiteFont
    End With
    With Me.Reject      'reject button
        .BackColor = rejectionColor
        .ForeColor = whiteFont
    End With
    With Me.infA_infB   'infA infB
        .BackColor = infAinfBColor
        .ForeColor = blackFont
    End With
    With Me.infA_Sars2
        .BackColor = infAsars2Color
        .ForeColor = whiteFont
    End With
    With Me.infB_Sars2
        .BackColor = infBsars2Color
        .ForeColor = blackFont
    End With
    With Me.infA_infB_Sars2
        .BackColor = infAinfBsars2Color
        .ForeColor = whiteFont
    End With
    With Me.Analytical_Recheck
        .BackColor = analyticalrecheckColor
        .ForeColor = blackFont
    End With
    With Me.Positive_Cluster
        .BackColor = posclusterColor
        .ForeColor = blackFont
    End With
    With Me.Invalid
        .BackColor = invalidColor
        .ForeColor = blackFont
    End With
    With Me.Rerack
        .BackColor = rerackColor
        .ForeColor = whiteFont
    End With
    With Me.RSV     '--------------RSV-------------------
        .BackColor = RSVColor
        .ForeColor = blackFont
        .Visible = False
    End With
    With Me.infa_RSV
        .BackColor = RSVinfaColor
        .ForeColor = whiteFont
        .Visible = False
    End With
    With Me.infb_RSV
        .BackColor = RSVinfbColor
        .ForeColor = whiteFont
        .Visible = False
    End With
    With Me.sars2_RSV
        .BackColor = RSVsars2Color
        .ForeColor = whiteFont
        .Visible = False
    End With
    With Me.infa_infb_RSV
        .BackColor = RSVinfainfbColor
        .ForeColor = blackFont
        .Visible = False
    End With
    With Me.infa_sars2_RSV
        .BackColor = RSVinfasars2Color
        .ForeColor = whiteFont
        .Visible = False
    End With
    With Me.infb_sars2_RSV
        .BackColor = RSVinfbsars2Color
        .ForeColor = whiteFont
        .Visible = False
    End With
    With Me.infa_infb_sars2_RSV
        .BackColor = RSVinfainfbsars2Color
        .ForeColor = whiteFont
        .Visible = False
    End With

     Call OptimizeCode_End
End Sub
