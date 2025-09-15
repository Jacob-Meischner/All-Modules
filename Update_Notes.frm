VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Update_Notes 
   Caption         =   "RRM - Update Notes"
   ClientHeight    =   5595
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8850.001
   OleObjectBlob   =   "Update_Notes.frx":0000
   ShowModal       =   0   'False
End
Attribute VB_Name = "Update_Notes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Const fastEntry As String = "Quicky Entry Form"
Const removeSneg As String = "Removed S-Neg Option"
Const selectResultFile As String = "'Selected Result File' Button"
Const Re_Rack As String = "Rerack Result"
Const PCRcontamCheck As String = "PCR Contamination Check"

Private Sub Updates_ListBox_Click()
     If Updates_ListBox.Value = fastEntry Then
          With Selected_Update
               .Caption = fastEntry
          End With
          With Description_Label1
               .Caption = "Fill out all information for each 'RACK' worksheet + information for 'Reruns To Pull' worksheet."
          End With
          With Description_Label2
               .Caption = "Fill in 'Amplified by:' and 'Bead' information for 'RACK 1' and selected 'Fill Down' to apply the same text to 'RACK 2-4'."
          End With
          With Description_Label3
               .Caption = "Once everything has been filled in, click 'Submit Information' and all information will populate to their corresponding location."
          End With
          With Description_Label4
               .Caption = "If any text box is blank when 'Submit Information' is clicked, any existing information in the corresponding location will be cleared." & vbNewLine & vbNewLine & _
                              "  1. Hide Form - If selected, information will save if viewed again." & vbNewLine & vbNewLine & _
                              "  2. If closed ('X' in the right corner) no information will save if viewed again."
          End With
     ElseIf Updates_ListBox.Value = removeSneg Then
          With Selected_Update
               .Caption = removeSneg
          End With
          With Description_Label1
               .Caption = "The 'S-Neg' button has been removed and the regular 'Positive' button remains the same (background color = red, font color = white)."
          End With
          With Description_Label2
               .Caption = ""
          End With
          With Description_Label3
               .Caption = ""
          End With
          With Description_Label4
               .Caption = ""
          End With
     ElseIf Updates_ListBox.Value = selectResultFile Then
          With Selected_Update
               .Caption = selectResultFile
          End With
          With Description_Label1
               .Caption = "After clicking 'Import Patient Info' and saving the macro, use the 'Select Result File' button on 'RACK 1' to select the result file exported from Design and Analysis."
          End With
          With Description_Label2
               .Caption = "If the correct result file was selected, the results will be automatically applied to each patient."
          End With
          With Description_Label3
               .Caption = "After selecting the result file, if any information does not match up, then you will be prompted with troubleshooting tips to fix any discrepancies."
          End With
          With Description_Label4
               .Caption = "All results below MUST be manually checked/marked in the macro:" & vbNewLine & _
                              "  1. Positive/Negative QC's" & vbNewLine & _
                              "  2. DOC Clusters: All DOC's marked as clusters should be changed to positive" & vbNewLine & _
                              "  3. Reracks/Rejections"
          End With
     ElseIf Updates_ListBox.Value = Re_Rack Then
          With Selected_Update
               .Caption = Re_Rack
          End With
          With Description_Label1
               .Caption = "You will now be prompted to select a reason for reracking."
          End With
          With Description_Label2
               .Caption = "The options are:" & vbNewLine & "  1. Beads (rerack color + black font)" & vbNewLine & "  2. Other (rerack color + white font)"
          End With
          With Description_Label3
               .Caption = "If the reason is 'Beads' this will be shown on the 'Reruns To Pull' worksheet after clicking 'Generate Reruns'."
          End With
          With Description_Label4
               .Caption = ""
          End With
     ElseIf Updates_ListBox.Value = PCRcontamCheck Then
          With Selected_Update
               .Caption = PCRcontamCheck
          End With
          With Description_Label1
               .Caption = "Now, you MUST click 'View Full 384 Layout' before generating reruns." & vbNewLine & _
                              "  (TIP: If any positive result has black font, that means that the N gene or ORF gene has a ct >= 31)"
          End With
          With Description_Label2
               .Caption = "If using the 'Select Result File' button, viewing the 384 layout is very important for locating any positive results that need to be rerun due to possible PCR contamination."
          End With
          With Description_Label3
               .Caption = "Text has been added to certain results on this view:" & vbNewLine & "  1. N, S, ORF positives: 'Single Gene'" & vbNewLine & _
                              "  2. Positive Clusters: 'ct >= 31'" & vbNewLine & _
                              "  3. Positives: 'ct >= 31'" & vbNewLine & _
                              "  4. MS2 = 'MS2'"
          End With
          With Description_Label4
               .Caption = "If any red cell has:" & vbNewLine & "  1. 'ct >= 31' (and)" & vbNewLine & _
                              "  2. is touching a positive in another quadrant (and)" & vbNewLine & _
                              "  3. DOES NOT have blue borders" & vbNewLine & vbNewLine & _
                              "Then this result needs changed to a positive cluster to be rerun.  (Ask your lead for additional clarification)"
          End With
     End If
End Sub

Private Sub UserForm_Initialize()
     Call OptimizeCode_Begin
     
          Me.Top = Application.Top + (Application.UsableHeight / 1) - (Me.Height / 0.8)      'MOVE UP - Number goes towards 0
          Me.Left = Application.Left + (Application.UsableWidth / 1) - (Me.Width / 0.35)     'MOVE LEFT - Towards 0
          
Dim topicsArr As Variant

topicsArr = Array(fastEntry, removeSneg, selectResultFile, Re_Rack, PCRcontamCheck)

     Updates_ListBox.List = topicsArr
     With Selected_Update
          .Caption = ""
     End With
     
     Call OptimizeCode_End
End Sub
