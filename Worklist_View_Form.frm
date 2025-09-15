VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Worklist_View_Form 
   Caption         =   "UserForm1"
   ClientHeight    =   7050
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8520.001
   OleObjectBlob   =   "Worklist_View_Form.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Worklist_View_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub LB_AccNum_Click()

Call OptimizeCode_Begin

Dim wVBlastrow As Long, wVlastColumn As Long, wVAccSearchRng As Range
Dim wVaccMatch As Variant
Dim resultSearchRng As Range, ResultVal As Range
Dim minCqHeader As Range, wVTargetName As Range
Dim i As Long, targetLBitem As Range
Dim pathListCheck As Variant, amrListCheck As Variant
Dim DetectedPathTargets As Variant, DetectedPathCount As Long

Dim pathArr As Variant, amrArr As Variant

     pathArr = Array(Aci_bau.Value, Ana_prev.Value, Bact_frag.Value, Bact_vulg.Value, Can_albi.Value, Cit_fre.Value, Clost_perf.Value, Clost_sept.Value, Coryn_str.Value, Entero_aero.Value, Entero_cloac.Value, _
                              E_faecalis.Value, E_faecium.Value, E_coli.Value, F_magna.Value, Kleb_oxy.Value, Kleb_pneu.Value, _
                              Pept_asa.Value, Pept_ana.Value, Prev_bivia.Value, Prev_loe.Value, Pro_mir.Value, Pro_vul.Value, Pseud_aer.Value, Sal_M.Value, Sal_N.Value, Serr_marc.Value, _
                              Staph_aur.Value, Staph_epid.Value, Staph_haem.Value, Staph_lugd.Value, Staph_sapro.Value, Strep_agalac.Value, Strep_pneu.Value, Strep_pyo.Value, Path_Xeno.Value)
                              
     amrArr = Array(ACC.Value, ampC.Value, BILlatCMY.Value, CTXpool.Value, dfrA5A1.Value, DHA.Value, FOX.Value, GES.Value, IMPpool.Value, KPC.Value, mcr1.Value, mecA.Value, moxCMY.Value, _
                              nfsA.Value, OXApool.Value, OXA1.Value, PER12.Value, QnrASB.Value, SHV.Value, Sul12.Value, TEM.Value, tetBMS.Value, vanA12B.Value, VEB.Value, VIM.Value, AMR_Xeno.Value)


     With WorklistView
          wVBlastrow = .Cells(.Rows.Count, "B").End(xlUp).Row
          wVlastColumn = .Cells(3, .Columns.Count).End(xlToLeft).Column
          Set wVAccSearchRng = .Range("B1:B" & wVBlastrow)
     End With

     DetectedPathCount = 1
     ReDim DetectedPathTargets(1 To 37) As String
     
     If LB_AccNum.Value <> vbNullString Then      'if an item in the accessioning listbox is selected then
          wVaccMatch = Application.Match(LB_AccNum.Value, wVAccSearchRng, 0)         'find same accession on worklist view WS
          If Not IsError(wVaccMatch) Then
          Set resultSearchRng = WorklistView.Range(WorklistView.Cells(wVaccMatch, 3), WorklistView.Cells(wVaccMatch, wVlastColumn)).Offset(0, 2)   'if accesion is found, then loop through all the columns in the match row (column count coming from headers)
               For Each ResultVal In resultSearchRng.Cells
                    If IsNumeric(ResultVal) = True Then          'if the result is a numerical value then
                         Set minCqHeader = WorklistView.Cells(4, ResultVal.Column)
                         If minCqHeader.Value = "Min Cq" Then               'make sure minCq is the header - need to check because target name will be directly above Min Cq header
                              Set wVTargetName = WorklistView.Cells(3, ResultVal.Column)       'set target name
                              pathListCheck = Application.Match(wVTargetName, pathArr, 0)       'check if the target name is in the pathogen list on OAdataWS
                              If Not IsError(pathListCheck) Then                                                   'if it is then add target to the array to populate to detected listbox
                                   DetectedPathTargets(DetectedPathCount) = wVTargetName.Value
                                   DetectedPathCount = DetectedPathCount + 1
                              End If
                         Else
                              GoTo nextRV
                         End If
                    End If
nextRV:   Next ResultVal
          End If
     End If
     
     If DetectedPathCount > 1 Then
          ReDim Preserve DetectedPathTargets(1 To DetectedPathCount - 1)
          With LB_Targets
               .List = DetectedPathTargets
          End With
     Else
          With LB_Targets
              .Clear
          End With
     End If

Call OptimizeCode_End
End Sub
Private Sub UserForm_Initialize()

Call OptimizeCode_Begin

     Me.Top = Application.Top + (Application.UsableHeight / 1) - (Me.Height / 1.35)         'loads userform to left side of screen where excel is located - MOVE LEFT - Number goes towards 0
     Me.Left = Application.Left + (Application.UsableWidth / 1) - (Me.Width / 0.85)     'adjusting me.height & me.width manipulates height + width. - MOVE LEFT - Towards 0
    
     Dim AccNumArr As Variant, accNumCount As Long
     Dim AccNumRange As Range

     ReDim AccNumArr(1 To 300) As Variant

     With WorklistView
          lastRow = .Cells(.Rows.Count, "B").End(xlUp).Row
          Set AccNumRange = .Range("B5:B" & lastRow)
     End With
     
     If lastRow <= 4 Then
     
     Else
          AccNumArr = AccNumRange.Value
          With LB_AccNum
               .List = AccNumArr
          End With
     End If

     
     
'          With LB_Targets
'               .List = TargetRange.Value
'          End With

Call OptimizeCode_End

End Sub
