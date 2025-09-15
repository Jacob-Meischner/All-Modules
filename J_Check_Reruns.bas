Attribute VB_Name = "J_Check_Reruns"
Function checkRerunFor(totalTests As String) As Boolean

Dim Counter As Long, checkTotalTests As String

     For Counter = 1 To Len(totalTests)
          checkTotalTests = Mid(totalTests, Counter, 1)    'should detected if a patient has been already marked to be rerun for both Pathogens & AMR
          If checkTotalTests = "&" Then
               checkRerunFor = False
          Else
               checkRerunFor = True
          End If
     Next Counter
     
End Function

Function rerunAccNum(accNum As String, Targ As String, xenoResult As Variant)

'     Call OptimizeCode_Begin

Dim controlsArr As Variant, controlMatch As Variant
          'CHECK IF ACCNUM IS ANY CONTROLS - IF IT IS THEN EXIT FUNCTION - DON'T WANT CONTROLS TO POPULATE ON RERUNS TO PULL
     controlsArr = Array(pathPTC, pathPEC, pathNTC, pathNEC, amrPTC, amrPEC, amrNTC, amrNEC)
     controlMatch = Application.Match(accNum, controlsArr, 0)
     
     If Not IsError(controlMatch) Then
          Exit Function
     Else
          
     End If

Dim OAplate As String, pathogenArr As Variant, amrArr As Variant
Dim pathMatch As Variant, amrMatch As Variant
Dim dupPT As Variant, dupSearchRng As Range, combineRNG As Range, rackPos As String
Dim FindFullID As Range, Rerun2PullLastRow As Long, Rerun2PullDest As Range, RerunForCheck As Boolean


     pathogenArr = Array(Aci_bau.Value, Ana_prev.Value, Bact_frag.Value, Bact_vulg.Value, Can_albi.Value, Cit_fre.Value, Clost_perf.Value, Clost_sept.Value, Coryn_str.Value, Entero_aero.Value, Entero_cloac.Value, _
                                   E_faecalis.Value, E_faecium.Value, E_coli.Value, F_magna.Value, Kleb_oxy.Value, Kleb_pneu.Value, Pept_asa.Value, Pept_ana.Value, Prev_bivia.Value, Prev_loe.Value, Pro_mir.Value, _
                                   Pro_vul.Value, Pseud_aer.Value, Sal_M.Value, Sal_N.Value, Serr_marc.Value, Staph_aur.Value, Staph_epid.Value, Staph_haem.Value, Staph_lugd.Value, Staph_sapro.Value, Strep_agalac.Value, _
                                   Strep_pneu.Value, Strep_pyo.Value, Path_Xeno.Value)
                                   
     amrArr = Array(ACC.Value, ampC.Value, BILlatCMY.Value, CTXpool.Value, dfrA5A1.Value, DHA.Value, FOX.Value, GES.Value, IMPpool.Value, KPC.Value, mcr1.Value, mecA.Value, moxCMY.Value, nfsA.Value, OXApool.Value, _
                         OXA1.Value, PER12.Value, QnrASB.Value, SHV.Value, Sul12.Value, TEM.Value, tetBMS.Value, vanA12B.Value, VEB.Value, VIM.Value, AMR_Xeno.Value)
                         
     pathMatch = Application.Match(Targ, pathogenArr, 0)
     amrMatch = Application.Match(Targ, amrArr, 0)
     
     If Not IsError(pathMatch) Then
          OAplate = "Pathogen"
     ElseIf Not IsError(amrMatch) Then
          OAplate = "AMR"
     End If

     Set FindFullID = importInfoWS.Range("B12:B59").Find(accNum, LookIn:=xlValues, lookAt:=xlPart)
     If Not (FindFullID Is Nothing) Then          'if accession number is found on Import Patient Information WS then
          rackPos = Trim(FindFullID.Offset(0, -1).Value)
          With PullReruns
               Rerun2PullLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
               Set dupSearchRng = PullReruns.Range("A1:A" & Rerun2PullLastRow)        'range to search for duplicates on reruns to pull - need to know if col C should have both Path & AMR
               Set Rerun2PullDest = .Range("A" & Rerun2PullLastRow).Offset(1, 0)
          End With
                    'first run reruns

          dupPT = Application.Match(FindFullID.Value, dupSearchRng, 0)          'see if patient already exists on Reruns To Pull WS
               If Not IsError(dupPT) Then                                          'if duplicate is found on reruns to pull then
                    Set combineRNG = PullReruns.Cells(dupPT, 3)            'check the value in col C for accession number
                    RerunForCheck = checkRerunFor(combineRNG.Value)   'check if a patient has been already marked to be rerun for both Pathogens & AMR then exit sub, else continue
     
                    If (RerunForCheck = True And combineRNG <> OAplate) Then         'if current col C value <> OAplate
                         If (combineRNG.Interior.Color = RGB(255, 255, 0) And IsNumeric(xenoResult) = True) Or (combineRNG.Interior.Color = RGB(0, 255, 0) And IsNumeric(xenoResult) = False) Then        'if current color = yellow but new result = detected then place new patient entry on reruns to pull worksheet
                                   With Rerun2PullDest
                                        .Value = FindFullID.Value
                                        .Borders.Weight = FindFullID.Borders.Weight
                                        .Borders.Color = FindFullID.Borders.Color
                                   End With
                                   With Rerun2PullDest.Offset(0, 1)
                                        .Value = rackPos
                                   End With
                                   With Rerun2PullDest.Offset(0, 2)
                                        .Value = OAplate
                                        .Borders.Weight = FindFullID.Borders.Weight
                                        .Borders.Color = FindFullID.Borders.Color
                                        If IsNumeric(xenoResult) = False Then
                                             .Interior.Color = RGB(255, 255, 0)
                                        Else
                                             .Interior.Color = RGB(0, 255, 0)
                                        End If
                                   End With
                         Else
                              With combineRNG
                                   .Value = combineRNG.Value & " & " & OAplate    'Combined Path & AMR in Col C of Reruns To Pull
                                   .Borders.Weight = FindFullID.Borders.Weight
                                   .Borders.Color = FindFullID.Borders.Color
                              End With
                         End If
                    Else
                         MsgBox "Patient: " & accNum & " is already marked to be rerun for this test.  See 'Reruns To Pull worksheet'.", vbCritical
                         Exit Function
                    End If
               Else
                    With Rerun2PullDest
                         .Value = FindFullID.Value
                         .Borders.Weight = FindFullID.Borders.Weight
                         .Borders.Color = FindFullID.Borders.Color
                    End With
                    With Rerun2PullDest.Offset(0, 1)
                         .Value = rackPos
                    End With
                    With Rerun2PullDest.Offset(0, 2)
                         .Value = OAplate
                         .Borders.Weight = FindFullID.Borders.Weight
                         .Borders.Color = FindFullID.Borders.Color
                         If IsNumeric(xenoResult) = False Then
                              .Interior.Color = RGB(255, 255, 0)
                         Else
                              .Interior.Color = RGB(0, 255, 0)
                         End If
                    End With
               End If
     Else
          MsgBox ("Patient name: " & accNum & " was not found on 'Import Patient Information' Worksheet." & vbNewLine & vbNewLine)
          Exit Function
     End If
    
Dim postRerunlastRow As Long

     With PullReruns
          postRerunlastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
          
          With .Range("A9:A" & postRerunlastRow, "C9:C" & postRerunlastRow)
                .ColumnWidth = 30
                .Font.Size = 14
                .WrapText = True
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlVAlignCenter
           End With
           With .Range("B9:B" & postRerunlastRow)
                .Font.Size = 14
                .Font.Bold = True
                .ColumnWidth = 12
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlVAlignCenter
           End With
     End With
    
     With PullReruns
          .Sort.SortFields.Clear
          .Sort.SortFields.Add2 Key:=Range("B9:B" & postRerunlastRow), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
     End With
     With PullReruns.Sort
          .SetRange Range("A8:C" & postRerunlastRow)
          .Header = xlYes
          .MatchCase = False
          .Orientation = xlTopToBottom
          .SortMethod = xlPinYin
          .Apply
     End With

     
'     Call OptimizeCode_End
          
End Function
