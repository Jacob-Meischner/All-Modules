Attribute VB_Name = "FF_CheckForReruns"
Public Sub RerunCheck()
     
'     Call OptimizeCode_Begin

Dim importedPT As Range, importedPTlastRow As Long
Dim ptID As Range, onlyAcc As Long
Dim pathArr As Variant, pathMatch As Variant, amrArr As Variant, amrMatch As Variant, targetCheck As Range
Dim tbl As ListObject, snRNG As Range, filteredRng As Range, uniqueSN As Variant, serialNum As Variant, borderRNG As Range

                                   'Range Constants
     pathArr = Array(Aci_bau.Value, Ana_prev.Value, Bact_frag.Value, Bact_vulg.Value, Can_albi.Value, Cit_fre.Value, Clost_perf.Value, Clost_sept.Value, Coryn_str.Value, Entero_aero.Value, Entero_cloac.Value, _
                              E_faecalis.Value, E_faecium.Value, E_coli.Value, F_magna.Value, Kleb_oxy.Value, Kleb_pneu.Value, _
                              Pept_asa.Value, Pept_ana.Value, Prev_bivia.Value, Prev_loe.Value, Pro_mir.Value, Pro_vul.Value, Pseud_aer.Value, Sal_M.Value, Sal_N.Value, Serr_marc.Value, _
                              Staph_aur.Value, Staph_epid.Value, Staph_haem.Value, Staph_lugd.Value, Staph_sapro.Value, Strep_agalac.Value, Strep_pneu.Value, Strep_pyo.Value, Path_Xeno.Value)
                              
     amrArr = Array(ACC.Value, ampC.Value, BILlatCMY.Value, CTXpool.Value, dfrA5A1.Value, DHA.Value, FOX.Value, GES.Value, IMPpool.Value, KPC.Value, mcr1.Value, mecA.Value, moxCMY.Value, _
                              nfsA.Value, OXApool.Value, OXA1.Value, PER12.Value, QnrASB.Value, SHV.Value, Sul12.Value, TEM.Value, tetBMS.Value, vanA12B.Value, VEB.Value, VIM.Value, AMR_Xeno.Value)
                              
     With importInfoWS
          importedPTlastRow = .Cells(.Rows.Count, "B").End(xlUp).Row
          Set importedPT = .Range("B12:B" & importedPTlastRow)
     End With

     Set tbl = OAdataWS.ListObjects("Table1")
          tbl.AutoFilter.ShowAllData                             'unfilter data in case it's being filtered
     Set snRNG = tbl.ListColumns(10).DataBodyRange.SpecialCells(xlCellTypeVisible)   'set range = all values in col 10 of table (Serial Number)
          uniqueSN = snRNG
          uniqueSN = getUniques(uniqueSN)                             'get only unique serial numbers
     
     For Each ptID In importedPT.Cells                 'for each patient on import patient information
          If ptID.Borders.Weight = xlThick Then        'if patient has thick borders
               onlyAcc = Split(ptID.Value, Chr(10))(1)      'set accession number = onlyAcc
               For Each serialNum In uniqueSN               'for each serial number in uniqueSn array
                    tbl.Range.AutoFilter Field:=10, Criteria1:=serialNum   'filter table on OAdataWS by this serial number
                    Set filteredRng = tbl.ListColumns(1).DataBodyRange.Offset(-1, 0).SpecialCells(xlCellTypeVisible).Find(onlyAcc, LookIn:=xlValues)  'set search range = filtered tbl range, offset(-1,0) to capture entire search range in case onlyAcc is found as the first tbl entry
                         If Not (filteredRng Is Nothing) Then                        'if accession number is found in table
                              Set targetCheck = filteredRng.Offset(0, 1)        'check what target this accession is for
                              pathMatch = Application.Match(targetCheck.Value, pathArr, 0)
                              amrMatch = Application.Match(targetCheck.Value, amrArr, 0)
                                   If Not IsError(pathMatch) Then
                                        Set borderRNG = OAdataWS.Range(filteredRng, filteredRng.Offset(107, 0))     'Pathogens - ((36 * 3) - 1)    ((total targets * replicates) - filteredRng)
                                        With borderRNG
                                             .Borders.Weight = xlThick
                                             .Borders.Color = RGB(230, 0, 0)
                                        End With
                                   ElseIf Not IsError(amrMatch) Then
                                        Set borderRNG = OAdataWS.Range(filteredRng, filteredRng.Offset(77, 0))     'AMR - ((26 * 3) - 1)       ((total targets * replicates) - filteredRng)
                                        With borderRNG
                                             .Borders.Weight = xlThick
                                             .Borders.Color = RGB(230, 0, 0)
                                        End With
                                   End If
                         Else
'                              MsgBox "Patient was not found on OpenArray Raw Data worksheet." & vbNewLine & "Accession Number: " & onlyAcc & vbNewLine & "for patient: " & ptID.Value & " (" & Trim(ptID.Offset(0, -1).Value) & ")"
                         End If
               Next serialNum
          End If
     Next ptID
     
     tbl.AutoFilter.ShowAllData         'unfilter table again
     
'     Call OptimizeCode_End
End Sub
