Attribute VB_Name = "L_Wound_Export_Reruns"
Sub Wound_Export_Normal_Reruns()

     Call OptimizeCode_Begin

Dim RerunsToPull As Worksheet, FungalRRSheet As Worksheet, ExportCol As Variant, col As Variant
Dim RRSheetTargetLastRow As Long, RRSheetSearchRng As Range, RRSheetDest As Range, ThinBorders As Range
Dim RackNumber As String, RackDate As String, Rerun As Range, RRSheetALastRow As Long

     Set RerunsToPull = ThisWorkbook.Sheets("Reruns To Pull")
     Set FungalRRSheet = Workbooks(rrFileName).Sheets(1)
    
     With FungalRRSheet
          RRSheetTargetLastRow = .Cells(.Rows.Count, "B").End(xlUp).Row
          RRSheetALastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
     End With

     ExportCol = Array("A")
    
     Set RRSheetDest = FungalRRSheet.Range("B" & RRSheetTargetLastRow).Offset(1, -1) 'First value will goto rr sheet Column A - setting destination range off of column B last row
    
               For Each col In ExportCol
                   
                   RackNumber = RerunsToPull.Cells(8, col)
                   RackDate = Left(RerunsToPull.Cells(2, col).Value, (InStr(RerunsToPull.Cells(2, col).Value, "  ")) - 1) 'Trims DATE  TIME value in A2
                       
                    If IsEmpty(RerunsToPull.Cells(9, col)) = False Then
                        With RRSheetDest
                            .Value = CStr(RackDate & " " & RackNumber)
                            .Interior.Color = RGB(0, 0, 0)
                            .Font.Color = RGB(255, 255, 255)
                        End With
                    Else
                        GoTo NextColumn
                    End If
                         Set RRSheetDest = RRSheetDest.Offset(1, 0)
                           
                    For Each Rerun In RerunsToPull.Range(RerunsToPull.Cells(9, col), RerunsToPull.Cells(Rows.Count, col).End(xlUp)).Cells
                         If Rerun.Borders.Weight = xlThin Then
                              With RRSheetDest
                                   .Value = Rerun.Value
                              End With
                              With RRSheetDest.Offset(0, 1)
                                  .Value = Rerun.Offset(0, 2).Value
                                  .Interior.Color = Rerun.Offset(0, 2).Interior.Color
                              End With
                              If RRSheetDest.Offset(0, 1).Interior.Color = RGB(255, 255, 0) Then
                                   With RRSheetDest.Offset(0, 2)
                                        .Value = "Invalid"
                                   End With
                              ElseIf RRSheetDest.Offset(0, 1).Interior.Color = RGB(0, 255, 0) Then
                                   With RRSheetDest.Offset(0, 2)
                                        .Value = "Valid"
                                   End With
                              End If
                                Set RRSheetDest = RRSheetDest.Offset(1, 0)
                         Else
                              
                         End If
                    Next Rerun
    
NextColumn:    Next col
    
          With FungalRRSheet.Range("A:M")
               .ColumnWidth = 25
               .Font.Size = 12
               .WrapText = True
               .HorizontalAlignment = xlCenter
               .VerticalAlignment = xlVAlignCenter
          End With
    
     Call OptimizeCode_End
End Sub

Sub Wound_Bordered_Reruns()

    Call OptimizeCode_Begin

Dim RR2Pull As Worksheet, UTIRerunWS As Worksheet, BorderedExportCol As Variant, BorderedRRCol As Variant, BorderedPatient As Range
Dim UTIRerunWSPatientRngLastRow As Long, FungalRRSheetSearchRng As Range, RackDate2 As String, RackNumber2 As String, FinalTargetDestination As Range
Dim PatientNameMatch As Variant
Dim OATest As Range, InterpRNG As Range, RackInfo As Range

     Set RR2Pull = ThisWorkbook.Sheets("Reruns To Pull")
     Set UTIRerunWS = Workbooks(rrFileName).Worksheets("Sheet1")

     With UTIRerunWS
          UTIRerunWSPatientRngLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
     End With

     Set FungalRRSheetSearchRng = UTIRerunWS.Range("A1:A" & UTIRerunWSPatientRngLastRow)
    
     BorderedExportCol = Array("A")
       
          For Each BorderedRRCol In BorderedExportCol
                         'get rack information
               RackNumber2 = RR2Pull.Cells(8, BorderedRRCol)
               RackDate2 = Left(RR2Pull.Cells(2, BorderedRRCol).Value, (InStr(RR2Pull.Cells(2, BorderedRRCol).Value, "  ")) - 1)
             
               For Each BorderedPatient In RR2Pull.Range(RR2Pull.Cells(9, BorderedRRCol), RR2Pull.Cells(Rows.Count, BorderedRRCol).End(xlUp)).Cells
                    If BorderedPatient.Borders.Color = RGB(230, 0, 0) Then
                         PatientNameMatch = Application.Match(BorderedPatient.Value, FungalRRSheetSearchRng, 0) 'find patientID match in Column A - The ID's will always be placed in Column A
                         If Not IsError(PatientNameMatch) Then
     
                              Set FinalTargetDestination = UTIRerunWS.Cells(PatientNameMatch, Columns.Count).End(xlToLeft).Offset(0, 1)
                              Set OATest = FinalTargetDestination.Offset(0, 1)
                              Set InterpRNG = FinalTargetDestination.Offset(0, 2)
                              Set RackInfo = FinalTargetDestination.Offset(0, 3)
                             
                              With FinalTargetDestination                        'Patient Information
                                   .Value = BorderedPatient.Value
                                   .Interior.Color = BorderedPatient.Interior.Color
                                   .Borders.Weight = BorderedPatient.Borders.Weight
                                   .Borders.Color = BorderedPatient.Borders.Color
                                   .Font.Color = BorderedPatient.Font.Color
                              End With
                              With OATest                                            'OpenArray Test
                                   .Value = BorderedPatient.Offset(0, 2).Value
                                   .Interior.Color = BorderedPatient.Offset(0, 2).Interior.Color
                                   .Font.Color = BorderedPatient.Offset(0, 2).Font.Color
                              End With
                              With InterpRNG
                                   If OATest.Interior.Color = RGB(255, 255, 0) Then
                                        .Value = "Invalid"
                                        .Font.Color = RGB(0, 0, 0)
                                   ElseIf OATest.Interior.Color = RGB(0, 255, 0) Then
                                        .Value = "Valid"
                                        .Font.Color = RGB(0, 0, 0)
                                   End If
                              End With
                              With RackInfo
                                   .Value = RackDate2 & " " & RackNumber2
                                   .Interior.Color = RGB(0, 0, 0)
                                   .Font.Color = RGB(255, 255, 255)
                              End With
                              Set FinalTargetDestination = FinalTargetDestination.Offset(0, 1)
                         End If
                    End If
               Next BorderedPatient
         Next BorderedRRCol
    
          With UTIRerunWS.Range("A:M")        'UTIRERUNWS IS SET TO WORKBOOKS.OPEN  ADD IN Open Workbook Module to Open/Close rerun sheet
              .ColumnWidth = 20
              .Font.Size = 12
              .WrapText = True
              .HorizontalAlignment = xlCenter
              .VerticalAlignment = xlVAlignCenter
          End With
          
    Call OptimizeCode_End

End Sub
