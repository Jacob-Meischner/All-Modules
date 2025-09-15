Attribute VB_Name = "C_RR_To_Pull"
Sub Generate_RR()

Call OptimizeCode_Begin

    Dim rr2pWS As Worksheet, PCRcontamWS As Worksheet, pcrColor1 As Range, pcrColor2 As Range, DUH As Variant
    Dim rrColor As Range, rrDest As Range
    Dim rackWS As Long, rrColors
    
     Set rr2pWS = ThisWorkbook.Sheets("Reruns To Pull")
     Set PCRcontamWS = ThisWorkbook.Sheets("PCR Contamination Check")
          Set pcrColor1 = PCRcontamWS.Range("A4")
          Set pcrColor2 = PCRcontamWS.Range("B4")
          
     rrColors = Array(CLng(ngeneColor), CLng(sgeneColor), _
                       CLng(orfgeneColor), CLng(ms2Color), _
                       CLng(analyitcalRecheckColor), CLng(posclusterColor), _
                       CLng(rerackColor))
     
     rr2pWS.Range("A5:L120").Clear
     
     With rr2pWS
          .Range("C:C,F:F,I:I,L:L").EntireColumn.Hidden = True
     End With

     
     If (pcrColor1.Interior.Color = whiteFont And pcrColor2.Interior.Color = whiteFont) Then        'if user has not used the pcr contamination worksheet, remind them
          PCRcontamWS.Select
          DUH = MsgBox("Review 'PCR Contamination' worksheet before continuing", vbCritical, "Quadrant Contamination Review")
          Call OptimizeCode_End
          Exit Sub
     End If
    
    For rackWS = 1 To 4
    
        Set rrDest = rr2pWS.Cells(Rows.Count, "A"). _
                         Offset(0, (rackWS - 1) * 3).End(xlUp).Offset(1, 0)
                         
        
        For Each rrColor In Worksheets("RACK " & rackWS).Range("C6:N13").Cells
        
            If rrColor.Borders(xlDiagonalUp).LineStyle = xlContinuous And rrColor.Borders(xlDiagonalUp).Weight = xlThick Then     'if an indicator line exists on any RACK worksheet, display message box with line location and stop running the macro
                MsgBox ("An indicator line was found on: " & rrColor.Worksheet.Name & vbNewLine & vbNewLine & "Remove indicator line to continue")
                rr2pWS.Range("A5:K100").Clear
                Call OptimizeCode_End
                Exit Sub
            End If
            
            If rrColor.Interior.Color = RGB(255, 0, 1) Then      'Negative QC Fail
                With Range(rrDest, rrDest.Offset(5, 0))
                    .Value = "QC Fail.  Don't Pull!"
                    .Font.Bold = True
                    .Offset(0, 1).Borders(xlEdgeRight).Weight = xlThick
                End With
                GoTo NextIteration
            End If
            If rrColor.Interior.Color = RGB(255, 0, 2) Then      'Positive QC Fail
                MsgBox ("Postive Control Failed.")
                    With rr2pWS.Range("A5:A11")
                         .Value = "Positive QC Fail!!!!!!!!!!"
                    End With
                    Call OptimizeCode_End
                Exit Sub
            End If
                    'if patient result is PosCluster, N, S, ORF, MS2, AnalyitcalRecheck, or Rerack then pull patients
          If Not IsError(Application.Match(rrColor.Interior.Color, rrColors, 0)) Then
               
               With rrDest
                   .Value = rrColor.Value
                   .Interior.Color = rrColor.Interior.Color
                   .Borders.Color = rrColor.Borders.Color
                   .Borders.Weight = rrColor.Borders.Weight
                   .Font.Color = rrColor.Font.Color
                   .Offset(0, 1).Borders(xlEdgeRight).Weight = xlThick
                   .Offset(0, 1).Value = Right(rrColor.Parent.Cells(rrColor.Row, "B").Value, 1) & _
                                               Left(rrColor.Parent.Cells(5, rrColor.Column).Value, 2)
               End With
               If rrColor.Borders.Color = RGB(0, 0, 192) Then         'if that patient has blue borders, then cross out
                    With rrDest
                         .Font.Strikethrough = True
                         .Offset(0, 1).Font.Strikethrough = True
                    End With
               End If
               If rrColor.Interior.Color = rerackColor Then      'if rerack color
                    If rrColor.Font.Color = blackFont Then       'if rerack has black font (re-racked for beads)
                         If rackWS = 1 Then                      'if ws = RACK 1 then unhide extra column (column C)
                              With rr2pWS
                                   .Range("C:C").EntireColumn.Hidden = False
                                   With rrDest.Offset(0, 2)
                                        .Value = "Beads"
                                        .ColumnWidth = 12        'must apply formatting here
                                        .Font.Size = 16
                                        .Font.Bold = True
                                        .WrapText = True
                                        .HorizontalAlignment = xlCenter
                                        .VerticalAlignment = xlVAlignCenter
                                   End With
                              End With
                         ElseIf rackWS = 2 Then                  'if ws = RACK 2 then unhide extra column (column F)
                              With rr2pWS
                                   .Range("F:F").EntireColumn.Hidden = False
                                   With rrDest.Offset(0, 2)
                                        .Value = "Beads"
                                        .ColumnWidth = 12        'must apply formatting here
                                        .Font.Size = 16
                                        .Font.Bold = True
                                        .WrapText = True
                                        .HorizontalAlignment = xlCenter
                                        .VerticalAlignment = xlVAlignCenter
                                   End With
                              End With
                         ElseIf rackWS = 3 Then                  'if ws = RACK 3 then unhide extra column (column I)
                              With rr2pWS
                                   .Range("I:I").EntireColumn.Hidden = False
                                   With rrDest.Offset(0, 2)
                                        .Value = "Beads"
                                        .ColumnWidth = 12        'must apply formatting here
                                        .Font.Size = 16
                                        .Font.Bold = True
                                        .WrapText = True
                                        .HorizontalAlignment = xlCenter
                                        .VerticalAlignment = xlVAlignCenter
                                   End With
                              End With
                         ElseIf rackWS = 4 Then                  'if ws = RACK 4 then unhide extra column (column L)
                              With rr2pWS
                                   .Range("L:L").EntireColumn.Hidden = False
                                   With rrDest.Offset(0, 2)
                                        .Value = "Beads"
                                        .ColumnWidth = 12        'must apply formatting here
                                        .Font.Size = 16
                                        .Font.Bold = True
                                        .WrapText = True
                                        .HorizontalAlignment = xlCenter
                                        .VerticalAlignment = xlVAlignCenter
                                   End With
                              End With
                         End If
                    End If
               End If
               Set rrDest = rrDest.Offset(1, 0)
               
          End If
                    'if patient result is postive or negative AND have blue borders - then pull those + cross out
          If (rrColor.Interior.Color = RGB(255, 0, 0) Or rrColor.Interior.Color = RGB(255, 255, 255)) And rrColor.Borders.Color = RGB(0, 0, 192) Then

               With rrDest
                   .Value = rrColor.Value
                   .Interior.Color = rrColor.Interior.Color
                   .Borders.Color = rrColor.Borders.Color
                   .Font.Color = rrColor.Font.Color
                   .Borders.Weight = rrColor.Borders.Weight
                   .Offset(0, 1).Borders(xlEdgeRight).Weight = xlThick
                   .Offset(0, 1).Value = Right(rrColor.Parent.Cells(rrColor.Row, "B").Value, 1) & _
                                               Left(rrColor.Parent.Cells(5, rrColor.Column).Value, 2)
                   .Font.Strikethrough = True
                   .Offset(0, 1).Font.Strikethrough = True
               End With
               Set rrDest = rrDest.Offset(1, 0)

          End If
        Next rrColor
            
NextIteration:    Next rackWS
    
        With rr2pWS.Range("A5:A98, D5:D98, G5:G98, J5:J98")
            .WrapText = True
            .ColumnWidth = 30
            .RowHeight = 18
            .Font.Size = 14
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlVAlignCenter
        End With
                
        With rr2pWS.Range("B4:B98, E4:E98, H4:H98, K4:K98")
            .ColumnWidth = 12
            .Font.Size = 16
            .Font.Bold = True
            .WrapText = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlVAlignCenter
        End With
        
Call OptimizeCode_End


End Sub

