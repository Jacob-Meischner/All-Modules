Attribute VB_Name = "D_Pos_To_Pull"
Sub Pos_To_Pull()

Call OptimizeCode_Begin

Dim pos2pullWS As Worksheet
Dim posDest As Range, posPT As Range
Dim rackWS As Long
'Dim namePos As Integer, leftName As String

Set pos2pullWS = Worksheets("Positives To Pull")

pos2pullWS.Range("A5:L102").Clear

For rackWS = 1 To 4

        Set posDest = pos2pullWS.Cells(Rows.Count, "A"). _
                         Offset(0, (rackWS - 1) * 3).End(xlUp).Offset(1, 0)

    For Each posPT In Worksheets("RACK " & rackWS).Range("C6:N13").Cells
    
        If posPT.Borders(xlDiagonalUp).LineStyle = xlContinuous And posPT.Borders(xlDiagonalUp).Weight = xlThick Then                              'if an indicator line exists on any RACK worksheet, display message box with line location and stop running the macro
            MsgBox ("An indicator line was found on: " & posPT.Worksheet.Name & vbNewLine & vbNewLine & "Remove indicator line to continue")
            Call OptimizeCode_End
            Exit Sub
        End If
            
        If posPT.Interior.Color = RGB(255, 0, 1) Then                     'if any negative control cells failed and colored red, then the macro will skip to the next worksheet, ignoring the RACK that failed.  NextIteration is shown next to ( Next n )
            With Range(posDest, posDest.Offset(5, 0))
                .Value = "QC Fail.  Don't Pull!"
                .Font.Bold = True
                .Offset(0, 1).Borders(xlEdgeRight).Weight = xlThick
            End With
            GoTo NextIteration
        End If
        If posPT.Interior.Color = RGB(255, 0, 2) Then                     'if positive control fails then display msgbox and exit sub
            MsgBox ("Postive Control Failed.")
            Call OptimizeCode_End
            Exit Sub
        End If
            
        If posPT.Interior.Color = RGB(255, 0, 0) Or posPT.Interior.Color = RGB(255, 0, 5) Or posPT.Borders.Color = RGB(0, 255, 0) Or posPT.Interior.Color = RGB(248, 0, 0) Then                   'regular positive
            With posDest
                .Value = posPT.Value
                .Interior.Color = posPT.Interior.Color
                .Font.Color = posPT.Font.Color
                .Borders.Weight = posPT.Borders.Weight
                .Borders.Color = posPT.Borders.Color
                .Offset(0, 2).Borders(xlEdgeRight).Weight = xlThick
                .Offset(0, 1).Value = Right(posPT.Parent.Cells(posPT.Row, "B").Value, 1) & _
                                            Left(posPT.Parent.Cells(5, posPT.Column).Value, 2)
                If posPT.Interior.Color = RGB(255, 0, 5) Then
                    With .Offset(0, 2)
                        .Value = "S-Neg"
                        .Font.Size = 14
                        .Font.Bold = True
                        .HorizontalAlignment = xlCenter
                        .VerticalAlignment = xlVAlignCenter
                    End With
                End If
            End With
            Set posDest = posDest.Offset(1, 0)
        End If
'        If posPT.Interior.Color = RGB(255, 0, 5) Then       'S-Neg Color
'            With posDest
'                .Value = posPT.Value
'                .Interior.Color = posPT.Interior.Color
'                .Font.Color = posPT.Font.Color
'                .Borders.Weight = posPT.Borders.Weight
'                .Borders.Color = posPT.Borders.Color
'                .Offset(0, 2).Borders(xlEdgeRight).Weight = xlThick
'                .Offset(0, 1).Value = Right(posPT.Parent.Cells(posPT.Row, "B").Value, 1) & _
'                                            Left(posPT.Parent.Cells(5, posPT.Column).Value, 2)
'                .Offset(0, 2).Value = "S-Neg"
'            End With
'            Set posDest = posDest.Offset(1, 0)
'        End If
        

    Next posPT
NextIteration: Next rackWS

        With pos2pullWS.Range("A5:A98, D5:D98, G5:G98, J5:J98")
            .WrapText = True
            .ColumnWidth = 30
            .RowHeight = 18
            .Font.Size = 14
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlVAlignCenter
        End With
    
        With pos2pullWS.Range("B4:B98, E4:E98, H4:H98, K4:K98")
            .ColumnWidth = 12
            .Font.Size = 16
            .Font.Bold = True
            .WrapText = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlVAlignCenter
        End With

Call OptimizeCode_End


End Sub
