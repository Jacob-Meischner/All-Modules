Attribute VB_Name = "F_Contamination_View"
Public Sub PCR_384_Layout()
     
     Call OptimizeCode_Begin
     
Dim ContamWS As Worksheet, rack1 As Worksheet, rack2 As Worksheet, rack3 As Worksheet, rack4 As Worksheet, wSheet As Worksheet, RR2Pull As Worksheet
Dim c As Range


Set ContamWS = ThisWorkbook.Worksheets("PCR Contamination Check")
Set rack1 = ThisWorkbook.Worksheets("RACK 1")
Set rack2 = ThisWorkbook.Worksheets("RACK 2")
Set rack3 = ThisWorkbook.Worksheets("RACK 3")
Set rack4 = ThisWorkbook.Worksheets("RACK 4")
Set RR2Pull = ThisWorkbook.Worksheets("Reruns To Pull")


rack1.Range("C6:N13").Copy
ContamWS.Range("A4:L11").PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
rack2.Range("C6:N13").Copy
ContamWS.Range("N4:Y11").PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
rack3.Range("C6:N13").Copy
ContamWS.Range("A13:L20").PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
rack4.Range("C6:N13").Copy
ContamWS.Range("N13:Y20").PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
     
     With ContamWS.Range("A1")
          .Select
     End With
     With rack1
          .Calculate
     End With
     With rack2
          .Calculate
     End With
     With rack3
          .Calculate
     End With
     With rack4
          .Calculate
     End With
     With RR2Pull.Range("N12:N13")
         .Calculate
     End With

With ContamWS
     .Range("A4").Value = "A1"
     .Range("B4").Value = "A2"
     .Range("N4").Value = "A1 / A13"
     .Range("O4").Value = "A2 / A14"
     .Range("A13").Value = "A1 / I1"
     .Range("B13").Value = "A2 / I2"
     .Range("N13").Value = "A1 / I13"
     .Range("O13").Value = "A2 / I14"
End With

For Each c In ContamWS.Range("A4:Y20").Cells
     If c.Interior.Color = posclusterColor Or (c.Interior.Color = normPosColor And c.Font.Color = blackFont) Then
          With c
               .Value = "ct >= 31"
          End With
     ElseIf (c.Interior.Color = ngeneColor Or c.Interior.Color = sgeneColor Or c.Interior.Color = orfgeneColor) Then
          With c
               .Value = "Single gene"
          End With
     ElseIf c.Interior.Color = ms2Color Then
          With c
               .Value = "MS2"
          End With
     End If
Next c

With ContamWS.Range("A4:L11,N4:Y11,A13:L20,N13:Y20")
    .RowHeight = 30.75
    .ColumnWidth = 8.43
    .HorizontalAlignment = xlHAlignCenter
    .VerticalAlignment = xlVAlignCenter
End With

     Call OptimizeCode_End
     
End Sub
Public Sub Clear_Contamination_View()
     Call OptimizeCode_Begin
     
Dim rr As Worksheet, contamView As Worksheet
Set rr = ThisWorkbook.Worksheets("Reruns To Pull")
Set contamView = ThisWorkbook.Sheets("PCR Contamination Check")

    With contamView.Range("A4:L11,N4:Y11,A13:L20,N13:Y20")
        .Clear
        .Interior.Color = xlNone
        .Borders.Weight = xlThin
    End With
With rr.Range("N12:N13")
    .Calculate
End With
     
     Call OptimizeCode_End
End Sub
