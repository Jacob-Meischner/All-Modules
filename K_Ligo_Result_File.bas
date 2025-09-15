Attribute VB_Name = "K_Ligo_Result_File"
Sub Create_Ligo_Exports_File()
     'DATE ADDED - 3/14/22
     
Call OptimizeCode_Begin

Dim OAdataDlastRow As Long, i As Long, j As Long
Dim oaDataaccNum As Range, oaDatatargName As Range, oaDataMinCq As Range, oaDataFullQuant As Range, oaDataInf As Range, oaDataSemiQuant As Range
Dim combinedRNG As Variant, destRng As Range, ligoWSdlastRow As Long
Dim dataTBL As ListObject

     With OAdataWS
          OAdataDlastRow = .Cells(.Rows.Count, "D").End(xlUp).Row
          Set dataTBL = .ListObjects("Table1")
     End With
          
          dataTBL.AutoFilter.ShowAllData
          
     With LigoExpWS
          .Range("A1:U6000").Clear
          .Range("A1").Value = "Well"
          .Range("B1").Value = "Wound"
          .Range("D1").Value = "Sample"
          .Range("E1").Value = "Target"
          .Range("M1").Value = "Min Cq"
          .Range("R1").Value = "Full Quantitative Result"
          .Range("S1").Value = "Infection %"
          .Range("T1").Value = "Semi Quantitative Result"
          ligoWSdlastRow = .Cells(.Rows.Count, "D").End(xlUp).Row
     End With
     
     Set destRng = LigoExpWS.Range("D" & ligoWSdlastRow).Offset(1, 0)
     
     ReDim combinedRNG(1 To 6)

     For i = 11 To OAdataDlastRow Step 3
          Set oaDataaccNum = OAdataWS.Cells(i, 4)
          Set oaDatatargName = OAdataWS.Cells(i, 5)
          Set oaDataMinCq = OAdataWS.Cells(i, 10)
          Set oaDataFullQuant = OAdataWS.Cells(i, 11)
          Set oaDataInf = OAdataWS.Cells(i, 12)
          Set oaDataSemiQuant = OAdataWS.Cells(i, 14)
          
          combinedRNG = Array(oaDataaccNum.Value, oaDatatargName.Value, oaDataMinCq.Value, oaDataFullQuant.Value, oaDataInf.Value, oaDataSemiQuant.Value)
          
          For j = LBound(combinedRNG, 1) To UBound(combinedRNG, 1)
               If Not IsEmpty(combinedRNG(j)) Then
                    With destRng
                         .Value = combinedRNG(j)
                    End With
               Else
                    'do nothing
               End If
               
               If destRng.Column = 5 Then              'target column - E
                    Set destRng = destRng.Offset(0, 8)      'Min Cq col - M
               ElseIf destRng.Column = 13 Then
                    Set destRng = destRng.Offset(0, 5)
               ElseIf destRng.Column = 20 Then
                    Set destRng = destRng.Offset(1, -16)     'Infection % col - O
               Else
                    Set destRng = destRng.Offset(0, 1)
               End If
          Next j
     Next i

Dim postImplastRow As Long

With LigoExpWS
     postImplastRow = .Cells(.Rows.Count, "D").End(xlUp).Row
End With

     With LigoExpWS
          With .Range("M2:M" & postImplastRow)
               .NumberFormat = "0.000"       '3 decimal places formatting to ranges
          End With
          With .Range("R2:R" & postImplastRow)
               .NumberFormat = "0.00E+00"    'scientific notation formatting
          End With
          With .Range("S2:S" & postImplastRow)
               .NumberFormat = "0.00%"       'percent formatting
          End With
          .Range("A:T").Columns.AutoFit
     End With
     
     'CHECK IF DRIVE IS CONNECTED, IF IT IS THEN SAVE DUPLICATE RESULT FILE AND MOVE TO ANALYSIS RESULTS PATH
     
     Call checkConnectedDrive("X") 'check if X drive is connected - if is connected, then isExit = false, else isExit = True
     
     If isExit = False Then   'drive is connected
     Else                     'drive is disconnected, exit sub - msgbox coming from checkConnectedDrive
          Exit Sub
     End If
     
Dim SaveDuplicateFile As String, UTIFSO As Object, DupSourceLoc As String, DestinationLoc As String, FileNameConstant As String
Dim RNB6 As String, SplB5 As String

     SplB5 = Format(Left(importInfoWS.Range("B5").Value, 10), "YYYYMMDD")  'date/time
     RNB6 = importInfoWS.Range("B6").Value                                 'rack number

     If IsEmpty(SplB5) = False Then
         FileNameConstant = (Format(Now, "YYYYMMDD")) & "_Wound_" & SplB5 & "_" & RNB6
     Else
         FileNameConstant = (Format(Now, "YYYYMMDD")) & "_Wound_*RackDate*_*RackNumber*"
     End If
     
LigoExpWS.Copy
With ActiveWorkbook             'intially save in duplicate file location and copy file to Analysis Results
    SaveDuplicateFile = Application.GetSaveAsFilename(InitialFileName:=DuplicateResultFileLoc & FileNameConstant & "_Results.csv", FileFilter:="Saving Duplicate LigoExports File(*.csv),*.csv")
     If SaveDuplicateFile = "False" Then
          Exit Sub
     Else
          .SaveAs fileName:=SaveDuplicateFile, FileFormat:=xlCSV
          .Close False
          MsgBox ("Duplicate file has been saved to " & DuplicateResultFileLoc)
        Set UTIFSO = CreateObject("Scripting.Filesystemobject")
            DupSourceLoc = SaveDuplicateFile     'Const_Strings
            DestinationLoc = AnalysisResultsPath  'Const_Strings

            UTIFSO.copyfile Source:=DupSourceLoc, Destination:=DestinationLoc
            MsgBox ("Duplicate file as been moved to " & AnalysisResultsPath)
     End If
End With

Call OptimizeCode_End

End Sub
