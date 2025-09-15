Attribute VB_Name = "B_Rack_WS_Buttons"
    'design and analysis pos/neg names
Const posControl As String = "positive"
Const negControl As String = "negative"
     'result colors
Public Const SnegColor As String = "327935"
Public Const normPosColor As String = "255"
Public Const posclusterColor As String = "11776947"
Public Const ngeneColor As String = "16768477"
Public Const sgeneColor As String = "11000831"
Public Const orfgeneColor As String = "15522303"
Public Const ms2Color As String = "16777164"
Public Const analyitcalRecheckColor As String = "6750207"
Public Const rerackColor As String = "16763955"
Public Const clusterTopositive As String = "248"
     'font colors
Public Const whiteFont As String = "16777215"
Public Const blackFont As String = "0"
    'positive & negative fail/pass colors
Const PosQC_Fail As String = "131327"
Const NegQC_Fail As String = "65791"
Const posQC_negQC_Pass As String = "65280"
Sub Upload_Design_Analysis_Results()

Call OptimizeCode_Begin

    Dim FileToOpen As Variant
    Dim xRet As Boolean
    Dim Name As String, accessionNumber As String, RR2Pull As Worksheet
    Dim Design_Analysis_WB As Workbook, Design_Analysis_WS As Worksheet, rrmWS1 As Worksheet, rrmWS2 As Worksheet, rrmWS3 As Worksheet, rrmWS4 As Worksheet, ImportPTInfo As Worksheet
    Dim rackPos As Range, interpResult As Range, positiveControl As Range, selectedFile As Range
    Dim Sgene As Range, Ngene As Range, internalControl As Range, ORFgene As Range
    Dim arr_Design_Analysis_Match, arrLoc, NegControlRack1, NegControlRack2, NegControlRack3, NegControlRack4
    Dim Design_Analysis_Lastrow As Long, dlastRow As Long, Cutoff As Integer, Undet As String, ms2Cutoff As Integer, clusterCutoff As Integer, errCounter As Long, patientsResulted As Long, PatientsResultedDest As Range
    Dim posQC1 As OLEObject, negQC1 As OLEObject, negQC2 As OLEObject, negQC3 As OLEObject, negQC4 As OLEObject
    Dim pnrRNG As Range, pnrLastRow As Long
    Dim selectFilePath As String, analysisResultsPath As String, transferredConfirmation As Range
    Dim DoesDriveExist As Object, MoveSelectedFile As Object, Help As Variant
    
     selectFilePath = "X:\Resulting\Extra Design and Analysis Files"             '"C:\Users\j.meischner\Desktop\New Covid Macro"
     analysisResultsPath = "X:\Jacob\Macros\Ligo Test Files\"                    '"X:\Analysis Results\"
     
     Set DoesDriveExist = CreateObject("Scripting.FileSystemObject")
     If DoesDriveExist.DriveExists("X") = True Then          'check if X drive is connected
          ChDrive "X"
     Else
          MsgBox "'X' drive is currently disconnected.  This function cannot be used while drive is disconnected." & vbNewLine & vbNewLine & "Try restarting your PC to fix the issue."
          OptimizeCode_End
          Exit Sub
     End If
     
     If Dir(selectFilePath, vbDirectory) <> "" Then                'checking if selectFilePath directory exists
          ChDir selectFilePath
     Else
          ChDir "X:\Resulting"          '---------------at work make sure this works---------------
     End If
     
    FileToOpen = Application.GetOpenFilename(Title:="", FileFilter:="Comma-Separated Value Files (*.csv*),*csv*,Excel Files (*.xls*),*xls*,")       'if file types change to csv or something else, this needs changed
        If FileToOpen <> False Then
        
            Name = CStr(FileToOpen)
            xRet = IsWorkBookOpenNow(Name)

          Cutoff = 37
          Undet = "Undetermined"
          ms2Cutoff = 34
          clusterCutoff = 31
          errCounter = 0
          patientsResulted = 0
          
          Set ImportPTInfo = ThisWorkbook.Sheets("Import Patient Information")
          Set Design_Analysis_WB = Application.Workbooks.Open(FileToOpen)
          Set rrmWS1 = ThisWorkbook.Worksheets("RACK 1")
          Set rrmWS2 = ThisWorkbook.Worksheets("RACK 2")
          Set rrmWS3 = ThisWorkbook.Worksheets("RACK 3")
          Set rrmWS4 = ThisWorkbook.Worksheets("RACK 4")
          Set RR2Pull = ThisWorkbook.Sheets("Reruns To Pull")
             Set PatientsResultedDest = RR2Pull.Range("M18")
             With PatientsResultedDest
                  .ClearContents
             End With
             With RR2Pull
                  pnrLastRow = .Cells(.Rows.Count, "M").End(xlUp).Row
                  Set pnrRNG = RR2Pull.Range("M" & pnrLastRow).Offset(1, 0)
                  With .Range("M21:O100")
                       .ClearContents
                  End With
             End With
          Set Design_Analysis_WS = Design_Analysis_WB.Worksheets(1)
          Set posQC1 = rrmWS1.OLEObjects("Positive")
          Set negQC1 = rrmWS1.OLEObjects("Negative")
          Set negQC2 = rrmWS2.OLEObjects("Negative")
          Set negQC3 = rrmWS3.OLEObjects("Negative")
          Set negQC4 = rrmWS4.OLEObjects("Negative")
            
          With Design_Analysis_WS
               Design_Analysis_Lastrow = .Cells(.Rows.Count, "B").End(xlUp).Row
               dlastRow = .Cells(.Rows.Count, "D").End(xlUp).Row
          End With
          
                    'accounting for the wrong result file being selected
          Set positiveControl = Design_Analysis_WS.Range("D1:D" & dlastRow).Find(posControl, LookIn:=xlValues)
          If Not positiveControl Is Nothing Then
              
          Else
              MsgBox "Wrong File Selected." & vbNewLine & "Select the file ending in '_Results'."
              Design_Analysis_WB.Close False
              OptimizeCode_End
              Exit Sub
          End If

          Set selectedFile = ImportPTInfo.Range("G12")       'set fileToOpen path length - only if correct file was selected (above statement)
          Set transferredConfirmation = RR2Pull.Range("N14")     'transferred to Ligo?  Yes or No

          If Not IsEmpty(selectedFile) Then
               If FileToOpen = selectedFile.Value Then
                    'do nothing
               Else
                    With selectedFile
                         .Value = FileToOpen
                    End With
                    With transferredConfirmation
                         .Value = 0
                    End With
               End If
          Else
               With selectedFile
                   .Value = FileToOpen
               End With
               With transferredConfirmation
                    .Value = 0
               End With
          End If
               
        For Each Sh In ThisWorkbook.Sheets(Array("RACK 1", "RACK 2", "RACK 3", "RACK 4"))
          If Sh.Name = "RACK 1" Then
              arrLoc = Array("A1", "A2", "A3", "A4", "A5", "A6", "A7", "A8", "A9", "A10", "A11", "A12", _
                             "B1", "B2", "B3", "B4", "B5", "B6", "B7", "B8", "B9", "B10", "B11", "B12", _
                             "C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8", "C9", "C10", "C11", "C12", _
                             "D1", "D2", "D3", "D4", "D5", "D6", "D7", "D8", "D9", "D10", "D11", "D12", _
                             "E1", "E2", "E3", "E4", "E5", "E6", "E7", "E8", "E9", "E10", "E11", "E12", _
                             "F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9", "F10", "F11", "F12", _
                             "G1", "G2", "G3", "G4", "G5", "G6", "G7", "G8", "G9", "G10", "G11", "G12", _
                             "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "H10", "H11", "H12")
          ElseIf Sh.Name = "RACK 2" Then
              arrLoc = Array("A13", "A14", "A15", "A16", "A17", "A18", "A19", "A20", "A21", "A22", "A23", "A24", _
                             "B13", "B14", "B15", "B16", "B17", "B18", "B19", "B20", "B21", "B22", "B23", "B24", _
                             "C13", "C14", "C15", "C16", "C17", "C18", "C19", "C20", "C21", "C22", "C23", "C24", _
                             "D13", "D14", "D15", "D16", "D17", "D18", "D19", "D20", "D21", "D22", "D23", "D24", _
                             "E13", "E14", "E15", "E16", "E17", "E18", "E19", "E20", "E21", "E22", "E23", "E24", _
                             "F13", "F14", "F15", "F16", "F17", "F18", "F19", "F20", "F21", "F22", "F23", "F24", _
                             "G13", "G14", "G15", "G16", "G17", "G18", "G19", "G20", "G21", "G22", "G23", "G24", _
                             "H13", "H14", "H15", "H16", "H17", "H18", "H19", "H20", "H21", "H22", "H23", "H24")
          ElseIf Sh.Name = "RACK 3" Then
              arrLoc = Array("I1", "I2", "I3", "I4", "I5", "I6", "I7", "I8", "I9", "I10", "I11", "I12", _
                             "J1", "J2", "J3", "J4", "J5", "J6", "J7", "J8", "J9", "J10", "J11", "J12", _
                             "K1", "K2", "K3", "K4", "K5", "K6", "K7", "K8", "K9", "K10", "K11", "K12", _
                             "L1", "L2", "L3", "L4", "L5", "L6", "L7", "L8", "L9", "L10", "L11", "L12", _
                             "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12", _
                             "N1", "N2", "N3", "N4", "N5", "N6", "N7", "N8", "N9", "N10", "N11", "N12", _
                             "O1", "O2", "O3", "O4", "O5", "O6", "O7", "O8", "O9", "O10", "O11", "O12", _
                             "P1", "P2", "P3", "P4", "P5", "P6", "P7", "P8", "P9", "P10", "P11", "P12")
          ElseIf Sh.Name = "RACK 4" Then
              arrLoc = Array("I13", "I14", "I15", "I16", "I17", "I18", "I19", "I20", "I21", "I22", "I23", "I24", _
                             "J13", "J14", "J15", "J16", "J17", "J18", "J19", "J20", "J21", "J22", "J23", "J24", _
                             "K13", "K14", "K15", "K16", "K17", "K18", "K19", "K20", "K21", "K22", "K23", "K24", _
                             "L13", "L14", "L15", "L16", "L17", "L18", "L19", "L20", "L21", "L22", "L23", "L24", _
                             "M13", "M14", "M15", "M16", "M17", "M18", "M19", "M20", "M21", "M22", "M23", "M24", _
                             "N13", "N14", "N15", "N16", "N17", "N18", "N19", "N20", "N21", "N22", "N23", "N24", _
                             "O13", "O14", "O15", "O16", "O17", "O18", "O19", "O20", "O21", "O22", "O23", "O24", _
                             "P13", "P14", "P15", "P16", "P17", "P18", "P19", "P20", "P21", "P22", "P23", "P24")
          End If
            For Each rackPos In Design_Analysis_WS.Range("B1:B" & Design_Analysis_Lastrow).Cells
                arr_Design_Analysis_Match = Application.Match(rackPos.Value, arrLoc, 0)
                    If Not IsError(arr_Design_Analysis_Match) Then
                        
                        If rackPos.Offset(0, 3).Value = "S gene" Then
                            accessionNumber = rackPos.Offset(0, 2).Value
                            
                                Set interpResult = Sh.Range("C6:N13").Find(accessionNumber, LookIn:=xlValues)
                                Set Sgene = rackPos.Offset(0, 11)
                                Set Ngene = Sgene.Offset(1, 0)
                                Set internalControl = Ngene.Offset(1, 0)
                                Set ORFgene = internalControl.Offset(1, 0)

                                If accessionNumber <> posControl And accessionNumber <> negControl Then
                                   If Not (interpResult Is Nothing) Then
                                        patientsResulted = patientsResulted + 1
                                        If Sgene <= Cutoff And (Ngene > Cutoff Or Ngene = Undet) And (ORFgene > Cutoff Or ORFgene = Undet) Then
                                             If internalControl <= ms2Cutoff Then
                                                  With interpResult
                                                       .Interior.Color = sgeneColor     'Single Gene Pos(S) - If MS2 <= ms2Cutoff
                                                       .Font.Color = blackFont
                                                  End With
                                             ElseIf internalControl > ms2Cutoff Then
                                                  With interpResult
                                                       .Interior.Color = ms2Color       'MS2 Failure - If MS2 > ms2Cutoff
                                                       .Font.Color = blackFont
                                                  End With
                                             End If
                                        ElseIf Ngene <= Cutoff And (Sgene > Cutoff Or Sgene = Undet) And (ORFgene > Cutoff Or ORFgene = Undet) Then
                                             If internalControl <= ms2Cutoff Then
                                                  With interpResult
                                                       .Interior.Color = ngeneColor     'Single Gene Pos(N) - If MS2 <= ms2Cutoff
                                                       .Font.Color = blackFont
                                                  End With
                                             ElseIf internalControl > ms2Cutoff Then
                                                  With interpResult
                                                       .Interior.Color = ms2Color  'MS2 failure - If MS2 > ms2Cutoff
                                                       .Font.Color = blackFont
                                                  End With
                                             End If
                                        ElseIf ORFgene <= Cutoff And (Sgene > Cutoff Or Sgene = Undet) And (Ngene > Cutoff Or Ngene = Undet) Then
                                             If internalControl <= ms2Cutoff Then
                                                  With interpResult
                                                       .Interior.Color = orfgeneColor   'Single Gene Pos(ORF) - If MS2 <= ms2Cutoff
                                                       .Font.Color = blackFont
                                                  End With
                                             ElseIf internalControl > ms2Cutoff Then
                                                  With interpResult
                                                       .Interior.Color = ms2Color       'MS2 Failure - If MS2 > ms2Cutoff
                                                       .Font.Color = blackFont
                                                  End With
                                             End If
                                        ElseIf internalControl > ms2Cutoff And (Sgene > Cutoff Or Sgene = Undet) And (Ngene > Cutoff Or Ngene = Undet) And (ORFgene > Cutoff Or ORFgene = Undet) Then
                                             With interpResult
                                                  .Interior.Color = ms2Color       'MS2 Failure - MS2 > ms2cutoff - All genes > cutoff
                                                  .Font.Color = blackFont
                                             End With
                                        ElseIf (Ngene <= Cutoff And ORFgene <= Cutoff) And (Sgene > Cutoff Or Sgene = Undet) Then 'if either N or ORF are <= 37
                                             If (Ngene >= clusterCutoff) Or (ORFgene >= clusterCutoff) Then                       'if either N or ORF >= 31 then pos cluster
                                                  With interpResult
                                                      .Interior.Color = posclusterColor
                                                      .Font.Color = blackFont
                                                  End With
                                             Else
                                                  With interpResult
                                                       .Interior.Color = normPosColor      'If N or ORF < 31 then normposColor (Used to be S Neg Positive)
                                                       .Font.Color = whiteFont
                                                  End With
                                             End If
                                        ElseIf (Sgene <= Cutoff And Ngene <= Cutoff And ORFgene <= Cutoff) Or (Sgene <= Cutoff And Ngene <= Cutoff And (ORFgene > Cutoff Or ORFgene = Undet)) Or _
                                                  (Sgene <= Cutoff And (Ngene > Cutoff Or Ngene = Undet) And ORFgene <= Cutoff) Then
                                             If (Ngene >= clusterCutoff) Or (ORFgene >= clusterCutoff) Then
                                                  With interpResult
                                                       .Interior.Color = posclusterColor
                                                       .Font.Color = blackFont
                                                  End With
                                             Else
                                                  With interpResult
                                                       .Interior.Color = normPosColor
                                                       .Font.Color = whiteFont
                                                  End With
                                             End If
                                        End If
                                   Else
                                        errCounter = errCounter + 1
                                        With pnrRNG
                                             .Value = accessionNumber
                                             .Offset(0, 1).Value = Sh.Name
                                             .Offset(0, 2).Value = rackPos.Value
                                        End With
                                             Set pnrRNG = pnrRNG.Offset(1, 0)
                                        If errCounter > 5 Then
                                             Help = MsgBox("More than 5 accession numbers could not be found on " & Sh.Name & "." & vbNewLine & vbNewLine & _
                                                            "Macro will stop running.", vbCritical)
                                             MsgBox ("Possible mistakes - Double check the following:" & vbNewLine & vbNewLine & _
                                                       "1. Was the correct excel file imported into the correct rack in the macro on 'Import Patient Information' worksheet?" & vbNewLine & vbNewLine & _
                                                       "2. Was the correct Design and Analysis '_Results' file was selected." & vbNewLine & vbNewLine & _
                                                       "3. Compare the patient information in the macro with Design and Analysis for " & Sh.Name)
                                             Design_Analysis_WB.Close False
                                             OptimizeCode_End
                                             Exit Sub
                                        End If
                                   End If
                                End If
                        Else: GoTo NextIteration
                        End If
                    End If
NextIteration:         Next rackPos
    '----------------------------------CHECK FOR CLUSTERS HERE----------------------------------
    'BEFORE THE MACRO INTERPRETS THE NEXT RACK WORKSHEET, CLUSTERS WILL BE CHECKED
     Dim clusterCheck As Range
     Dim topLoc As Range, bottomLoc As Range, leftLoc As Range, rightLoc As Range
     Dim topLeft As Range, topRight As Range, bottomLeft As Range, bottomRight As Range
     Dim techResponse
    
     For Each clusterCheck In Sh.Range("C6:N13").Cells
          If clusterCheck.Interior.Color = posclusterColor Then
               Set topLoc = clusterCheck.Offset(-1, 0)
               Set bottomLoc = clusterCheck.Offset(1, 0)
               Set leftLoc = clusterCheck.Offset(0, -1)
               Set rightLoc = clusterCheck.Offset(0, 1)
               Set topLeft = clusterCheck.Offset(-1, -1)
               Set topRight = clusterCheck.Offset(-1, 1)
               Set bottomLeft = clusterCheck.Offset(1, -1)
               Set bottomRight = clusterCheck.Offset(1, 1)
                    'if interior.color <> normposcolor or posclusterColor
               If (topLoc.Interior.Color <> normPosColor And topLoc.Interior.Color <> posclusterColor And bottomLoc.Interior.Color <> normPosColor And bottomLoc.Interior.Color <> posclusterColor And _
                    leftLoc.Interior.Color <> normPosColor And leftLoc.Interior.Color <> posclusterColor And rightLoc.Interior.Color <> normPosColor And rightLoc.Interior.Color <> posclusterColor And _
                    topLeft.Interior.Color <> normPosColor And topLeft.Interior.Color <> posclusterColor And topRight.Interior.Color <> normPosColor And topRight.Interior.Color <> posclusterColor And _
                    bottomLeft.Interior.Color <> normPosColor And bottomLeft.Interior.Color <> posclusterColor And bottomRight.Interior.Color <> normPosColor And bottomRight.Interior.Color <> posclusterColor) Then
                    With clusterCheck
                         .Interior.Color = normPosColor
                         .Font.Color = blackFont
                    End With
               Else
                    'do nothing
               End If
          End If
     Next clusterCheck
    Next Sh
          
          With PatientsResultedDest
               .Value = patientsResulted     'total # of patients resulted by selecting the result file (auto-interp)
          End With
          
          If xRet <> True Then
               Design_Analysis_WB.Close False    'close design and analysis result file - don't save
          End If
          
          techResponse = MsgBox("Would you like to export this result file to Ligo (Analysis Results folder)?", vbYesNo, "Export Result File to Ligo?")
          If techResponse = vbYes Then
               If transferredConfirmation.Value = 0 Then
                    If Dir(selectedFile) <> "" Then         'if the selected file is found in the Extra Design and Analysis Files directory then
                         Set MoveSelectedFile = CreateObject("Scripting.Filesystemobject")
                         MoveSelectedFile.copyfile Source:=selectedFile, Destination:=analysisResultsPath          'move this file to analysis results folder
                              With transferredConfirmation
                                   .Value = transferredConfirmation + 1               'record file being sent to analysis results folder
                              End With
                         MsgBox ("The selected result file:" & vbNewLine & vbNewLine & selectedFile.Value & vbNewLine & vbNewLine & "has been moved to:" & vbNewLine & vbNewLine & analysisResultsPath)
                    Else
                         MsgBox ("The file below has been moved or deleted from the 'Extra Design and Analysis Files' folder." & vbNewLine & vbNewLine & selectedFile.Value)
                    End If
               ElseIf transferredConfirmation >= 1 Then
                    Dim doubleConfirm As Variant, critWarn As Variant
                    critWarn = MsgBox("A file has already been transferred to ligo.", vbCritical)
                    doubleConfirm = MsgBox("Are you sure you want to continue", vbYesNo)
                    If doubleConfirm = vbYes Then
                         Set MoveSelectedFile = CreateObject("Scripting.Filesystemobject")
                         MoveSelectedFile.copyfile Source:=selectedFile, Destination:=analysisResultsPath          'move selected file to analysis results folder
                              With transferredConfirmation
                                   .Value = transferredConfirmation + 1               'record file being sent to analysis results folder
                              End With
                         MsgBox ("The selected result file:" & vbNewLine & vbNewLine & selectedFile.Value & vbNewLine & vbNewLine & "has been moved to:" & vbNewLine & vbNewLine & analysisResultsPath)
                    Else
                    End If
               End If
          Else
               'do nothing
          End If
        End If
        
Call OptimizeCode_End
End Sub
Sub Negative_QC()
    If ActiveSheet.Negative.Value = True Then
        Range("D6").Interior.Color = RGB(0, 255, 0)
        ActiveSheet.Negative.BackColor = RGB(0, 255, 0)
    ElseIf ActiveSheet.Negative.Value = False Then
        Range("D6").Interior.Color = RGB(255, 0, 1)
        ActiveSheet.Negative.BackColor = RGB(255, 0, 1)
    End If
End Sub
Sub Positive_QC()
    If ActiveSheet.Positive.Value = True Then
        Range("C6").Interior.Color = RGB(0, 255, 0)
        ActiveSheet.Positive.BackColor = RGB(0, 255, 0)
    ElseIf ActiveSheet.Positive.Value = False Then
        Range("C6").Interior.Color = RGB(255, 0, 2)
        ActiveSheet.Positive.BackColor = RGB(255, 0, 2)
    End If
End Sub
Public Sub Positive_Result()
     If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
     Selection.Interior.Color = normPosColor
     Selection.Font.Color = whiteFont
End Sub
Public Sub Positive_Cluster()
     If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
     Selection.Interior.Color = posclusterColor
     Selection.Font.Color = blackFont
End Sub
Public Sub N_Pos()
     If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
     Selection.Interior.Color = ngeneColor
     Selection.Font.Color = blackFont
End Sub
Public Sub S_Pos()
     If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
     Selection.Interior.Color = sgeneColor
     Selection.Font.Color = blackFont
End Sub
Public Sub ORF_Pos()
     If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
     Selection.Interior.Color = orfgeneColor
     Selection.Font.Color = blackFont
End Sub
Public Sub MS2()
     If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
     Selection.Interior.Color = ms2Color
     Selection.Font.Color = blackFont
End Sub
Public Sub Analytical_Recheck()
     If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
     Selection.Interior.Color = analyitcalRecheckColor
     Selection.Font.Color = blackFont
End Sub
Public Sub Rerack()
     If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
     Dim Reason As Variant
     Reason = InputBox("Why is this being re-racked?" & vbNewLine & vbNewLine & "1. Beads" & vbNewLine & "2. Other" & _
                         vbNewLine & vbNewLine & "(Enter number 1-2)")
          If Reason = 0 Or Reason = "" Or Reason > 2 Then Exit Sub
          If Reason = 1 Then
               Selection.Interior.Color = rerackColor
               Selection.Font.Color = blackFont
          ElseIf Reason = 2 Then
               Selection.Interior.Color = rerackColor
               Selection.Font.Color = whiteFont
          End If
End Sub
Public Sub Sneg()
     If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
     Selection.Interior.Color = SnegColor
     Selection.Font.Color = blackFont
End Sub
Sub Reject_Result()
If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub

Dim destRng As Range, cRng As Range, lCell As String, cRngS As String
Set cRng = Selection.Parent.Cells(Selection.Row, "B")
cRngS = Right(Selection.Parent.Cells(Selection.Row, "B").Value, 1)
lCell = Left(Selection.Parent.Cells(5, Selection.Column).Value, 2)
Set destRng = ActiveSheet.Cells(Rows.Count, "L").End(xlUp).Offset(1, 0)

A = InputBox("List of Rejections:" & vbNewLine & vbNewLine & "1. Quantity Not Sufficient (QNS)" & vbNewLine & "2. Contaminated Specimen (CS)" & vbNewLine _
               & "3. Mismatched Specimen (MS)" & vbNewLine & "4. Missing Specimen Swab (MSS)" & vbNewLine & "5. Specimen Too Old (STO)" & vbNewLine _
               & "6. Unapproved Media Type (UMT)" & vbNewLine & "7. Unapproved Specimen Type (UST)" & vbNewLine & "8. Unlabeled Specimen (US)" & vbNewLine _
               & "9. Dry Swab (DS)" & vbNewLine & "10. Specimen Collection Not Up To Standards" & vbNewLine & "11. Incorrect Number of Swabs" & vbNewLine _
               & vbNewLine & "Enter number 1-11 to record rejection.")
               
If A = 0 Or A = "" Or A > 11 Then Exit Sub
        With destRng
            .Font.Size = 14
            .HorizontalAlignment = xlHAlignLeft
            .VerticalAlignment = xlVAlignCenter
        End With
If A = 1 Then
    destRng.Value = cRngS & lCell & " - " & "Quantity Not Sufficient (QNS)"
ElseIf A = 2 Then
    destRng.Value = cRngS & lCell & " - " & "Contaminated Specimen (CS)"
ElseIf A = 3 Then
    destRng.Value = cRngS & lCell & " - " & "Mismatched Specimen (MS)"
ElseIf A = 4 Then
    destRng.Value = cRngS & lCell & " - " & "Missing Specimen Swab (MSS)"
ElseIf A = 5 Then
    destRng.Value = cRngS & lCell & " - " & "Specimen too old (STO)"
ElseIf A = 6 Then
    destRng.Value = cRngS & lCell & " - " & "Unapproved Media Type (UMT)"
ElseIf A = 7 Then
    destRng.Value = cRngS & lCell & " - " & "Unapproved Specimen Type (UST)"
ElseIf A = 8 Then
    destRng.Value = cRngS & lCell & " - " & "Unlabeled Specimen (US)"
ElseIf A = 9 Then
    destRng.Value = cRngS & lCell & " - " & "Dry Swab (DS)"
ElseIf A = 10 Then
     destRng.Value = cRngS & lCell & " - " & "Swab Collection Not Up To Standards (SCNUTS)"
ElseIf A = 11 Then
     destRng.Value = cRngS & lCell & " - " & "Incorrect Number of Swabs (INOS)"
End If
Selection.Interior.Color = RGB(0, 0, 2)
Selection.Font.Color = RGB(255, 255, 255)
End Sub
Sub No_Fill_Result()
If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub

    If Selection.Interior.Color = RGB(0, 0, 2) Then
        Call OptimizeCode_Begin
        
        Dim fRng As Range, sRng As Range, cRng As Range, cRngS As String
        Dim lCell As String, c
        Set sRng = Cells(16, 12)
        Set fRng = Cells(Rows.Count, "L").End(xlUp)
        Set cRng = Selection.Parent.Cells(Selection.Row, "B")
        cRngS = Right(Selection.Parent.Cells(Selection.Row, "B").Value, 1)
        lCell = Left(Selection.Parent.Cells(5, Selection.Column).Value, 2)
        c = cRngS & lCell
        Range(sRng, fRng).Find(c).Delete
        
            Call OptimizeCode_End
    End If

Selection.Interior.Color = xlNone
Selection.Font.Color = RGB(0, 0, 0)
End Sub
Sub Add_RR_Border()

If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
Selection.Borders.Weight = xlThick
Selection.Borders.Color = RGB(0, 0, 192)
End Sub
Sub Remove_RR_Border()

If (Selection.Column > 14) Or (Selection.Row > 13) Or (Selection.Row < 5) Then Exit Sub
Selection.Borders.LineStyle = xlThin
Selection.Borders.Color = RGB(0, 0, 0)
End Sub
Function CountCellsByColor(rData As Range, cellRefColor As Range) As Long
    Dim indRefColor As Long
    Dim cellCurrent As Range
    Dim cntRes As Long
 
    Application.Volatile
    cntRes = 0
    indRefColor = cellRefColor.Cells(1, 1).Interior.Color
    For Each cellCurrent In rData
        If indRefColor = cellCurrent.Interior.Color Then
            cntRes = cntRes + 1
        End If
    Next cellCurrent
 
    CountCellsByColor = cntRes
End Function
