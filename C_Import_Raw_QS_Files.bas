Attribute VB_Name = "C_Import_Raw_QS_Files"
Sub Compile_Raw_Data()

Call OptimizeCode_Begin

Dim FileToOpen As Variant, ResultFile As Variant, xRet As Boolean, Name As String, SDInterpretation As Integer, CrtThresholdCutoff#
Dim QSResultFileWB As Workbook, QSResultFileWS As Worksheet, FormattingWS As Worksheet, ImptPtInfo As Worksheet, PullReruns As Worksheet
Dim SampleName As Range, QSTarget As Range, sampleArrayIK As Variant, sampleArrayDE As Variant, FormattingWBCrtLastRow As Long, FlaggedSpecimensLastRow As Long
Dim CrtAverage As Range, FlaggedSpecimens As Range, FinalResult As Range, FirstTarget As Range, SecondTarget As Range, AccessionNumber As Range
Dim FirstTargetCrtValue As Range, SecondTargetCrtValue As Range, CrtSDValue As Range, FinalCrt As Range, twenty As Integer
Dim NameChange As Range, NameChangeMatch As Variant, ElastRow As Long, UlastRow As Long, PreConvertedNames As Range, SampleNameLastRow As Long
Dim DEColumnRng As Range, IKColumnRng As Range, DLastRow As Long, QSNameMatch As Variant
Dim Counter As Long, SampleNameStart As Range, TotalRows As Integer, QCProblems As Range, QCProblemsLastRow As Long
Dim PostImportDLastRow As Long, EndPlateQSMatch As Variant, FindFullNameAndPosition As Range
Dim myPath As String, XenoControl As String, ColumnCRerunsLastRow As Long, ColumnBRerunsLastRow As Long
Dim ColumnBReruns As Range, ColumnCReruns As Range, RerunPatient As Range, RedBorderSearchRng As Range
Dim PositiveExtractionControl As String, NegativeExtractionControl As String, NegativeTemplateControl As String, PositiveTemplateControl5 As String
Dim NTCArr As Variant, PTC5Arr As Variant, PEC1Arr As Variant, NEC1Arr As Variant
Dim DERange As Range, IJKRange As Range, r As Range, ClearStartRangeLastRow As Long, ClearStartRange As Range
Dim SerialNumberRng As Range, OpenArraySerialNumber As String, PlateSerialNumber As Range

Dim PTC123Arr As Variant, PTC4Arr As Variant, PositiveTemplateControl2 As String, PositiveTemplateControl3 As String, PositiveTemplateControl4 As String, PositiveTemplateControl1 As String

    ChDrive "X"
    myPath = "X:\Exports\UTI-AMR OpenArray" '"C:\Users\jacob\OneDrive\Documents\Excel\UTM Open Array\Validation Files"
    ChDir myPath

    PositiveExtractionControl = "PEC"
    NegativeExtractionControl = "NEC"
    NegativeTemplateControl = "NTC"
    PositiveTemplateControl5 = "PTC"

        PEC1Arr = Array("Enterococcus faecalis", "Xeno", "Vancomycin")
        NEC1Arr = Array("Xeno")
        NTCArr = Array("Proteus vulgaris", "Acinetobacter baumannii", "Klebsiella pneumoniae", "Pseudomonas aeruginosa", "Klebsiella oxytoca", "Enterobacter cloacae", _
                        "Enterococcus faecium", "Morganella morganii", "Providencia stuartii", "Citrobacter freundii", "Streptococcus agalactiae", "Enterococcus faecalis", _
                        "Escherichia coli", "Klebsiella aerogenes", "Coagulase-negative staphylococcus", "Candida albicans", "Xeno", _
                        "ESBL", "DHA", "ampC/FOX/ACC", "ureR", "IMP", "TEM/SHV/VEB", "OXA/GES/PER", "qnrA/qnrS", "OXA", "VIM/KPC", "Vancomycin")

        'PTC123Arr = Array("IMP", "TEM/SHV/VEB", "OXA/GES/PER", "ESBL", "DHA", "ampC/FOX/ACC", "Coagulase-negative staphylococcus", "Xeno", "qnrA/qnrS", "OXA", "VIM/KPC", "Vancomycin")

        'PTC4Arr = Array("OXA/GES/PER", "ESBL", "Coagulase-negative staphylococcus", "Xeno", "OXA")

        PTC5Arr = Array("Proteus vulgaris", "Acinetobacter baumannii", "Klebsiella pneumoniae", "Pseudomonas aeruginosa", "Klebsiella oxytoca", "Enterobacter cloacae", _
                        "Enterococcus faecium", "Morganella morganii", "Providencia stuartii", "Citrobacter freundii", "Streptococcus agalactiae", "Enterococcus faecalis", _
                        "Escherichia coli", "Klebsiella aerogenes", "Coagulase-negative staphylococcus", "Candida albicans", "Xeno", _
                        "ESBL", "DHA", "ampC/FOX/ACC", "ureR", "IMP", "TEM/SHV/VEB", "OXA/GES/PER", "qnrA/qnrS", "OXA", "VIM/KPC", "Vancomycin")

        Set FormattingWS = ThisWorkbook.Sheets("OpenArray Raw Data")

 FileToOpen = Application.GetOpenFilename(FileFilter:="Excel Files (*.XLSX), *.XLSX", Title:="Select all files needing analyzed", MultiSelect:=True)       'if file types change to csv or something else, this needs changed
        If Not IsArray(FileToOpen) Then Exit Sub

                'clear import range
        With FormattingWS
            ClearStartRangeLastRow = .Cells(.Rows.Count, "D").End(xlUp).Row
            Set ClearStartRange = FormattingWS.Range("D11:N" & ClearStartRangeLastRow)
            ClearStartRange.Clear
            .Range("A3:C500").Clear
        End With

        With FormattingWS
            .Range("D10").Value = "Sample Name"
            .Range("E10").Value = "Target Name"
            .Range("F10").Value = "Crt"
            .Range("G10").Value = "Crt Average"
            .Range("H10").Value = "Crt SD"
            .Range("I10").Value = "Serial Number"
            .Range("M10").Value = "Final Result"
            .Range("N10").Value = "Final Crt"
            With FormattingWS.Range("D10:N10")
                .Font.Size = 14
                .Font.Bold = True
            End With
        End With

                'select all result files at once
        For Each ResultFile In FileToOpen   '---------------------------------Import Result Files (Start)----------------------------
            Set QSResultFileWB = Workbooks.Open(ResultFile)
            Set QSResultFileWS = QSResultFileWB.Sheets("Results")

            TotalRows = 0
            Counter = 0

            With QSResultFileWS
                Set SampleName = .Range("A1:Q50").Find("Sample Name")
                SampleNameLastRow = .Cells(.Rows.Count, SampleName.Column).End(xlUp).Row
                Set SampleNameStart = .Range("D" & SampleName.Row).Offset(1, 0)

                With QSResultFileWS.Range("D" & SampleNameStart.Row, "D" & SampleNameLastRow)
                    For Each r In .Rows
                        If r.Value = vbNullString Then
                            GoTo CountNextRow
                        End If
                        If Application.CountA(r) <> 0 Then
                            Counter = Counter + 1
                        End If
CountNextRow:       Next r
                TotalRows = Counter
                End With
                OpenArraySerialNumber = QSResultFileWS.Range("B1").Value
                Set DERange = .Range("D21:E" & SampleNameLastRow)
                Set IJKRange = .Range("I21:I" & SampleNameLastRow)
                sampleArrayDE = DERange.Worksheet.Evaluate("FILTER(" & DERange.Address & "," & DERange.Columns(1).Address & "<>"""")")
                sampleArrayIK = IJKRange.Worksheet.Evaluate("FILTER(" & IJKRange.Address & "," & DERange.Columns(1).Address & "<>"""")")
            End With

            With FormattingWS
                DLastRow = FormattingWS.Cells(Rows.Count, "D").End(xlUp).Row
                Set DEColumnRng = FormattingWS.Range("D" & DLastRow).Offset(1, 0)
                Set IKColumnRng = FormattingWS.Range("F" & DLastRow).Offset(1, 0)
                Set SerialNumberRng = FormattingWS.Range("I" & DLastRow).Offset(1, 0)
                FormattingWS.Range(DEColumnRng, "E" & (DEColumnRng.Row + TotalRows) - 1).Value = sampleArrayDE '(DEColumnRng.Row - 1))).Value = sampleArrayDE '(SampleNameLastRow - 10) inserts sample name and target name column to macro **need to subtract (SampleNameLastRow - 10) because data starts populating to macro on row 11**
                FormattingWS.Range(IKColumnRng, "F" & (DEColumnRng.Row + TotalRows) - 1).Value = sampleArrayIK 'inserts CRT, crt Average, SD to macro **need to subtract (SampleNameLastRow - 10) because data starts populating to macro on row 11**
                FormattingWS.Range(SerialNumberRng, "I" & (DEColumnRng.Row + TotalRows) - 1).Value = OpenArraySerialNumber
            End With
                Erase sampleArrayDE
                Erase sampleArrayIK
            QSResultFileWS.Parent.Close False
        Next ResultFile                     '---------------------------------Import Result Files (End)-------------------------------

        Set ImptPtInfo = ThisWorkbook.Worksheets("Import Patient Information")
        Set PullReruns = ThisWorkbook.Worksheets("Reruns To Pull")

        With PullReruns             '------------------------------Set Location on Reruns To Pull for Inconclusives + Reruns (Start)----------------------------------------
            .Range("A7:F3000").ClearContents
            .Range("A7:F3000").Borders.LineStyle = xlNone
            .Range("A7:F3000").Interior.Color = xlNone
                ColumnBRerunsLastRow = PullReruns.Cells(Rows.Count, "C").End(xlUp).Row
                ColumnCRerunsLastRow = PullReruns.Cells(Rows.Count, "F").End(xlUp).Row
            Set ColumnBReruns = PullReruns.Range("C" & ColumnBRerunsLastRow).Offset(1, -2)
            Set ColumnCReruns = PullReruns.Range("F" & ColumnCRerunsLastRow).Offset(1, -2)
        End With                    '------------------------------Set Location on Reruns To Pull for Inconclusives + Reruns (End)----------------------------------------

        With FormattingWS
            FormattingWBCrtLastRow = .Cells(.Rows.Count, "F").End(xlUp).Row
            ElastRow = .Cells(.Rows.Count, "E").End(xlUp).Row
            UlastRow = .Cells(.Rows.Count, "U").End(xlUp).Row
        Set PreConvertedNames = .Range("U1:U" & UlastRow)
            QCProblemsLastRow = .Cells(Rows.Count, "C").End(xlUp).Row       'change this to Columns A B and C
        Set QCProblems = .Range("C" & QCProblemsLastRow).Offset(1, 0)
            PostImportDLastRow = .Cells(.Rows.Count, "D").End(xlUp).Row
        Set RedBorderSearchRng = FormattingWS.Range("D1:D" & PostImportDLastRow).Cells
        End With
        With FormattingWS.Range("D11:E" & PostImportDLastRow, "M11:M" & PostImportDLastRow)
            .NumberFormat = "@"
        End With
        With FormattingWS.Range("F11:H" & PostImportDLastRow, "N11:N" & PostImportDLastRow)
            .NumberFormat = "0.00"
        End With
        
        For Each NameChange In FormattingWS.Range("E11:E" & ElastRow).Cells     '-----------------------------Translate Target Names (Start)---------------------------------------
            NameChangeMatch = Application.Match(NameChange.Value, PreConvertedNames, 0) 'use helper columns in columns U and V on destination workbook to match/change names of everything in column e
                If Not IsError(NameChangeMatch) Then
                    With NameChange
                        .Value = FormattingWS.Cells(NameChangeMatch, 22)
                    End With
                End If
        Next NameChange                                                         '-----------------------------Translate Target Names (End)-----------------------------------------
        
        XenoControl = FormattingWS.Range("V28").Value   'XENO CONTROL NAME
        SDInterpretation = 2        'if both target crt values are numbers then the SD must be <= 2.00 in order to be called detected
        twenty = 20
        
        For Each CrtAverage In FormattingWS.Range("G11:G" & FormattingWBCrtLastRow).Cells       '----------------------Result Interpretation Conditions(Start)--------------------------------------
           
           Set FirstTarget = CrtAverage.Offset(0, -2)
           Set SecondTarget = CrtAverage.Offset(1, -2)
           Set FirstTargetCrtValue = CrtAverage.Offset(0, -1)
           Set SecondTargetCrtValue = CrtAverage.Offset(1, -1)
           Set FinalResult = CrtAverage.Offset(0, 6)
           Set PlateSerialNumber = CrtAverage.Offset(0, 2)
           Set CrtSDValue = CrtAverage.Offset(0, 1)
           Set FinalCrt = CrtAverage.Offset(0, 7)
           Set AccessionNumber = CrtAverage.Offset(0, -3)
        
            If FirstTarget.Value = SecondTarget.Value Then            'check 2 columns to the left, if this target and the target directly below are the same then
                    If FirstTarget.Value = "Coagulase-negative staphylococcus" Or FirstTarget.Value = "Xeno" Then
                        CrtThresholdCutoff# = 27.01
                    Else
                        CrtThresholdCutoff# = 30.01
                    End If
                If FirstTargetCrtValue.Value = "Undetermined" And SecondTargetCrtValue.Value = "Undetermined" Then
                    With FinalResult
                        .Value = "Not Detected"
                    End With
                    With FinalCrt
                        .Value = "0"
                    End With
                ElseIf IsNumeric(FirstTargetCrtValue.Value) = True And IsNumeric(SecondTargetCrtValue.Value) = True Then
                    With CrtAverage
                        .Value = Application.Average(FirstTargetCrtValue, SecondTargetCrtValue)
                    End With
                    With CrtSDValue
                        .Value = Application.WorksheetFunction.StDev(FirstTargetCrtValue, SecondTargetCrtValue)
                    End With
                    If (FirstTargetCrtValue.Value <= CrtThresholdCutoff) And (SecondTargetCrtValue.Value <= CrtThresholdCutoff) Then
                        With FinalCrt
                            .Value = (CrtAverage.Value + CrtSDValue.Value)
                        End With
                        If FinalCrt.Value <= CrtThresholdCutoff Then
                            With FinalResult
                                .Value = "Detected"
                                .Interior.Color = RGB(0, 255, 0)
                            End With
                        ElseIf FinalCrt.Value > CrtThresholdCutoff Then
                            With FinalResult
                                .Value = "Not Detected"
                            End With
                            With FinalCrt
                                .Value = "0"
                            End With
                        End If
                    ElseIf (FirstTargetCrtValue.Value <= CrtThresholdCutoff And SecondTargetCrtValue.Value > CrtThresholdCutoff) Or _
                            (FirstTargetCrtValue.Value > CrtThresholdCutoff And SecondTargetCrtValue.Value <= CrtThresholdCutoff) Then
                        With FinalCrt
                            .Value = (CrtAverage.Value + CrtSDValue.Value)
                        End With
                        
                        If (FinalCrt.Value <= CrtThresholdCutoff And CrtSDValue.Value <= SDInterpretation) Then
                            With FinalResult
                                .Value = "Detected"
                                .Interior.Color = RGB(0, 255, 0)
                            End With
                        ElseIf (FinalCrt.Value > CrtThresholdCutoff And CrtSDValue.Value <= SDInterpretation) Then
                            With FinalResult
                                .Value = "Not Detected"
                            End With
                            With FinalCrt
                                .Value = "0"
                            End With
                        ElseIf (FinalCrt.Value <= CrtThresholdCutoff And CrtSDValue.Value > SDInterpretation) Then
                            With FinalResult
                                .Value = "Not Detected"
                            End With
                            With FinalCrt
                                .Value = "0"
                            End With
                        End If
                    ElseIf (FirstTargetCrtValue.Value > CrtThresholdCutoff And SecondTargetCrtValue.Value > CrtThresholdCutoff) Then
                        With FinalCrt
                            .Value = "0"
                        End With
                        With FinalResult
                            .Value = "Not Detected"
                        End With
                    End If
                ElseIf IsNumeric(FirstTargetCrtValue.Value) = True And IsNumeric(SecondTargetCrtValue.Value) = False Then
                    With CrtAverage
                        .Value = Application.Average(FirstTargetCrtValue.Value, 0) 'find average of firsttargetcrtvalue & 0 (Undetermined)
                    End With
                    With CrtSDValue
                        .Value = Application.WorksheetFunction.StDev(FirstTargetCrtValue.Value, 0)
                    End With
                    If FirstTargetCrtValue.Value <= twenty And (AccessionNumber.Value <> PositiveExtractionControl And AccessionNumber.Value <> NegativeExtractionControl _
                    And AccessionNumber.Value <> NegativeTemplateControl And AccessionNumber.Value <> PositiveTemplateControl5) Then
                        With FinalCrt
                            .Value = "500"                                             'place 0 so specimen does not look like a positive in Ligo
                        End With
                        With FinalResult
                            .Value = "Inconclusive"
                            .Interior.Color = RGB(255, 255, 0)
                        End With
                        Set FindFullNameAndPosition = ImptPtInfo.Range("B10:C103").Find(AccessionNumber.Value)
                        If Not (FindFullNameAndPosition Is Nothing) Then
                            If (FindFullNameAndPosition.Borders.Weight = xlThin) Then   'THIS MAKES SURE ONLY SPECIMENS THAT ARE NOT RERUNS ARE PUT ON Reruns To Pull WS
                                If FindFullNameAndPosition.Column = 2 Then
                                    With ColumnBReruns
                                        .Value = FindFullNameAndPosition.Value
                                    End With
                                    With ColumnBReruns.Offset(0, 1)
                                        .Value = Trim(FindFullNameAndPosition.Offset(0, -1).Value)
                                    End With
                                    With ColumnBReruns.Offset(0, 2)
                                        .Value = FirstTarget.Value
                                    End With
                                    Set ColumnBReruns = ColumnBReruns.Offset(1, 0)
                                ElseIf FindFullNameAndPosition.Column = 3 Then
                                    With ColumnCReruns
                                        .Value = FindFullNameAndPosition.Value
                                    End With
                                    With ColumnCReruns.Offset(0, 1)
                                        .Value = Trim(FindFullNameAndPosition.Offset(0, -2).Value)
                                    End With
                                    With ColumnCReruns.Offset(0, 2)
                                        .Value = FirstTarget.Value
                                    End With
                                End If
                                    Set ColumnCReruns = ColumnCReruns.Offset(1, 0)
                            Else: GoTo NextIteration
                            End If
                        Else: MsgBox ("Could not find Accession Number " & AccessionNumber.Value & "." & vbNewLine & "It's possible the wrong result file from the QuantStudio was selected.")
                        End If
                    ElseIf FirstTargetCrtValue.Value <= twenty And (AccessionNumber.Value = PositiveExtractionControl Or AccessionNumber.Value = NegativeExtractionControl _
                    Or AccessionNumber.Value = NegativeTemplateControl Or AccessionNumber.Value = PositiveTemplateControl5) Then
                        With FinalResult
                            .Value = "Inconclusive"
                            .Interior.Color = RGB(255, 255, 0)
                        End With
                        With FinalCrt
                            .Value = "500"
                        End With
                    ElseIf FirstTargetCrtValue.Value > twenty Then
                            With FinalResult
                                .Value = "Not Detected"
                            End With
                            With FinalCrt
                                .Value = "0"
                            End With
                    End If
                ElseIf IsNumeric(FirstTargetCrtValue.Value) = False And IsNumeric(SecondTargetCrtValue.Value) = True Then
                    With CrtAverage
                        .Value = Application.Average(SecondTargetCrtValue, 0)
                    End With
                    With CrtSDValue
                        .Value = Application.WorksheetFunction.StDev(SecondTargetCrtValue, 0)
                    End With
                    If SecondTargetCrtValue.Value <= twenty And (AccessionNumber.Value <> PositiveExtractionControl) And (AccessionNumber.Value <> NegativeExtractionControl) _
                    And (AccessionNumber.Value <> NegativeTemplateControl) And (AccessionNumber.Value <> PositiveTemplateControl5) Then
                        With FinalCrt
                            .Value = "500"
                        End With
                        With FinalResult
                            .Value = "Inconclusive"
                            .Interior.Color = RGB(255, 255, 0)
                        End With
                        Set FindFullNameAndPosition = ImptPtInfo.Range("B10:C103").Find(AccessionNumber.Value)
                        If Not (FindFullNameAndPosition Is Nothing) Then
                            If (FindFullNameAndPosition.Borders.Weight = xlThin) Then   'THIS MAKES SURE ONLY SPECIMENS THAT ARE NOT RERUNS ARE PUT ON Reruns To Pull WS
                                If FindFullNameAndPosition.Column = 2 Then
                                    With ColumnBReruns
                                        .Value = FindFullNameAndPosition.Value
                                    End With
                                    With ColumnBReruns.Offset(0, 1)
                                        .Value = Trim(FindFullNameAndPosition.Offset(0, -1).Value)
                                    End With
                                    With ColumnBReruns.Offset(0, 2)
                                        .Value = FirstTarget.Value
                                    End With
                                    Set ColumnBReruns = ColumnBReruns.Offset(1, 0)
                                ElseIf FindFullNameAndPosition.Column = 3 Then
                                    With ColumnCReruns
                                        .Value = FindFullNameAndPosition.Value
                                    End With
                                    With ColumnCReruns.Offset(0, 1)
                                        .Value = Trim(FindFullNameAndPosition.Offset(0, -2).Value)
                                    End With
                                    With ColumnCReruns.Offset(0, 2)
                                        .Value = FirstTarget.Value
                                    End With
                                End If
                                    Set ColumnCReruns = ColumnCReruns.Offset(1, 0)
                            Else: GoTo NextIteration
                            End If
                        Else: MsgBox ("Could not find Accession Number " & AccessionNumber.Value & "." & vbNewLine & "It's possible the wrong result file from the QuantStudio was selected.")
                        End If
                    ElseIf SecondTargetCrtValue.Value <= twenty And (AccessionNumber.Value = PositiveExtractionControl Or AccessionNumber.Value = NegativeExtractionControl _
                    Or AccessionNumber.Value = NegativeTemplateControl Or AccessionNumber.Value = PositiveTemplateControl5) Then
                        With FinalResult
                            .Value = "Inconclusive"
                            .Interior.Color = RGB(255, 255, 0)
                        End With
                        With FinalCrt
                            .Value = "500"
                        End With
                    ElseIf SecondTargetCrtValue.Value > twenty Then
                        With FinalResult
                            .Value = "Not Detected"
                        End With
                        With FinalCrt
                            .Value = "0"
                        End With
                    End If
                End If                                                                          '----------------------Result Interpretation Conditions(End)--------------------------------------
                    If AccessionNumber.Value = PositiveExtractionControl Or AccessionNumber.Value = NegativeExtractionControl Then  '---------------------------------PEC & NEC Conditions (Start)-----------------------------------
                        If AccessionNumber.Value = PositiveExtractionControl Then
                            QSNameMatch = Application.Match(FirstTarget.Value, PEC1Arr, 0)
                        ElseIf AccessionNumber.Value = NegativeExtractionControl Then
                            QSNameMatch = Application.Match(FirstTarget.Value, NEC1Arr, 0)
                        End If
                            If Not IsError(QSNameMatch) Then
                                If FinalResult.Value <> "Detected" Then
                                    With QCProblems
                                        .Value = FirstTarget.Value
                                    End With
                                    With QCProblems.Offset(0, -1)
                                        .Value = AccessionNumber.Value
                                    End With
                                    With QCProblems.Offset(0, -2)
                                        .Value = PlateSerialNumber.Value
                                    End With
                                        Set QCProblems = QCProblems.Offset(1, 0)
                                Else: GoTo NextIteration
                                End If
                            End If
                    End If                                                                                                          '--------------------------------PEC & NEC Conditions(End)------------------------------
                    If AccessionNumber.Value = NegativeTemplateControl Or AccessionNumber.Value = PositiveTemplateControl5 Then       '---------------------NTC-PTC1-PTC5 Conditions(Start)-------------------------
                        If AccessionNumber.Value = NegativeTemplateControl Then
                            EndPlateQSMatch = Application.Match(FirstTarget.Value, NTCArr, 0)
'                        ElseIf (AccessionNumber.Value = PositiveTemplateControl1 Or AccessionNumber.Value = PositiveTemplateControl2 Or AccessionNumber.Value = PositiveTemplateControl3) Then
'                            EndPlateQSMatch = Application.Match(FirstTarget.Value, PTC123Arr, 0)
'                        ElseIf AccessionNumber.Value = PositiveTemplateControl4 Then
'                            EndPlateQSMatch = Application.Match(FirstTarget.Value, PTC4Arr, 0)
                        ElseIf AccessionNumber.Value = PositiveTemplateControl5 Then
                            EndPlateQSMatch = Application.Match(FirstTarget.Value, PTC5Arr, 0)
                        End If
                            If Not IsError(EndPlateQSMatch) Then
                                If AccessionNumber.Value = NegativeTemplateControl Then
                                    If FinalResult.Value <> "Not Detected" Then
                                        With QCProblems
                                            .Value = FirstTarget.Value
                                        End With
                                        With QCProblems.Offset(0, -1)
                                            .Value = AccessionNumber.Value
                                        End With
                                        With QCProblems.Offset(0, -2)
                                            .Value = PlateSerialNumber.Value
                                        End With
                                            Set QCProblems = QCProblems.Offset(1, 0)
                                    Else:
                                        GoTo NextIteration
                                    End If
                                ElseIf AccessionNumber.Value <> NegativeTemplateControl Then
                                    If FinalResult.Value <> "Detected" Then
                                        With QCProblems
                                            .Value = FirstTarget.Value
                                        End With
                                        With QCProblems.Offset(0, -1)
                                            .Value = AccessionNumber.Value
                                        End With
                                        With QCProblems.Offset(0, -2)
                                            .Value = PlateSerialNumber.Value
                                        End With
                                        Set QCProblems = QCProblems.Offset(1, 0)
                                    Else
                                        GoTo NextIteration
                                    End If
                                End If
                            End If
                    End If                                                                      '---------------------NTC-PTC1-PTC5 Conditions(End)-------------------------
            Else: GoTo NextIteration                            'if the target directly below does not match the target above, then go to the next cell in Crt Average column
            End If
NextIteration:         Next CrtAverage


        Dim RedBorder As Range, SplitAccessionNumber As Long, RedBorderMatch As Variant, ColumnLocation As Integer
        Dim UTIRRSheet As Worksheet, UTIRRSheetALastRow As Long, UTISearchRangeA As Range, FindNumberOfTargetsForPatient As Integer, PatientTarget As Range
        Dim PatientRowOnRRSheet As Variant, FindTargetonFormattingWS As Variant, PossibleTarget As Range, RerunFinalResult As Range

        Set UTIRRSheet = Workbooks.Open(rrFilePath).Sheets("Sheet1")

                'RedBorder = Name + Accession Number + SpecID
        For Each RedBorder In ImptPtInfo.Range("B10:C103").Cells      '-------------------------Apply Border to Rerun Targets - IF ANY(Start)-------------------------
            If RedBorder.Borders.Color = RGB(230, 0, 0) Then        'If red borders are applied to ImptPTInfo then find how many targets are being rerun on rerun sheet - place name, position + targets on Reruns To Pull
                ColumnLocation = 0
                ColumnLocation = RedBorder.Column   'Column Location - will tell me where the final Name + Targets need to go on Reruns To Pull worksheet
                SplitAccessionNumber = Split(RedBorder.Value, Chr(10))(1)
                RedBorderMatch = Application.Match(SplitAccessionNumber, RedBorderSearchRng, 0)     'split "RedBorder" will leave me left with just the accession number - use this accession number to find it's match on OpenArray Raw Data Worksheet
                If Not IsError(RedBorderMatch) Then 'RedBorderMatch = Row # of where the patient is found on FormattingWS - Starting Row for that patient, first target will always be P.Vulgaris +55 rows will always be Vancomycin
                    With UTIRRSheet
                        UTIRRSheetALastRow = .Cells(Rows.Count, "A").End(xlUp).Row
                        Set UTISearchRangeA = UTIRRSheet.Range("A1:A" & UTIRRSheetALastRow).Cells
                    End With
                    PatientRowOnRRSheet = Application.Match(RedBorder.Value, UTISearchRangeA, 0)  'returns the row # where patient rerun data starts on the rerun sheet
                    If Not IsError(PatientRowOnRRSheet) Then
                        FindNumberOfTargetsForPatient = 0
                        FindNumberOfTargetsForPatient = UTIRRSheet.Application.WorksheetFunction.CountIf(UTISearchRangeA, RedBorder.Value)  'returns # of total targets for that patient
                        For Each PatientTarget In UTIRRSheet.Range(UTIRRSheet.Cells(PatientRowOnRRSheet, 2), UTIRRSheet.Cells(((PatientRowOnRRSheet + FindNumberOfTargetsForPatient) - 1), 2)).Cells
                            For Each PossibleTarget In FormattingWS.Range(FormattingWS.Cells(RedBorderMatch, 5), FormattingWS.Cells((RedBorderMatch + 55), 5)).Cells  'for each target on formattingWS.range(Start of patient data:End of patient data) total of 56 rows per patient
                                    With PossibleTarget.Offset(0, -1)   'apply red border to each SampleID column because we want to ignore all targets besides the bordered ones
                                        .Borders.Color = RGB(230, 0, 0) 'we're only pulling the targets that have the red border in Column E with the interpreted result = fill color on Reruns To Pull
                                        .Borders.Weight = xlThick
                                    End With
                                Set RerunFinalResult = PossibleTarget.Offset(0, 8)
                                If PossibleTarget.Value = PossibleTarget.Offset(1, 0).Value Then    'only apply border to one of the duplicate targets
                                  If PossibleTarget.Value = PatientTarget.Value Then
                                  With PossibleTarget
                                      .Borders.Color = RGB(230, 0, 0)
                                      .Borders.Weight = xlThick
                                  End With
                                    If ColumnLocation = "2" Then
                                        With ColumnBReruns
                                            .Value = RedBorder.Value
                                            .Borders.Color = RedBorder.Borders.Color
                                            .Borders.Weight = RedBorder.Borders.Weight
                                        End With
                                        With ColumnBReruns.Offset(0, 1)
                                            .Value = RedBorder.Offset(0, -1).Value
                                        End With
                                        With ColumnBReruns.Offset(0, 2)
                                            .Value = PossibleTarget.Value
                                            .Borders.Color = PossibleTarget.Borders.Color
                                            .Borders.Weight = PossibleTarget.Borders.Weight
                                            .Interior.Color = RerunFinalResult.Interior.Color
                                        End With
                                        Set ColumnBReruns = ColumnBReruns.Offset(1, 0)
                                    ElseIf ColumnLocation = "3" Then
                                        With ColumnCReruns
                                            .Value = RedBorder.Value
                                            .Borders.Color = RedBorder.Borders.Color
                                            .Borders.Weight = RedBorder.Borders.Weight
                                        End With
                                        With ColumnCReruns.Offset(0, 1)
                                            .Value = RedBorder.Offset(0, -1).Value
                                        End With
                                        With ColumnBReruns.Offset(0, 2)
                                            .Value = PossibleTarget.Value
                                            .Borders.Color = PossibleTarget.Borders.Color
                                            .Borders.Weight = PossibleTarget.Borders.Weight
                                            .Interior.Color = RerunFinalResult.Interior.Color
                                        End With
                                        Set ColumnBReruns = ColumnBReruns.Offset(1, 0)
                                    End If
                                  Else
                                      GoTo NxtPossibleTarg
                                  End If
                                End If
NxtPossibleTarg:            Next PossibleTarget
                        Next PatientTarget
                    End If
                End If
            End If
        Next RedBorder                                                       '-------------------------Apply Border to Rerun Targets - IF ANY(End)-------------------------

        UTIRRSheet.Parent.Close False

        With FormattingWS.Range("A2:C500")
            .HorizontalAlignment = xlHAlignCenter
            .Columns.AutoFit
        End With
        With FormattingWS.Range("D10:N" & PostImportDLastRow)
            .HorizontalAlignment = xlHAlignCenter
            .Columns.AutoFit
        End With
        With PullReruns
            With .Range("A7:A100, D7:D100")
                .ColumnWidth = 30
                .Font.Size = 14
                .WrapText = True
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlVAlignCenter
            End With
            With .Range("B7:B100,E7:E100")
                .Font.Size = 14
                .Font.Bold = True
                .ColumnWidth = 12
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlVAlignCenter
            End With
            With .Range("C7:C100,F7:F100")
                .ColumnWidth = 24
                .Font.Size = 14
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlVAlignCenter
            End With
        End With

        FormattingWS.Activate
        If FormattingWS.AutoFilterMode = True Then
            FormattingWS.AutoFilterMode = False
        End If
        UTIQuickFilterByID.UserForm_Initialize
        UTIQuickFilterByID.Show (0)

Call OptimizeCode_End

End Sub

Sub Create_Ligo_Exports_File()

Call OptimizeCode_Begin

Dim ws As Worksheet, LigoExportsWS As Worksheet, ImpPtInfo As Worksheet, SaveDuplicateFile As String, UTIFSO As Object, DupSourceLoc As String, DestinationLoc As String
Dim c As Range, RangeValue As Range, RangeValue2 As Range, LigoRanges As Range, LigoRanges2 As Range, LigoExportsDest As Range, LigoExportsDest2 As Range
Dim i As Integer, AnalysisResultsPath As String, DuplicateFileLocation As String, FileNameConstant As String, WSLastRow As Long

ChDrive "X"
AnalysisResultsPath = "X:\Analysis Results\"                         'Analysis Results file location -------------------------
DuplicateFileLocation = "X:\Resulting\Open Array\UTI\Duplicate LigoExports Files\" 'Duplicate file for us to refer to -------------------------

Set ImpPtInfo = ThisWorkbook.Sheets("Import Patient Information")
Set ws = ThisWorkbook.Sheets("OpenArray Raw Data")
Set LigoExportsWS = ThisWorkbook.Sheets("Ligo Exports")

FileNameConstant = (Format(Now, "YYYYMMDD")) & "_UTI_ _Results"

    LigoExportsWS.Range("A1:N9000").Clear
    
    If ws.AutoFilterMode = True Then
        ws.AutoFilterMode = False
    End If

WSLastRow = ws.Cells(Rows.Count, "D").End(xlUp).Row
Set LigoExportsDest = LigoExportsWS.Cells(Rows.Count, "D").End(xlUp).Offset(1, 0)               'Range("A1:A" & LigoExportsLastRow).Cells
Set LigoExportsDest2 = LigoExportsWS.Cells(Rows.Count, "M").End(xlUp).Offset(1, 0)

With LigoExportsWS
    .Range("A1").Value = "Well"
    .Range("B1").Value = "UTI"
    .Range("D1").Value = "Sample"
    .Range("E1").Value = "Target"
    .Range("M1").Value = "Cq"
    .Range("N1").Value = ws.Range("N10").Value
End With

For i = 11 To WSLastRow Step 2

    Set LigoRanges = Application.Union(ws.Range("D" & i), ws.Range("E" & i))
    Set LigoRanges2 = Application.Union(ws.Range("M" & i), ws.Range("N" & i))
    
    For Each RangeValue2 In LigoRanges2
        With LigoExportsDest2
            .Value = RangeValue2.Value
            .NumberFormat = "0.00"
        End With
        Set LigoExportsDest2 = LigoExportsDest2.Offset(0, 1)
    Next RangeValue2
        Set LigoExportsDest2 = LigoExportsDest2.Offset(1, -2)
    
    For Each RangeValue In LigoRanges
        With LigoExportsDest
            .Value = RangeValue.Value
        End With
        Set LigoExportsDest = LigoExportsDest.Offset(0, 1)
    Next RangeValue
        Set LigoExportsDest = LigoExportsDest.Offset(1, -2)
Next i

With LigoExportsWS.Range("D:E", "M:N")
    .HorizontalAlignment = xlHAlignCenter
    .Columns.AutoFit
End With

    MsgBox "REMINDER: When naming this file, leave '_Results' at the end of the file, otherwise data will not be uploaded into Ligo."
LigoExportsWS.Copy
With ActiveWorkbook             'intially save in duplicate file location and copy file to Analysis Results
    SaveDuplicateFile = Application.GetSaveAsFilename(InitialFileName:=DuplicateFileLocation & FileNameConstant & ".csv", FileFilter:="Saving Duplicate LigoExports File(*.csv),*.csv")
    If SaveDuplicateFile = "False" Then
        Exit Sub
    Else
        .SaveAs fileName:=SaveDuplicateFile, FileFormat:=xlCSV
        .Close False
            MsgBox ("Duplicate file has been saved to " & DuplicateFileLocation & " folder")
        Set UTIFSO = CreateObject("Scripting.Filesystemobject")
            DupSourceLoc = SaveDuplicateFile
            DestinationLoc = AnalysisResultsPath
           
            UTIFSO.copyfile Source:=DupSourceLoc, Destination:=DestinationLoc
            MsgBox ("Duplicate file as been copied and place in Analysis Results Folder")
    End If
End With

Call OptimizeCode_End

End Sub
