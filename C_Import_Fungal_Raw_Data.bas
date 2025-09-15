Attribute VB_Name = "C_Import_Fungal_Raw_Data"
Sub Fungal_Compile_Raw_Data()

Call OptimizeCode_Begin

Dim FileToOpen As Variant, ResultFile As Variant, xRet As Boolean, Name As String
Dim QSResultFileWB As Workbook, QSResultFileWS As Worksheet, FormattingWS As Worksheet, ImptPtInfo As Worksheet, PullReruns As Worksheet
Dim SampleName As Range, QSTarget As Range, sampleArrayIK As Variant, sampleArrayDE As Variant, FormattingWBCrtLastRow As Long, FlaggedSpecimensLastRow As Long
Dim CrtAverage As Range, FlaggedSpecimens As Range, FinalResult As Range, FirstTarget As Range, AccessionNumber As Range, FinalCrt As Range
Dim NameChange As Range, NameChangeMatch As Variant, ELastRow As Long, AlastRow As Long, PreConvertedNames As Range, SampleNameLastRow As Long
Dim DEColumnRng As Range, IKColumnRng As Range, DlastRow As Long, QSNameMatch As Variant, ResultFileSerialNumber As String
Dim Counter As Long, SampleNameStart As Range, TotalRows As Integer, QCProblems As Range, QCProblemsLastRow As Long, SerialNumberInput As Range, ReportSerialNumber As Range
Dim PostImportDLastRow As Long, EndPlateQSMatch As Variant, FindFullNameAndPosition As Range, myPath As String
Dim PositiveExtractionControl As String, NegativeExtractionControl As String, NegativeTemplateControl As String, PositiveTemplateControl As String
Dim ColumnBReruns As Range, ColumnBRerunsLastRow As Long, RedBorderSearchRng As Range, QSResultFileWSLastUsedColumn As Long
Dim PECArr As Variant, NECArr As Variant, NTCArr As Variant, PTCArr As Variant
Dim ClearStartRangeLastRowFung As Long, ClearStartRangeFung As Range, EstCopyNum As Range
Dim Low As String, Moderate As String, High As String

Dim TrichphyDetected As Integer, TrichphyIncon As Integer, TrichphyTargetName As String, GenericIncon As Integer, GenericDetected As Integer, GenericTargetName As String
Dim rng As Range, rng2 As Range, rng3 As Range, rng4 As Range, CqConfArr As Variant, ArrROX As Variant, returnConfRNG As Range, roxRNG As Range


'    ChDrive "X"
    myPath = Dir("X:\Exports\Nail (Fungal) OpenArray")
    If myPath <> "" Then
        ChDir myPath
    Else
        MsgBox "Folder does not exist."
    End If
    
    Low = "Low"   '1,000 - 10,000 copies/uL
    Moderate = "Moderate"    '10,000 - 100,000 copies/uL
    High = "High" '> 100,000 copies/uL
    
    PositiveExtractionControl = "PEC"
    NegativeExtractionControl = "NEC"
    NegativeTemplateControl = "NTC"
    PositiveTemplateControl = "PTC"
    
    PECArr = Array("C. albicans", "F-Xeno")
    NECArr = Array("F-Xeno")
    NTCArr = Array("A. fumigatus", "A. niger", "A. strictum", "A. terreus", "A. versicolor", "Alternaria spp.", "C. albicans", "C. parapsilosis", "C. lunata", _
                    "E. floccosum", "F. solani", "G. candidum", "M. audouinii", "M. canis", "M. gypseum", "M. nanum", "N. mangiferae", "P. onychis", "S. brevicaulis", "S. dimidiatum", _
                    "S. scabiei", "T. beigelii", "T. interdigitale", "T. mucoides", "T. rubrum", "T. soudanense", "T. tonsurans", "T. violaceum", "F-Xeno", "Zygosaccharomyces spp.")
    PTCArr = Array("A. fumigatus", "A. niger", "A. strictum", "A. terreus", "A. versicolor", "Alternaria spp.", "C. albicans", "C. parapsilosis", "C. lunata", _
                    "E. floccosum", "F. solani", "G. candidum", "M. audouinii", "M. canis", "M. gypseum", "M. nanum", "N. mangiferae", "P. onychis", "S. brevicaulis", "S. dimidiatum", _
                    "S. scabiei", "T. beigelii", "T. interdigitale", "T. mucoides", "T. rubrum", "T. soudanense", "T. tonsurans", "T. violaceum", "F-Xeno", "Zygosaccharomyces spp.")


        Set FormattingWS = ThisWorkbook.Sheets("OpenArray Raw Data")
                        
 FileToOpen = Application.GetOpenFilename(FileFilter:="Excel Files (*.XLSX), *.XLSX", Title:="Select all files needing analyzed", MultiSelect:=True)       'if file types change to csv or something else, this needs changed
        If Not IsArray(FileToOpen) Then Exit Sub

        With FormattingWS
            ClearStartRangeLastRowFung = .Cells(.Rows.Count, "D").End(xlUp).Row
            Set ClearStartRangeFung = FormattingWS.Range("D10:O" & ClearStartRangeLastRowFung)
            ClearStartRangeFung.Clear
            .Range("A3:C500").Clear
        End With

        With FormattingWS
            .Range("D10").Value = "Sample Name"
            .Range("E10").Value = "Target Name"
            .Range("F10").Value = "Cq"
            .Range("G10").Value = "Cq Confidence"
            .Range("H10").Value = "ROX"
            .Range("I10").Value = "Serial Number"
            .Range("M10").Value = "Final Result"
            .Range("N10").Value = "Final Crt"
            .Range("O10").Value = "Est. Copy Number"
            With FormattingWS.Range("D10:Q10")
                .HorizontalAlignment = xlHAlignCenter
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
                QSResultFileWSLastUsedColumn = .Cells(20, Columns.Count).End(xlToLeft).Column               '------------------------------Sort Data to get Targets Grouped Together(Start)-----------------------------

                .Sort.SortFields.Clear
                .Sort.SortFields.Add2 Key:=Range("D21:D" & SampleNameLastRow), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
                .Sort.SortFields.Add2 Key:=Range("E21:E" & SampleNameLastRow), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
                With QSResultFileWS.Sort
                    .SetRange QSResultFileWS.Range(QSResultFileWS.Cells(20, 1), QSResultFileWS.Cells(SampleNameLastRow, QSResultFileWSLastUsedColumn))
                    .Header = xlYes
                    .MatchCase = False
                    .Orientation = xlTopToBottom
                    .SortMethod = xlPinYin
                    .Apply
                End With                                                                                    '------------------------------Sort Data to get Targets Grouped Together(End)-----------------------------
                
                With QSResultFileWS.Range("D" & SampleNameStart.Row, "D" & SampleNameLastRow)
                    Dim r As Range
                    For Each r In .Rows
                        If r.Value = vbNullString Then
                            GoTo CountNextRow
                        End If
                        If r.Offset(0, 1).Value = vbNullString Then
                            r.Value = vbNullString
                        End If
                        If Application.CountA(r) <> 0 Then
                            Counter = Counter + 1
                        End If
CountNextRow:       Next r
                    TotalRows = Counter
                End With
                ResultFileSerialNumber = QSResultFileWS.Range("B1").Value
                Set rng = .Range("D21:E" & SampleNameLastRow)
                Set rng2 = .Range("I21:I" & SampleNameLastRow)
                Set rng3 = .Range("M21:M" & SampleNameLastRow)
                Set rng4 = .Range("P21:P" & SampleNameLastRow)
                sampleArrayDE = rng.Worksheet.Evaluate("FILTER(" & rng.Address & "," & rng.Columns(1).Address & "<>"""")")
                sampleArrayIK = rng2.Worksheet.Evaluate("FILTER(" & rng2.Address & "," & rng.Columns(1).Address & "<>"""")")
                CqConfArr = rng3.Worksheet.Evaluate("FILTER(" & rng3.Address & "," & rng.Columns(1).Address & "<>"""")")
                ArrROX = rng4.Worksheet.Evaluate("FILTER(" & rng4.Address & "," & rng.Columns(1).Address & "<>"""")")
            End With
            
            With FormattingWS
                DlastRow = FormattingWS.Cells(Rows.Count, "D").End(xlUp).Row
                
                Set DEColumnRng = FormattingWS.Range("D" & DlastRow).Offset(1, 0)       'Sample & Target Name
                Set IKColumnRng = FormattingWS.Range("F" & DlastRow).Offset(1, 0)       'Crt
                Set returnConfRNG = FormattingWS.Range("G" & DlastRow).Offset(1, 0)     'Cq Conf
                Set roxRNG = FormattingWS.Range("H" & DlastRow).Offset(1, 0)                'ROX
                Set SerialNumberInput = FormattingWS.Range("I" & DlastRow).Offset(1, 0)     'Serial Number

                FormattingWS.Range(DEColumnRng, "E" & (DEColumnRng.Row + TotalRows) - 1).Value = sampleArrayDE
                FormattingWS.Range(IKColumnRng, "F" & (DEColumnRng.Row + TotalRows) - 1).Value = sampleArrayIK
                FormattingWS.Range(returnConfRNG, "G" & (DEColumnRng.Row + TotalRows) - 1).Value = CqConfArr
                FormattingWS.Range(roxRNG, "H" & (DEColumnRng.Row + TotalRows) - 1).Value = ArrROX
                FormattingWS.Range(SerialNumberInput, "I" & (DEColumnRng.Row + TotalRows) - 1).Value = ResultFileSerialNumber
            End With
                Erase sampleArrayDE
                Erase sampleArrayIK
                Erase CqConfArr
                Erase ArrROX
            QSResultFileWS.Parent.Close False
        Next ResultFile                     '---------------------------------Import Result Files (End)-------------------------------
        
        Set ImptPtInfo = ThisWorkbook.Worksheets("Import Patient Information")
        Set PullReruns = ThisWorkbook.Worksheets("Reruns To Pull")
        
        With PullReruns             '------------------------------Set Location on Reruns To Pull for Inconclusives + Reruns (Start)----------------------------------------
            .Range("A9:D1000").Clear
                ColumnBRerunsLastRow = PullReruns.Cells(Rows.Count, "C").End(xlUp).Row
            Set ColumnBReruns = PullReruns.Range("C" & ColumnBRerunsLastRow).Offset(1, -2)
        End With                    '------------------------------Set Location on Reruns To Pull for Inconclusives + Reruns (End)----------------------------------------
            
        With FormattingWS
              FormattingWBCrtLastRow = .Cells(.Rows.Count, "F").End(xlUp).Row
              ELastRow = .Cells(.Rows.Count, "E").End(xlUp).Row
              QCProblemsLastRow = .Cells(Rows.Count, "C").End(xlUp).Row       'change this to Columns A B and C
          Set QCProblems = .Range("C" & QCProblemsLastRow).Offset(1, 0)
              PostImportDLastRow = .Cells(Rows.Count, "D").End(xlUp).Row
          Set RedBorderSearchRng = .Range("D1:D" & PostImportDLastRow).Cells
        End With
        
        With FormattingWS.Range("D11:E" & FormattingWBCrtLastRow, "O11:O" & FormattingWBCrtLastRow)
            .NumberFormat = "@"
        End With
        With FormattingWS.Range("I11:M" & FormattingWBCrtLastRow)
            .NumberFormat = "@"
        End With
        With FormattingWS.Range("F11:H" & FormattingWBCrtLastRow, "N11:N" & FormattingWBCrtLastRow)
            .NumberFormat = "0.00"
        End With
        
        With varStorage
            AlastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
            Set PreConvertedNames = .Range("A1:A" & AlastRow)
        End With
        
        For Each NameChange In FormattingWS.Range("E11:E" & ELastRow).Cells     '-----------------------------Translate Target Names (Start)---------------------------------------
            NameChangeMatch = Application.Match(NameChange.Value, PreConvertedNames, 0) 'use helper columns in columns U and V on destination workbook to match/change names of everything in column e
                If Not IsError(NameChangeMatch) Then
                    With NameChange
                        .Value = varStorage.Cells(NameChangeMatch, 2)
                    End With
                End If
        Next NameChange                                                         '-----------------------------Translate Target Names (End)-----------------------------------------
        
        '6-20-22 - CHANGED INTERPRETATION TO BE EVERYTHING BELOW
        
        Dim cqCutoff As Double, cqConfCutoff As Double, roxCutoff As Long, NumReplicates As Integer
            cqCutoff = ImptPtInfo.Range("N11").Value
            cqConfCutoff = ImptPtInfo.Range("O11").Value
            roxCutoff = ImptPtInfo.Range("P11").Value
            NumReplicates = ImptPtInfo.Range("Q10").Value

        Dim CRT As Range, replicateConf As Range, replicateROX As Range, roxScore As Range
        Dim CqArr As Variant, cqArrCount As Integer
        Dim minCq As Double
        Dim microbialLoad As Range
        Dim highlightROX As Range
        Dim invalidArr, invalidCount As Integer, invalidRNG As Range, j As Long
        
        ReDim invalidArr(1 To 30) As String
        invalidCount = 0
        
        For i = 11 To FormattingWBCrtLastRow Step 3
            
            Set AccessionNumber = FormattingWS.Cells(i, 4)
            Set FirstTarget = FormattingWS.Cells(i, 5)
            Set CRT = FormattingWS.Cells(i, 6)
            Set roxScore = FormattingWS.Cells(i, 8)
            Set FinalResult = FormattingWS.Cells(i, 13)
            Set FinalCrt = FormattingWS.Cells(i, 14)
            Set microbialLoad = FormattingWS.Cells(i, 15)
            
            cqArrCount = 1                      'array resets after every 3 replicates
            ReDim CqArr(1 To 3) As Variant
            
            For Each CRT In FormattingWS.Range(CRT, CRT.Offset(2, 0)).Cells
                Set replicateConf = CRT.Offset(0, 1)  'set individual replicate cq conf values
                
                If (CRT <= cqCutoff And replicateConf >= cqConfCutoff) Then
                    CqArr(cqArrCount) = CRT.Value
                    cqArrCount = cqArrCount + 1
                End If
                
                If roxScore < roxCutoff Then
                    Set highlightROX = FormattingWS.Range(FormattingWS.Cells(i, 4), FormattingWS.Cells(i, 15))  'if ROX < Rox Cutoff then highlight from Column D:O in red
                    With highlightROX
                        .Interior.Color = RGB(255, 0, 0)
                    End With
                End If
            Next CRT
            
            If cqArrCount >= (NumReplicates + 1) Then
                ReDim Preserve CqArr(1 To cqArrCount - 1)
                minCq = Application.WorksheetFunction.Min(CqArr)
                With FinalResult
                    .Value = "Detected"
                    .Interior.Color = RGB(0, 255, 0)
                End With
                With FinalCrt
                    .Value = minCq
                End With
                With microbialLoad
                    .Value = getMicrobialLoad(FirstTarget.Value, minCq)
                End With
            Else                                'if cqArrCount is not >= (NumReplicates + 1) then not enough Cq values were added in order to call the target detected
                With FinalResult
                    .Value = "Not Detected"
                    .Interior.Color = xlNone
                End With
                With FinalCrt
                    .Value = 0#
                End With
                invalidCount = invalidCount + 1
                invalidArr(invalidCount) = FinalResult.Address
            End If
            
            If FirstTarget.Value = zSPP.Value Then      'zSPP will always be the last target for each patient - this is ensured by always applying custom filtering
                If invalidCount = 30 Then   'if invalid count = 30 then all targets for that patient were not detected - including xeno - results are "Invalid"
                    For j = LBound(invalidArr, 1) To UBound(invalidArr, 1)  'loop through each "Not Detected" address and turn color to yellow to indicate invalid result to tech
                        Set invalidRNG = FormattingWS.Range(invalidArr(j))
                        With invalidRNG
                            .Interior.Color = RGB(255, 255, 0)
                        End With
                    Next j
                    ReDim invalidArr(1 To 30) As String
                    invalidCount = 0
                Else
                    ReDim invalidArr(1 To 30) As String
                    invalidCount = 0
                End If
            End If
        Next i
        
        

                
'
'                        '----------Might have to change this to "Long" instead of "String"-------------
'        Dim RedBorder As Range, SplitAccessionNumber As String, RedBorderMatch As Variant, ColumnLocation As Integer
'        Dim FungalRRSheet As Worksheet, FungalRRSheetALastRow As Long, FungalSearchRangeA As Range, FindNumberOfTargetsForPatient As Integer, PatientTarget As Range
'        Dim PatientRowOnRRSheet As Variant, FindTargetonFormattingWS As Variant, PossibleTarget As Range, RerunFinalResult As Range
'
'            Set FungalRRSheet = Workbooks.Open(rrFilePath).Sheets("Sheet1")
'
'                'RedBorder = Name + Accession Number + SpecID
'        For Each RedBorder In ImptPtInfo.Range("B12:B105").Cells      '-------------------------------Apply Border to Rerun Targets - IF ANY(Start)----------------------------------
'            If RedBorder.Borders.Color = RGB(230, 0, 0) Then        'If red borders are applied to ImptPTInfo then find how many targets are being rerun on rerun sheet - place name, position + targets on Reruns To Pull
'                ColumnLocation = 0
'                ColumnLocation = RedBorder.Column   'Column Location - will tell me where the final Name + Targets need to go on Reruns To Pull
'                SplitAccessionNumber = Split(RedBorder.Value, Chr(10))(1)   'split the information imported from the Ligo excel files - this isolates just the accession number so I can find it in the result file data - result file data only has accession number
'                RedBorderMatch = Application.Match(SplitAccessionNumber, RedBorderSearchRng, 0) 'RedBorderSearchRng = Column D of result file data "Sample Name"
'
'                If Not IsError(RedBorderMatch) Then 'RedBorderMatch = Row # of where the patient is found on FormattingWS - Starting Row for that patient, first target will always be P.Vulgaris +55 rows will always be Vancomycin
'
'                    With FungalRRSheet
'                        FungalRRSheetALastRow = .Cells(Rows.Count, "A").End(xlUp).Row
'                        Set FungalSearchRangeA = FungalRRSheet.Range("A1:A" & FungalRRSheetALastRow).Cells
'                    End With
'                    PatientRowOnRRSheet = Application.Match(RedBorder.Value, FungalSearchRangeA, 0)  'returns the row # where patient rerun data starts on the rerun sheet
'                    If Not IsError(PatientRowOnRRSheet) Then
'                        FindNumberOfTargetsForPatient = 0
'                        FindNumberOfTargetsForPatient = FungalRRSheet.Application.WorksheetFunction.CountIf(FungalSearchRangeA, RedBorder.Value)  'Counts # of times the same Patient Name + Accession Number + Specimen ID are found on the rerun file...Result = # of total targets needing a 2nd result for that patient
'                        For Each PatientTarget In FungalRRSheet.Range(FungalRRSheet.Cells(PatientRowOnRRSheet, 2), FungalRRSheet.Cells(((PatientRowOnRRSheet + FindNumberOfTargetsForPatient) - 1), 2)).Cells
'                            For Each PossibleTarget In FormattingWS.Range(FormattingWS.Cells(RedBorderMatch, 5), FormattingWS.Cells((RedBorderMatch + 89), 5)).Cells  'for each target on formattingWS.range(Start of patient data:End of patient data) total of 90 (30 targets, tested in triplicate) rows per patient
'                                    With PossibleTarget.Offset(0, -1)   'Double check - Making sure I'm searching in the correct range and grabbing the correct targets to put on the rerun file as a 2nd result
'                                        .Borders.Color = RGB(230, 0, 0) 'I'm only pulling the targets that have the red border in Column E, on the same line as the interpreted result = fill color on Reruns To Pull
'                                        .Borders.Weight = xlThick
'                                    End With
'                                Set RerunFinalResult = PossibleTarget.Offset(0, 8)
'                                If (PossibleTarget.Value = PossibleTarget.Offset(1, 0).Value And PossibleTarget.Value = PossibleTarget.Offset(2, 0)) Then   'only apply border to one of the duplicate targets - double checking I'm grabbing the target name that's only on the same line as the final result so I know my "final result" will be in the same spot every time
'                                  If PossibleTarget.Value = PatientTarget.Value Then    'if target on OpenArray Raw Data WS = the target thats on the fungal rerun worksheet then highlight it in red
'                                  With PossibleTarget
'                                      .Borders.Color = RGB(230, 0, 0)
'                                      .Borders.Weight = xlThick
'                                  End With
'                                    If ColumnLocation = "2" Then
'                                        With ColumnBReruns
'                                            .Value = RedBorder.Value
'                                            .Borders.Color = RedBorder.Borders.Color
'                                            .Borders.Weight = RedBorder.Borders.Weight
'                                        End With
'                                        With ColumnBReruns.Offset(0, 1)
'                                            .Value = Trim(RedBorder.Offset(0, -1).Value)
'                                        End With
'                                        With ColumnBReruns.Offset(0, 2)
'                                            .Value = PossibleTarget.Value
'                                            .Borders.Color = PossibleTarget.Borders.Color
'                                            .Borders.Weight = PossibleTarget.Borders.Weight
'                                            .Interior.Color = RerunFinalResult.Interior.Color
'                                        End With
'                                        Set ColumnBReruns = ColumnBReruns.Offset(1, 0)
'                                    End If
'                                  Else
'                                      GoTo NxtPossibleTarg
'                                  End If
'                                End If
'NxtPossibleTarg:            Next PossibleTarget
'                        Next PatientTarget
'                    End If
'                End If
'            End If
'        Next RedBorder                                                       '-------------------------Apply Border to Rerun Targets - IF ANY(End)-------------------------
'
'        FungalRRSheet.Parent.Close False
    
        With FormattingWS
            With FormattingWS.Range("A2:C500")
                .HorizontalAlignment = xlHAlignCenter
                .Columns.AutoFit
            End With
            With FormattingWS.Range("D10:O" & FormattingWBCrtLastRow)
                .HorizontalAlignment = xlHAlignCenter
                .VerticalAlignment = xlVAlignCenter
                .Columns.AutoFit
            End With
            With FormattingWS.Range("P10:Q" & FormattingWBCrtLastRow)
                .ColumnWidth = 36
                .WrapText = True
                .VerticalAlignment = xlVAlignCenter
            End With
        End With

        With PullReruns
            With .Range("A9:A100, C9:D100")
                .ColumnWidth = 30
                .Font.Size = 14
                .WrapText = True
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlVAlignCenter
            End With
            With .Range("B7:B100")
                .Font.Size = 14
                .Font.Bold = True
                .ColumnWidth = 12
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlVAlignCenter
            End With
        End With
        
        FormattingWS.Activate
        If FormattingWS.AutoFilterMode = True Then
            FormattingWS.AutoFilterMode = False
        End If
        FungalQuickFilterByID.UserForm_Initialize
        FungalQuickFilterByID.Show (0)
        
Call OptimizeCode_End

End Sub

Sub Create_Ligo_Exports_File()

Call OptimizeCode_Begin

Dim ws As Worksheet, LigoExportsWS As Worksheet, ImpPtInfo As Worksheet, SaveDuplicateFile As String, UTIFSO As Object, DupSourceLoc As String, DestinationLoc As String
Dim RangeValue As Range, LigoRanges As Range, i As Integer
Dim LigoExportsDest As Range, WSLastRow As Long, LigoExportsLastRow As Long
Dim AnalysisResultsPath As String, DuplicateFileLocation As String, FileNameConstant As String
Dim RackDate As Range, RackNumber As Range
Dim TrichphyDetected As Integer, GenericDetected As Integer
Dim HighECN As Integer, ModerateECN As Integer, LowECN As Integer
Dim HighCopy As String, ModerateCopy As String, LowCopy As String
Dim AccNum As Range, Target As Range, Result As Range, FinalCrt As Range, ESTcopy As Range
Dim PTC As String, PEC As String, NEC As String, NTC As String, TargetName As Range, ELastRow As Long, ChangingInfo As Range
Dim Cq As Range, FinalCrtx2 As Range, EstCopyNum As Range, TrichHighECN As Integer, TrichModECN As Integer, TrichLowECN As Integer
Dim ReviewYesNo

Dim CopyTopTreatment As String, CopySysTreatment As String, TrichphyTopTreat As String, TrichphySysTreat As String

AnalysisResultsPath = "X:\Analysis Results\"                         'Analysis Results file location -------------------------
DuplicateFileLocation = "X:\Resulting\Open Array\Nail (Fungal)\Duplicate LigoExports Files\" 'Duplicate file for us to refer to -------------------------

Set ImpPtInfo = ThisWorkbook.Sheets("Import Patient Information")
Set ws = ThisWorkbook.Sheets("OpenArray Raw Data")
Set LigoExportsWS = ThisWorkbook.Sheets("Ligo Exports")
'Set RackDate = ImpPtInfo.Range("B5")  come back to these - trim rack date so it's just the date and can be used in the naming of the ligo file
'Set RackNumber = ImpPtInfo.Range("B6")

If ws.AutoFilterMode = True Then
    With ws
        .AutoFilterMode = False
    End With
    Else
End If
    
PTC = "PTC"
PEC = "PEC"
NEC = "NEC"
NTC = "NTC"

HighCopy = "High"
ModerateCopy = "Moderate"
LowCopy = "Low"

        FileNameConstant = (Format(Now, "YYYYMMDD")) & "_Nail_RACKDATE_RACKNUMBER_Results"
        
        LigoExportsWS.Range("A1:Q3000").Clear
        
        WSLastRow = ws.Cells(Rows.Count, "D").End(xlUp).Row
        Set LigoExportsDest = LigoExportsWS.Cells(Rows.Count, "D").End(xlUp).Offset(1, 0)

        With LigoExportsWS
            .Range("A1").Value = "Well"
            .Range("B1").Value = "Fungal"
            .Range("D1").Value = "Sample"
            .Range("E1").Value = "Target"
            .Range("M1").Value = "Cq"
            .Range("N1").Value = ws.Range("N10").Value
            .Range("O1").Value = "Est Copy Number"
        End With
        
            For i = 11 To WSLastRow Step 3
            
                Set AccNum = ws.Range("D" & i)
                Set Target = ws.Range("E" & i)
                Set Result = ws.Range("M" & i)
                Set FinalCrt = ws.Range("N" & i)
                Set ESTcopy = ws.Range("O" & i)
                Set TopTreat = ws.Range("P" & i)
                Set SysTreat = ws.Range("Q" & i)
                Set LigoRanges = Application.Union(AccNum, Target, Result, FinalCrt, ESTcopy)       'Directly changing values of range variables will change the values on "OpenArray Raw Data" WS - I don't want that

                For Each RangeValue In LigoRanges   'If RangeValue is used as a locator, this value = what will be placed in the result file

                    If (LigoExportsDest.Column = 15 And LigoExportsDest.Offset(0, -1).Value = "500") Then     'Ligo repurposed the "Result Column" as Col O (15) - so bring all "Inconclusives" to this column so they show on the report
                        With LigoExportsDest                                'as long as the targets
                            .Value = "Inconclusive"
                        End With
                    ElseIf RangeValue = "" Then
                        GoTo NextRV
                    Else
                        With LigoExportsDest
                            .Value = RangeValue.Value
                        End With
                    End If
                    
NextRV:      If (LigoExportsDest.Column = 4 Or LigoExportsDest.Column = 13 Or LigoExportsDest.Column = 14) Then
                        Set LigoExportsDest = LigoExportsDest.Offset(0, 1)
                    ElseIf LigoExportsDest.Column = 5 Then
                        Set LigoExportsDest = LigoExportsDest.Offset(0, 8)
                    End If
                Next RangeValue
                        Set LigoExportsDest = LigoExportsDest.Offset(1, -11)
            Next i
            
            With LigoExportsWS
                ELastRow = .Cells(.Rows.Count, "E").End(xlUp).Row
                Set ChangingInfo = LigoExportsWS.Range("E2:E" & ELastRow)
            End With
    
        '6-20-22 - CHANGED THE GROUPING OF ASPERGILLUS, CANDIDA, MICROSPORUM, TRICHOSPORON, TRICHYOPHYTON GENUS LOGIC
        
        Dim targName As Range
        Dim g1Arr, g2Arr, lastTargetArr
        Dim g1MLarr, g2MLarr, minCqArr, g2minCqArr
        Dim g1MLcount As Integer, g2MLcount As Integer
        Dim g1Match, g2Match, lastTargetMatch
        Dim genusName As String
        Dim minCq As Double, highestMLoad As Integer    '-----------------------changed highestMLoad from string to integer-------------------------------
        
        g1Arr = Array(aFUM, aNIGE, aTER, aVERS, cALB, cPARAP, mAUD, mCAN, mGYP, mNAN, tBEIG, tMUC)
        g2Arr = Array(tINT, tRUB, tSOUD, tTON, tVIOL)
        lastTargetArr = Array(aVERS, cPARAP, mNAN, tMUC, tVIOL)
        
            'group 1 arrays + counts handle 4/5 groups
        ReDim g1MLarr(1 To 5) As Variant
        g1MLcount = 1
        ReDim minCqArr(1 To 5) As Variant
        
            'group 2 arrays + counts handle 1/5 groups
        ReDim g2MLarr(1 To 5) As Variant
        g2MLcount = 1
        ReDim g2minCqArr(1 To 5) As Variant
        
        For i = 2 To ELastRow
            Set AccNum = LigoExportsWS.Cells(i, 4)
            Set targName = LigoExportsWS.Cells(i, 5)
            Set Cq = LigoExportsWS.Cells(i, 13)
            Set FinalCrtx2 = LigoExportsWS.Cells(i, 14)
            Set EstCopyNum = LigoExportsWS.Cells(i, 15)
            
            g2Match = Application.Match(targName, g2Arr, 0)
            g1Match = Application.Match(targName, g1Arr, 0)
            If Not IsError(g1Match) Then
                If Cq = "Detected" Then
                    g1MLarr(g1MLcount) = MLtoNUM(EstCopyNum.Value)      'convert microbial load to a number and store in array
                    minCqArr(g1MLcount) = FinalCrtx2.Value     'store cq of detected target - will grab the lowest number later
                    g1MLcount = g1MLcount + 1
                End If
                
                lastTargetMatch = Application.Match(targName, lastTargetArr, 0)     'if the individual target found = any of the last targets of each group
                If Not IsError(lastTargetMatch) Then
                    genusName = findGenus(targName.Value)           'call function to change name to genus group
                    With targName
                        .Value = genusName
                    End With
                    
                    If g1MLcount > 1 Then                                                  'check if count is > 1 - if so, then an individual target was detected for a group
                        ReDim Preserve g1MLarr(1 To g1MLcount - 1)
                        ReDim Preserve minCqArr(1 To g1MLcount - 1)
                        
                        With FinalCrtx2
                            .Value = Application.WorksheetFunction.Min(minCqArr)    'Minimum Cq
                        End With
                        highestMLoad = Application.WorksheetFunction.Max(g1MLarr)   'Isolate largest number
                        With EstCopyNum
                            .Value = NUMtoML(highestMLoad)                                  'convert number to corresponding microbial load
                        End With
                    End If
                        ReDim g1MLarr(1 To 5) As Variant
                        ReDim minCqArr(1 To 5) As Variant
                        g1MLcount = 1
                End If
            ElseIf Not IsError(g2Match) Then    'trichophyton group
                If Cq = "Detected" Then
                    g2MLarr(g2MLcount) = MLtoNUM(EstCopyNum.Value)
                    g2minCqArr(g2MLcount) = FinalCrtx2.Value
                    g2MLcount = g2MLcount + 1
                End If
                
                lastTargetMatch = Application.Match(targName, lastTargetArr, 0)     'if the individual target found = any of the last targets of each group
                If Not IsError(lastTargetMatch) Then
                    genusName = findGenus(targName.Value)           'call function to change name to genus group
                    With targName
                        .Value = genusName
                    End With
                    
                    If g2MLcount > 1 Then                                                  'check if count is > 1 - if so, then an individual target was detected for a group
                        ReDim Preserve g2MLarr(1 To g2MLcount - 1)
                        ReDim Preserve g2minCqArr(1 To g2MLcount - 1)
                        
                        With FinalCrtx2
                            .Value = Application.WorksheetFunction.Min(g2minCqArr)    'Minimum Cq
                        End With
                        highestMLoad = Application.WorksheetFunction.Max(g2MLarr)   'Isolate largest number
                        With EstCopyNum
                            .Value = NUMtoML(highestMLoad)                                  'convert number to corresponding microbial load
                        End With
                    End If
                        ReDim g2MLarr(1 To 5) As Variant
                        ReDim g2minCqArr(1 To 5) As Variant
                        g2MLcount = 1
                End If
            End If
        Next i

LigoExportsLastRow = LigoExportsWS.Cells(Rows.Count, "D").End(xlUp).Row

With LigoExportsWS.Range("N1:N" & LigoExportsLastRow)
    .NumberFormat = "0.00"
End With

With LigoExportsWS.Range("D1:E" & LigoExportsLastRow, "M:Q")
     .HorizontalAlignment = xlHAlignCenter
    .Columns.AutoFit
End With

ReviewYesNo = MsgBox("Would you like to review the result file before exporting to Ligo?", vbQuestion + vbYesNo, "User Response")

If ReviewYesNo = vbYes Then
    LigoExportsWS.Activate
    Call OptimizeCode_End
    Exit Sub
Else
'    LigoExportsWS.Copy
'    With ActiveWorkbook             'intially save in duplicate file location and copy file to Analysis Results
'        SaveDuplicateFile = Application.GetSaveAsFilename(InitialFileName:=DuplicateFileLocation & FileNameConstant, FileFilter:="Saving Duplicate LigoExports File(*.csv),*.csv")
'        If SaveDuplicateFile = "False" Then
'            Call OptimizeCode_End
'            Exit Sub
'        Else
'            .SaveAs fileName:=SaveDuplicateFile, FileFormat:=xlCSV
'            .Close False
'                MsgBox ("Duplicate file has been saved to " & DuplicateFileLocation & " folder")
'            Set UTIFSO = CreateObject("Scripting.Filesystemobject")
'                DupSourceLoc = SaveDuplicateFile
'                DestinationLoc = AnalysisResultsPath
'
'                UTIFSO.copyfile Source:=DupSourceLoc, Destination:=DestinationLoc
'                MsgBox ("Duplicate file as been copied and place in Analysis Results Folder")
'        End If
'    End With
End If
Call OptimizeCode_End

End Sub
