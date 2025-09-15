Attribute VB_Name = "B_Create_Format112_384"
Public isExit As Boolean
Public Property Get rrFilePath() As String
    rrFilePath = "X:\Resulting\Open Array\Nail (Fungal)\" & MonthName(Month(Now)) & " " & Year(Date) & " - Nail (Fungal) Rerun Sheet.xlsx"
End Property
Public Property Get rrFileName() As String
    rrFileName = MonthName(Month(Now)) & " " & Year(Date) & " - Nail (Fungal) Rerun Sheet.xlsx"
End Property

Sub Convert_To_384_AccuFill_Import()

Call OptimizeCode_Begin

Dim ImportPatientInformation As Worksheet, AccufillImport As Worksheet, Save384File As Variant, FileName384 As String
Dim HelperColumnPosition As Range, AccessionNumber As Range
Dim HelperColumnDLastRow As Long, SaveResultingMacro As String
Dim OpenArray1and2Array As Variant, OpenArray1and2Match, AccufillPosition1and2Match
Dim AccufillImportPositionLastRow As Long, AccufillPosition As Range, Patient384Location As Range
Dim FileName384csvPath As String, FileName384csvFolderLocation As String
Dim FirstSampleOfOpenArray As Range, fiName As Variant, PatientRange As Range
Dim FungalRerunSheet As Worksheet, FungalRerunSheetLastRow As Long, FungalRerunSheetSearchRange As Range, FungalRerunMatch As Range, PatientID As Range, FindRerunMatch As Variant
Dim Currentyear As String, CurrentMonthNoYear As String
Dim RNB6 As String, SplB5 As String

Set ImportPatientInformation = ThisWorkbook.Sheets("Import Patient Information")
Set AccufillImport = ThisWorkbook.Sheets("Accufill Import 384-File")

Currentyear = Year(Date)
CurrentMonthNoYear = MonthName(Month(Now))
FileName384csvPath = "D:\Users\INSTR-ADMIN.REDITUSLABS\Desktop\384-Well\"    '384 file save location on the QuantStudio's PC - D Drive
FileName384csvFolderLocation = "Resulting Macro\384 Files"

'If Dir(FileName384csvPath, vbDirectory) = "" Then
'    MsgBox "Cannot connect to 'D' drive.  'D' drives only exist on Quantstudio PC's"
'    MsgBox "Open the macro on the appropriate Quantstudio PC to create the Accufill 384 Import File"
'    Exit Sub
'End If

'-----------------------------------------------------------------
SplB5 = Format(Left(ImportPatientInformation.Range("B5").Value, 10), "YYYYMMDD")
RNB6 = ImportPatientInformation.Range("B6").Value

If (IsEmpty(SplB5) = False And IsEmpty(RNB6) = False) Then
    FileName384 = (Format(Now, "YYYYMMDD")) & "_Nail_" & SplB5 & "_" & RNB6
Else
    FileName384 = (Format(Now, "YYYYMMDD")) & "_Nail_*RackDate*_*RackNumber*"
End If
'-----------------------------------------------------------------
For Each FirstSampleOfOpenArray In ImportPatientInformation.Range("FirstSampleOfAllOpenArrays").Cells                             'ensuring the techs have entered in the serial numbers for the arrays before continuing
    If IsEmpty(FirstSampleOfOpenArray) = False Then
        If (IsEmpty(ImportPatientInformation.Range("B12")) = False And IsEmpty(ImportPatientInformation.Range("B7")) = True) Then      'if patient information exists on the 1st array (green cells), then if the designated serial number B7 has no text then create hard stop
                Application.ScreenUpdating = True
                With ImportPatientInformation.Range("B7")
                    .Borders.Color = RGB(255, 0, 0)
                    .Borders.Weight = xlThick
                        MsgBox ("Enter missing information before continuing")
                    .Borders.Color = RGB(0, 0, 0)
                    .Borders.Weight = xlMedium
                    Exit Sub
                End With
        ElseIf (IsEmpty(ImportPatientInformation.Range("B34")) = False And IsEmpty(ImportPatientInformation.Range("B8")) = True) Then
                Application.ScreenUpdating = True
                With ImportPatientInformation.Range("B8")
                    .Borders.Color = RGB(255, 0, 0)
                    .Borders.Weight = xlThick
                        MsgBox ("Enter missing information before continuing")
                    .Borders.Color = RGB(0, 0, 0)
                    .Borders.Weight = xlMedium
                    Exit Sub
                End With
        ElseIf (IsEmpty(ImportPatientInformation.Range("B58")) = False And IsEmpty(ImportPatientInformation.Range("B9")) = True) Then
                Application.ScreenUpdating = True
                With ImportPatientInformation.Range("B9")
                    .Borders.Color = RGB(255, 0, 0)
                    .Borders.Weight = xlThick
                        MsgBox ("Enter missing information before continuing")
                    .Borders.Color = RGB(0, 0, 0)
                    .Borders.Weight = xlMedium
                    Exit Sub
                End With
        ElseIf (IsEmpty(ImportPatientInformation.Range("B82")) = False And IsEmpty(ImportPatientInformation.Range("B10")) = True) Then
                Application.ScreenUpdating = True
                With ImportPatientInformation.Range("B10")
                    .Borders.Color = RGB(255, 0, 0)
                    .Borders.Weight = xlThick
                        MsgBox ("Enter missing information before continuing")
                    .Borders.Color = RGB(0, 0, 0)
                    .Borders.Weight = xlMedium
                    Exit Sub
                End With
        End If
    ElseIf (IsEmpty(FirstSampleOfOpenArray) = True And FirstSampleOfOpenArray.Address = "$B$12") Then         'if no patient information has been loaded into any arrays then place "N/A" for the designated serial numbers
        With ImportPatientInformation.Range("B7")
            .Value = "N/A"
        End With
    ElseIf (IsEmpty(FirstSampleOfOpenArray) = True And FirstSampleOfOpenArray.Address = "$B$34") Then
        With ImportPatientInformation.Range("B8")
            .Value = "N/A"
        End With
    ElseIf (IsEmpty(FirstSampleOfOpenArray) = True And FirstSampleOfOpenArray.Address = "$B$58") Then
        With ImportPatientInformation.Range("B9")
            .Value = "N/A"
        End With
    ElseIf (IsEmpty(FirstSampleOfOpenArray) = True And FirstSampleOfOpenArray.Address = "$B$82") Then
        With ImportPatientInformation.Range("B10")
            .Value = "N/A"
        End With
    End If
Next FirstSampleOfOpenArray

    Set FungalRerunSheet = Workbooks.Open(rrFilePath).Sheets("Sheet1")
        With FungalRerunSheet
            FungalRerunSheetLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
        End With

    Set FungalRerunSheetSearchRange = FungalRerunSheet.Range("A1:A" & FungalRerunSheetLastRow).Cells
    Set PatientRange = ImportPatientInformation.Range("B12:B105")
        
        PatientRange.Borders.Color = RGB(0, 0, 0)
        PatientRange.Borders.Weight = xlThin

        Set FungalRerunMatch = Nothing
    For Each PatientID In PatientRange.Cells
        FindRerunMatch = Application.Match(PatientID, FungalRerunSheetSearchRange, 0)      'find row # of patient id on rerun sheet
        If Not IsError(FindRerunMatch) Then       'if the find is successful, then store
            If FungalRerunMatch Is Nothing Then
                Set FungalRerunMatch = PatientID   'if it's found then add it to FungalRerunMatch if nothing is in FungalRerunMatch
            Else
                Set FungalRerunMatch = Application.Union(PatientID, FungalRerunMatch)
            End If
        End If
    Next PatientID

    If Not FungalRerunMatch Is Nothing Then       'if reruns have been found on the rerun sheet, then patient ID on macro with thick red borders
        With FungalRerunMatch.Borders
            .Color = RGB(230, 0, 0)       '<----DARK RED
            .Weight = xlThick
        End With
    End If

FungalRerunSheet.Parent.Close False          'close rerun sheet, don't save

With ImportPatientInformation
    HelperColumnDLastRow = .Cells(.Rows.Count, "D").End(xlUp).Row
End With
With AccufillImport
    AccufillImportPositionLastRow = .Cells(.Rows.Count, "B").End(xlUp).Row
    .Range("FungalAccufill384PatientRange").ClearContents        'clear patient range
    .Range("InsertPEC").Value = "PEC"                  'insert all controls is proper positions
    .Range("InsertNEC").Value = "NEC"
    .Range("InsertNTC").Value = "NTC"
    .Range("InsertPTC").Value = "PTC"
End With

Set AccufillPosition = AccufillImport.Range("B1:B" & AccufillImportPositionLastRow).Cells

OpenArray1and2Array = Array("A3", "A4", "A5", "A6", "A7", "A8", "A9", "A10", "A11", "A12", _
                            "B3", "B4", "B5", "B6", "B7", "B8", "B9", "B10", "B11", "B12", _
                            "C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8", "C9", "C10", "C11", "C12", _
                            "D1", "D2", "D3", "D4", "D5", "D6", "D7", "D8", "D9", "D10", "D11", "D12", _
                            "A13", "A14", "A15", "A16", "A17", "A18", "A19", "A20", "A21", "A22", "A23", "A24", _
                            "B13", "B14", "B15", "B16", "B17", "B18", "B19", "B20", "B21", "B22", "B23", "B24", _
                            "C13", "C14", "C15", "C16", "C17", "C18", "C19", "C20", "C21", "C22", _
                            "D13", "D14", "D15", "D16", "D17", "D18", "D19", "D20", "D21", "D22", _
                            "E1", "E2", "E3", "E4", "E5", "E6", "E7", "E8", "E9", "E10", "E11", "E12", _
                            "F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9", "F10", "F11", "F12", _
                            "G1", "G2", "G3", "G4", "G5", "G6", "G7", "G8", "G9", "G10", _
                            "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "H10", _
                            "E13", "E14", "E15", "E16", "E17", "E18", "E19", "E20", "E21", "E22", "E23", "E24", _
                            "F13", "F14", "F15", "F16", "F17", "F18", "F19", "F20", "F21", "F22", "F23", "F24", _
                            "G13", "G14", "G15", "G16", "G17", "G18", "G19", "G20", "G21", "G22", _
                            "H13", "H14", "H15", "H16", "H17", "H18", "H19", "H20", "H21", "H22")                       'removed all positions designated for control locations - A1, A2, B1, B2, C11, C12, C23, C24, D11, D12, D23, D24, G11, G12, G23, G24, H11, H12, H23, H24 - Patient info should never be here

For Each HelperColumnPosition In ImportPatientInformation.Range("D12:E" & HelperColumnDLastRow).Cells
        If HelperColumnPosition.Column = 4 Then
            Set AccessionNumber = HelperColumnPosition.Offset(0, -2)
        ElseIf HelperColumnPosition.Column = 5 Then
            Set AccessionNumber = HelperColumnPosition.Offset(0, -3)
        End If
        
     OpenArray1and2Match = Application.Match(HelperColumnPosition.Value, OpenArray1and2Array, 0) 'searching fungal macro helper columns D & E for a match inside array
     If Not IsError(OpenArray1and2Match) Then
          AccufillPosition1and2Match = Application.Match(HelperColumnPosition.Value, AccufillPosition, 0)
          If Not IsError(AccufillPosition1and2Match) Then
          Set Patient384Location = AccufillImport.Cells(AccufillPosition1and2Match, 3)  '<---needs changed to 3 after correct positioning is confirmed
            If Not IsEmpty(AccessionNumber) Then
                On Error Resume Next    'places regular text in the 384 import file
                Patient384Location.Value = Split(AccessionNumber.Value, Chr(10))(1)     'Patient384Location.Value = AccessionNumber.Value
                    If IsEmpty(Patient384Location.Value) Then
                        Patient384Location.Value = AccessionNumber.Value
                    End If
            Else
                 GoTo NextIteration
            End If
          End If
     End If

NextIteration: Next HelperColumnPosition

    'save accufill 384 file
AccufillImport.Copy

ChDrive "D"
With ActiveWorkbook
    Save384File = Application.GetSaveAsFilename(InitialFileName:=FileName384csvPath & FileName384 & "_384_File" & ".csv", FileFilter:="AccuFill-384File (*.csv),*.csv", Title:="Save As")
    If Save384File = False Then
        Exit Sub
    Else
        .SaveAs fileName:=Save384File, FileFormat:=xlCSV
        .Close False
        MsgBox ("File has been saved to " & FileName384csvPath)
    End If
End With
'    save macro file
 ChDrive "X"
    SaveResultingMacro = "X:\Resulting\Open Array\Nail (Fungal)\Analyzed Nail (Fungal) Excel Files\" & Currentyear & "\" & CurrentMonthNoYear & "\"
fiName = Application.GetSaveAsFilename(InitialFileName:=SaveResultingMacro & FileName384 & ".xlsb", FileFilter:="Excel Macro-Enabled Workbook Binary (*.xlsb), *.xlsb", Title:="Save As")
If fiName = False Then Exit Sub
ActiveWorkbook.SaveAs fileName:=fiName

Call OptimizeCode_End

End Sub
