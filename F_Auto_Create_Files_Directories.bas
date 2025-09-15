Attribute VB_Name = "F_Auto_Create_Files_Directories"
Sub FluV19_Auto_Create_Files_Directories()
    Call OptimizeCode_Begin
    
Dim CurrentMonthRerunFile As Worksheet
Dim CurrentMonthName As String, PreviousMonth As String, Currentyear As String
Dim NewRerunFileName As String, NewRerunFileNameExt As String, PlainRerunFileName As String
Dim SourceFileName As String, DestinationFileName As String
Dim FSO As Object, OldRerunFileExt As String, OldRerunFileName As String
Dim OldRerunFileWorksheet As Worksheet, OldRerunFileWorkbook As Workbook, aLastRow As Long, PatientName As Range, DestinationOnNewWorkbook As Range, OldRerunName As String
Dim FindPatientRackInformation As Range
Dim SaveEachFileCurrentYear As String, SaveEachFileCurrentMonth As String
Dim CurrentMonthNoYear As String


    Currentyear = Year(Date)
    CurrentMonthNoYear = MonthName(Month(Now))
    CurrentMonthName = MonthName(Month(Now)) & " " & Currentyear
    PreviousMonth = Format(DateAdd("m", -1, Date), "mmmm") & " " & Currentyear
    
    NewRerunFileName = "X:\Resulting\FluV19\" & CurrentMonthName & " - FRM Rerun Sheet"
    NewRerunFileNameExt = "X:\Resulting\FluV19\" & CurrentMonthName & " - FRM Rerun Sheet.xlsx"
    SaveEachFileCurrentYear = "X:\Resulting\FluV19\Analyzed FRM Files\" & Currentyear                'location where every day files will be saved for that particular year
    SaveEachFileCurrentMonth = "X:\Resulting\FluV19\Analyzed FRM Files\" & Currentyear & "\" & CurrentMonthNoYear
    
            'create current year/month save locations for each file when "Import Patient Information" is clicked
        If Dir(SaveEachFileCurrentYear, vbDirectory) = "" Then
            MkDir SaveEachFileCurrentYear                   'if directory "X:\Resulting\FluV19\Analyzed FRM Files\" & Currentyear does not exist - make it
        Else

        End If
        
        If Dir(SaveEachFileCurrentMonth, vbDirectory) = "" Then
            MkDir SaveEachFileCurrentMonth                  'if directory "X:\Resulting\FluV19\Analyzed FRM Files\" & Currentyear & "\" & CurrentMonthNoYear does not exist, then make it
        Else
        
        End If

            'create new rerun file for current month if one doesn't already exist

        If Dir(NewRerunFileNameExt) = "" Then                      'checking if rerun file for current month does not exist in file directory
            Workbooks.Add.SaveAs FileName:=NewRerunFileName        'if file does not exist - then create, name as current month & year & RRM Rerun Sheet, and save as new workbook
            MsgBox "A new rerun file has been created in folder: " & vbNewLine & NewRerunFileName, vbOKOnly         'give msgbox telling user where new file is located + the new file name - this will always be the current month + - RRM Rerun Sheet
            
        Else
                                                                'if file for new current month does exist - do nothing
        End If
            
            'find old file and move to different location - only happens on the first day of every new month
            
        OldRerunFileExt = "X:\Resulting\FluV19\" & PreviousMonth & " - FRM Rerun Sheet.xlsx"       'previous month rerun sheet default location + name & extension
        OldRerunFileName = "X:\Resulting\FluV19\" & PreviousMonth & " - FRM Rerun Sheet"           'previous month rerun sheet default location and name
        PlainRerunFileName = CurrentMonthName & " - FRM Rerun Sheet"
        OldRerunName = PreviousMonth & " - FRM Rerun Sheet"

        If Dir(OldRerunFileExt) <> "" Then      'if rerun file from previous month exists - it should always exist on the first day of every new month
           
           Workbooks.Open (OldRerunFileExt)     'open old rerun file
            Set OldRerunFileWorkbook = Workbooks(OldRerunName)  'set old rerun file to variable
            Set OldRerunFileWorksheet = OldRerunFileWorkbook.Sheets(1)  'set worksheet
            Set CurrentMonthRerunFile = Workbooks.Open(NewRerunFileNameExt).Sheets(1)   'open current months rerun file and set worksheet to variable

            With OldRerunFileWorksheet
                aLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row   'find last used row of old rerun file workbook
            End With
                
            Set DestinationOnNewWorkbook = CurrentMonthRerunFile.Cells(Rows.Count, "A").End(xlUp).Offset(1, 0)  'names from old rerun file that do not have a second rerun result will be transferred to this location of new rerun file
                
                
            For Each PatientName In OldRerunFileWorksheet.Range("A1:A" & aLastRow).Cells
                If IsEmpty(PatientName.Value) = False And IsEmpty(PatientName.Offset(0, 1).Value) = True And PatientName.Interior.Color <> RGB(0, 0, 0) Then '<-------------FLUVID MACRO DOESN'T HAVE BLACK BACKGROUND COLOR WITH RACK NAMES
                    
                    With OldRerunFileWorksheet.Range(PatientName, PatientName.End(xlUp))
                        Application.FindFormat.Clear
                        Application.FindFormat.Interior.Color = RGB(0, 0, 0)
                        Set FindPatientRackInformation = .Find("*", SearchDirection:=xlPrevious, SearchFormat:=True)    'after patient name pending a 2nd result has been found - search up and find the first cell that has black background color and set to variable
                    End With
                    With PatientName.Offset(0, 1)
                        .Value = ("Automatically transferred to: " & PlainRerunFileName & ".")              'place this information in the empty space (Column B) of old rerun file to indicate where the results can be found
                        .Font.Color = RGB(0, 0, 0)
                    End With
                    
                    DestinationOnNewWorkbook.Value = FindPatientRackInformation.Value                       'place rack information first
                    DestinationOnNewWorkbook.Interior.Color = FindPatientRackInformation.Interior.Color
                    DestinationOnNewWorkbook.Font.Color = FindPatientRackInformation.Font.Color
                    Set DestinationOnNewWorkbook = DestinationOnNewWorkbook.Offset(1, 0)                    'offset 1 row so patient information doesn't overwrite rack information

                    With DestinationOnNewWorkbook
                        .Value = PatientName.Value
                        .Interior.Color = PatientName.Interior.Color
                        .Font.Color = PatientName.Font.Color
                    End With
                    Set DestinationOnNewWorkbook = DestinationOnNewWorkbook.Offset(1, 0)
                End If
            Next PatientName
            
            Application.FindFormat.Clear
            
            With CurrentMonthRerunFile.Range("A:A")
                .ColumnWidth = 25
                .Rows.AutoFit
                .HorizontalAlignment = xlHAlignCenter
                .VerticalAlignment = xlVAlignCenter
            End With
            
            OldRerunFileWorksheet.Parent.Close True     'close previous month workbook and save
            CurrentMonthRerunFile.Parent.Close True     'close current month workbook and save
            
            Dim CurrentYearDir As String
           
            CurrentYearDir = "X:\Resulting\FluV19\Archived FRM Rerun Sheets\" & Currentyear & "\"
           
                If Dir(CurrentYearDir, vbDirectory) = "" Then      'if folder named as current year does not exist in X:\Resulting\Archived RRM Rerun Sheets
                    MkDir CurrentYearDir                'create it and name it with the current year
                    Else
                End If
            
            Set FSO = CreateObject("Scripting.Filesystemobject")        'scripting.filesystemobject is excels Object for moving/creating/copying files to other locations
            SourceFileName = OldRerunFileExt            'file path & file name & file extension to be moved
            DestinationFileName = CurrentYearDir & PreviousMonth & " - FRM Rerun Sheet.xlsx"
            
            FSO.MoveFile Source:=SourceFileName, Destination:=DestinationFileName
                MsgBox ("Last months rerun sheet has been moved to: " & DestinationFileName & "." & vbNewLine & vbNewLine & "All reruns without a 2nd rerun have been transferred to: " & PlainRerunFileName & ".")
        End If
    Call OptimizeCode_End
End Sub
