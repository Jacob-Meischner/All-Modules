Attribute VB_Name = "G_Auto_Create_Rerun_File"
Sub Auto_Create_New_Move_Old()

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
    
    SaveEachFileCurrentYear = "X:\Resulting\Analyzed RRM Excel Files\" & Currentyear                'location where every day files will be saved for that particular year
    SaveEachFileCurrentMonth = "X:\Resulting\Analyzed RRM Excel Files\" & Currentyear & "\" & CurrentMonthNoYear
    NewRerunFileNameExt = "X:\Resulting\" & CurrentMonthName & " - RRM Rerun Sheet.xlsx"
    NewRerunFileName = "X:\Resulting\" & CurrentMonthName & " - RRM Rerun Sheet"
    
    
            'create current year/month save locations for each file when "Import Patient Info" is clicked
        If Dir(SaveEachFileCurrentYear, vbDirectory) = "" Then
            MkDir SaveEachFileCurrentYear                   'FOLDER CREATION - "Analyzed RRM Excel Files\CurrentYear"
        Else

        End If
        
        If Dir(SaveEachFileCurrentMonth, vbDirectory) = "" Then
            MkDir SaveEachFileCurrentMonth                  'FOLDER CREATION - "Analyzed RRM Excel Files\CurrentYear\CurrentMonthNoYear"
        Else
        
        End If

          'Checking to ensure there's always a rerun sheet for the current month
        If Dir(NewRerunFileNameExt) = "" Then
            Workbooks.Add.SaveAs FileName:=NewRerunFileName      'FILE CREATION - Current Month Rerun sheet "Month YYYY - RRM Rerun Sheet"
            MsgBox "A new rerun file has been created in folder: " & vbNewLine & NewRerunFileName, vbOKOnly
        Else

        End If
            
            'find old file and move to different location - only happens on the first day of every new month
        OldRerunFileExt = "X:\Resulting\" & PreviousMonth & " - RRM Rerun Sheet.xlsx"       'previous month rerun sheet w/ extension
        OldRerunFileName = "X:\Resulting\" & PreviousMonth & " - RRM Rerun Sheet"           'previous month rerun sheet w/ name
        PlainRerunFileName = CurrentMonthName & " - RRM Rerun Sheet"
        OldRerunName = PreviousMonth & " - RRM Rerun Sheet"

        If Dir(OldRerunFileExt) <> "" Then      'if rerun file from previous month exists (it should always exist on the first day of every new month)
           
           Workbooks.Open (OldRerunFileExt)     'open old rerun file
            Set OldRerunFileWorkbook = Workbooks(OldRerunName)
            Set OldRerunFileWorksheet = OldRerunFileWorkbook.Sheets(1)
            Set CurrentMonthRerunFile = Workbooks.Open(NewRerunFileNameExt).Sheets(1)   'open current month rerun sheet, information from old sheet will be transferred here

            With OldRerunFileWorksheet
                aLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row   'find last used row of old rerun file workbook
            End With
                
            Set DestinationOnNewWorkbook = CurrentMonthRerunFile.Cells(Rows.Count, "A").End(xlUp).Offset(1, 0)  'names from old rerun file that do not have a second rerun result will be transferred to this location of new rerun file
                
               'find patients still pending results on the old Rerun Sheet and transfer those patients to the newly created rerun sheet
            For Each PatientName In OldRerunFileWorksheet.Range("A1:A" & aLastRow).Cells
                If IsEmpty(PatientName.Value) = False And IsEmpty(PatientName.Offset(0, 1).Value) = True And PatientName.Interior.Color <> RGB(0, 0, 0) Then
                    
                    With OldRerunFileWorksheet.Range(PatientName, PatientName.End(xlUp))
                        Application.FindFormat.Clear
                        Application.FindFormat.Interior.Color = RGB(0, 0, 0)
                        Set FindPatientRackInformation = .Find("*", SearchDirection:=xlPrevious, SearchFormat:=True)    'after patient name pending a 2nd result has been found - search up and find the first cell that has black background color and set to variable
                    End With
                    With PatientName.Offset(0, 1)
                        .Value = ("Automatically transferred to: " & PlainRerunFileName & ".")              'place this information in the empty space (Column B) of old rerun file to indicate where the results can be found
                        .Font.Color = RGB(0, 0, 0)
                    End With
                    
                    DestinationOnNewWorkbook.Value = FindPatientRackInformation.Value          'put rack information on the new rerun sheet first
                    DestinationOnNewWorkbook.Interior.Color = FindPatientRackInformation.Interior.Color
                    DestinationOnNewWorkbook.Font.Color = FindPatientRackInformation.Font.Color
                    Set DestinationOnNewWorkbook = DestinationOnNewWorkbook.Offset(1, 0)       'offset 1 row

                    With DestinationOnNewWorkbook      'then place patient information + result color + font color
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
           
            CurrentYearDir = "X:\Resulting\Archived RRM Rerun Sheets\" & Currentyear      'took out & Currentyear & "\"
           
                If Dir(CurrentYearDir, vbDirectory) = "" Then      'if folder named as current year does not exist in
                    MkDir CurrentYearDir                'FOLDER CREATION - "X:\Resulting\Archived RRM Rerun Sheets" & CurrentYear
                    Else
                End If
            
            Set FSO = CreateObject("Scripting.Filesystemobject")
            SourceFileName = OldRerunFileExt            'file path & file name & file extension to be moved
            DestinationFileName = CurrentYearDir & PreviousMonth & " - RRM Rerun Sheet.xlsx"
            
            FSO.movefile Source:=SourceFileName, Destination:=DestinationFileName
                MsgBox ("Last months rerun sheet has been moved to: " & DestinationFileName & "." & vbNewLine & vbNewLine & "All reruns without a 2nd rerun have been transferred to: " & PlainRerunFileName & ".")
        End If
 
     Call OptimizeCode_End
End Sub

