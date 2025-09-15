Attribute VB_Name = "G_Create_Result_File"
Sub CreateModifiedFile()

Dim ws As Worksheet, ResultFileWS As Worksheet, SaveDuplicateFile As String, UTIFSO As Object, DupSourceLoc As String, DestinationLoc As String
Dim AnalysisResultsPath As String, DuplicateFileLocation As String, FileNameConstant As String


Set ResultFileWS = ThisWorkbook.Sheets("Ligo Exports")


ChDrive "X"

AnalysisResultsPath = "X:\Analysis Results\"                         'Analysis Results file location -------------------------
DuplicateFileLocation = "X:\Resulting\Open Array\Nail (Fungal)\Duplicate LigoExports Files\" 'Duplicate file for us to refer to -------------------------

FileNameConstant = (Format(Now, "YYYYMMDD")) & "_Nail_RACKDATE_RACKNUMBER_Results"

ResultFileWS.Copy
    With ActiveWorkbook             'intially save in duplicate file location and copy file to Analysis Results
        SaveDuplicateFile = Application.GetSaveAsFilename(InitialFileName:=DuplicateFileLocation & FileNameConstant, FileFilter:="Saving Duplicate LigoExports File(*.csv),*.csv")
        If SaveDuplicateFile = "False" Then
            Call OptimizeCode_End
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

End Sub
