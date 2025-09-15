Attribute VB_Name = "A_Import_Ligo_Excel_Files"
Sub Import_Patient_Information(CalledFrom As String)

Call OptimizeCode_Begin

    Dim FileToOpen As Variant
    Dim xRet As Boolean
    Dim Name As String
    Dim ligoWB As Workbook, ligoWS As Worksheet, UTImacro As Worksheet
    Dim rackPos As Range, rrmDest As Range, rrmRackPos As Range, findSpace As Range
    Dim arrLigoMatch, arrRRMmatch, arrLoc
    Dim ligoLastRow As Long, rrmLastRow As Long
    Dim myPath As String
    myPath = "X:\Reditus\ligo_exports\Nail (Fungal)"   '"X:\Jacob\Macros\Open Array\UTM Open Array\UTI\Resulting Macro\"
    ChDrive myPath
    ChDir myPath
   
    arrLoc = Array("    A-3", "    A-4", "    A-5", "    A-6", "    A-7", "    A-8", "    A-9", "    A-10", "    A-11", "    A-12", _
                   "    B-1", "    B-2", "    B-3", "    B-4", "    B-5", "    B-6", "    B-7", "    B-8", "    B-9", "    B-10", "    B-11", "    B-12", _
                   "    C-1", "    C-2", "    C-3", "    C-4", "    C-5", "    C-6", "    C-7", "    C-8", "    C-9", "    C-10", "    C-11", "    C-12", _
                   "    D-1", "    D-2", "    D-3", "    D-4", "    D-5", "    D-6", "    D-7", "    D-8", "    D-9", "    D-10", "    D-11", "    D-12", _
                   "    E-1", "    E-2", "    E-3", "    E-4", "    E-5", "    E-6", "    E-7", "    E-8", "    E-9", "    E-10", "    E-11", "    E-12", _
                   "    F-1", "    F-2", "    F-3", "    F-4", "    F-5", "    F-6", "    F-7", "    F-8", "    F-9", "    F-10", "    F-11", "    F-12", _
                   "    G-1", "    G-2", "    G-3", "    G-4", "    G-5", "    G-6", "    G-7", "    G-8", "    G-9", "    G-10", "    G-11", "    G-12", _
                   "    H-1", "    H-2", "    H-3", "    H-4", "    H-5", "    H-6", "    H-7", "    H-8", "    H-9", "    H-10", "    H-11", "    H-12")

    FileToOpen = Application.GetOpenFilename(Title:="", FileFilter:="Excel Files (*.xls*),*xls*")       'if file types change to csv or something else, this needs changed
        If FileToOpen <> False Then
   
            Name = CStr(FileToOpen)
            xRet = IsWorkBookOpenNow(Name)
           
            Set ligoWB = Application.Workbooks.Open(FileToOpen)
            Set UTImacro = ThisWorkbook.Worksheets("Import Patient Information")
            Set ligoWS = ligoWB.Worksheets(1)
        
            With UTImacro
                rrmLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
            End With
                
            Set rrmRackPos = UTImacro.Range("A1:A" & rrmLastRow).Cells
       
            With UTImacro.Range("B5:B105")
                .WrapText = True
                .RowHeight = 16
                .ColumnWidth = 27.43
                .VerticalAlignment = xlVAlignTop
                With UTImacro.Range("B5:B11")
                    .HorizontalAlignment = xlHAlignCenter
                    .Rows.AutoFit
                    .Font.Size = 14
                End With
            End With
            
                If CalledFrom = "RACK 1" Then
                    With UTImacro.Range("B5:B105")
                        .ClearContents
                    End With
                End If
                
                With ligoWS
                    ligoLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row                             'these files are generated from an older version of excel, must find the last row of this version
                    .Range("B:I").UnMerge
                End With
               
                Set findSpace = ligoWS.Range("A1:A100").Find(" ", , xlValues)                            'Find rack ID - Find where rack positioning ("    A1") starts then offset -1 to get RackID
               
            If Not findSpace Is Nothing Then                'if findspace = nothing then no patient information is saved in the file.
                If CalledFrom = "RACK 1" Then
                    UTImacro.Range("B11").Value = findSpace.Offset(-1, 0).Value  '<----- rack ID
                End If
            End If
            
            If findSpace Is Nothing Then                    'if accessioners forgot to maxmize the rack in RACK PLACEMENT, the file would get saved with no patient information inside, normally an error would occur, instead it
                If CalledFrom = "RACK 1" Then
                    MsgBox ("No Patients Found, the file was saved incorrectly." & vbNewLine & "Re-save the file correctly and try again.")
                    Exit Sub
                End If
            End If
            
            If CalledFrom = "RACK 1" Then
                UTImacro.Range("B5").Value = ligoWS.Range("E1").End(xlDown).Value   '<--- Date/Time
            End If
            
            For Each rackPos In ligoWS.Range("A1:A" & ligoLastRow).Cells                                'For each cell in ligo-exports file
                arrLigoMatch = Application.Match(rackPos.Value, arrLoc, 0)                              'Search for cell values that are stored in arrLoc
                   
                    If Not IsError(arrLigoMatch) Then
                        arrRRMmatch = Application.Match(rackPos.Value, rrmRackPos, 0)                   'if cell value is found, then find the same/matching cell value in Column A of RRM
                        If CalledFrom = "RACK 1" Then
                            Set rrmDest = UTImacro.Cells(arrRRMmatch, 2)
                        End If
                        rrmDest.Value = rackPos.Offset(0, 1).Value                                      'Once destination has been set, from Ligo file, offset 1 Column to get desired information and place value to rrmDest
                    End If
            Next rackPos
           
        With UTImacro
            .Range("PTCNTCRange").ClearContents                       'clear out X's that are located in file - the wells the X's occupy are designated for controls.
        End With

        If xRet <> True Then
            ligoWB.Close False
        End If

        End If
        
Call OptimizeCode_End

End Sub
