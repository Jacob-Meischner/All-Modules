Attribute VB_Name = "E_Rerun_Sheet_Names"
Public isExit As Boolean
Const PositiveTrackingPath As String = "X:\Resulting\Positive specimen tracking 091621.xlsx"
Public Property Get rrFilePath() As String
    rrFilePath = "X:\Resulting\" & MonthName(Month(Now)) & " " & Year(Date) & " - RRM Rerun Sheet.xlsx"
End Property
Public Property Get rrFileName() As String
    rrFileName = MonthName(Month(Now)) & " " & Year(Date) & " - RRM Rerun Sheet.xlsx"
End Property
Sub Import_PT_To_Racks()

Call OptimizeCode_Begin


Dim ptWS As Worksheet, rrWS As Worksheet, rrToPullWS As Worksheet, TotalPTDest As Range
Dim dateRng As Range
Dim ptName As Range, rackRng As Range, matchedRng As Range
Dim rrCol As Range
Dim rackWS As Long, exportPT As Long, rrLastRow As Long
Dim fName As Variant
Dim Currentyear As String, CurrentMonthNoYear As String
Dim patientInfo As Range, patientCounter As Long, autoResultedNumber As Range
Dim rrSh2Col As Range, rrWSSh2 As Worksheet, rrLastRowSh2 As Long, MatchedRngSh2 As Range
Dim PatientNotRunRng As Range

     Set ptWS = ThisWorkbook.Worksheets("Import Patient Information")
     Set rrToPullWS = ThisWorkbook.Sheets("Reruns To Pull")
          Set PatientNotRunRng = rrToPullWS.Range("M21:O100")
               With PatientNotRunRng
                    .ClearContents
               End With
          Set TotalPTDest = rrToPullWS.Range("M16")
               With TotalPTDest
                    .ClearContents
               End With
          Set autoResultedNumber = rrToPullWS.Range("M18")
               With autoResultedNumber
                    .ClearContents
               End With
     For Each dateRng In ptWS.Range("B1:E1")
         If IsEmpty(dateRng.Value) Then                              'if there is no date/time in cells B1:E1
             With dateRng                                            'then place N/A in all 3 rows for that rack
                 .Value = "N/A"
                 .Offset(1, 0).Value = "N/A"
                 .Offset(2, 0).Value = "N/A"
             End With
         End If
         If Not IsEmpty(dateRng.Value) Then                          'if date/time is entered
             If IsEmpty(dateRng.Offset(1, 0).Value) Then             'but no rack # then
                 Application.ScreenUpdating = True                   'turn on screenupdating
                     With dateRng.Offset(1, 0)
                         .Interior.Color = RGB(255, 255, 0)          'change cell interior.color to yellow to indicate where the number needs to be placed
                         MsgBox ("Enter Rack #")
                         .Interior.Color = RGB(255, 255, 255)        'change cell interior.color back to white
                     End With
                 Exit Sub                                            'exit sub
             End If
         End If
     Next dateRng
     
     patientCounter = 0
     For Each patientInfo In ptWS.Range("B4:E97").Cells
          If Not IsEmpty(patientInfo.Value) Then
               patientCounter = patientCounter + 1
          End If
     Next patientInfo
     With TotalPTDest
          .Value = patientCounter
     End With
     
    For exportPT = 1 To 4
        ColToMatrix ThisWorkbook.Worksheets("Import Patient Information").Range("B4:B97").Offset(0, exportPT - 1), _
                    ThisWorkbook.Worksheets("RACK " & exportPT).Range("C6")
    Next exportPT

Const RNG_RACK As String = "C6:N13"

Set rrWS = Workbooks.Open(rrFilePath).Sheets("Sheet1")        'CHANGE WORKSHEET NAME HERE
'Set rrWSSh2 = Workbooks.Open(PositiveTrackingPath).Sheets("Sheet1")   '---------------------------------------------------
    With rrWS
        rrLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
    End With
'    With rrWSSh2                                                '---------------------------------------------------
'        rrLastRowSh2 = .Cells(.Rows.Count, "A").End(xlUp).Row
'    End With                                                    '---------------------------------------------------

Set rrCol = rrWS.Range("A1:A" & rrLastRow).Cells
'Set rrSh2Col = rrWSSh2.Range("A1:A" & rrLastRowSh2).Cells  '---------------------------------------------------

Range("A1").Select

For rackWS = 1 To 4

    Set rackRng = ThisWorkbook.Worksheets("RACK " & rackWS).Range(RNG_RACK)

        rackRng.Borders.Color = RGB(0, 0, 0)
        rackRng.Borders.Weight = xlThin

    Set matchedRng = Nothing
'    Set MatchedRngSh2 = Nothing            '---------------------------------------
    For Each ptName In rackRng.Cells
'        If Not IsError(Application.Match(ptName, rrSh2Col, 0)) Then    '------------------------------------------------------------------
'
'            If MatchedRngSh2 Is Nothing Then
'                Set MatchedRngSh2 = ptName
'            Else
'                Set MatchedRngSh2 = Application.Union(ptName, MatchedRngSh2)
'            End If
'        End If                                                          '------------------------------------------------------------------
        If Not IsError(Application.Match(ptName, rrCol, 0)) Then
                                            'collect cell for later formatting
            If matchedRng Is Nothing Then
                Set matchedRng = ptName
            Else
                Set matchedRng = Application.Union(ptName, matchedRng)
            End If
        End If
        Next ptName
'        If Not MatchedRngSh2 Is Nothing Then    '------------------------------------------------------------------
'            With MatchedRngSh2.Borders
'                .Color = RGB(0, 255, 0)
'                .Weight = xlThick
'            End With
'        End If                                  '------------------------------------------------------------------
        If Not matchedRng Is Nothing Then
            With matchedRng.Borders
                .Color = RGB(0, 0, 192)
                .Weight = xlThick
            End With
        End If
    Next rackWS

rrWS.Parent.Close False 'close lookup workbook
'rrWSSh2.Parent.Close False     '--------------------------

Currentyear = Year(Date)
CurrentMonthNoYear = MonthName(Month(Now))

fName = Application.GetSaveAsFilename(InitialFileName:="X:\Resulting\Analyzed RRM Excel Files\" & Currentyear & "\" & CurrentMonthNoYear & "\" & "Reditus Resulting Macro(RRM) - ", FileFilter:="Excel Macro-Enabled Workbook (*.XLSM), *.XLSM", Title:="Save As")
If fName = False Then Exit Sub
ActiveWorkbook.SaveAs FileName:=fName

Call OptimizeCode_End


End Sub
Sub rrWBopen()

    'rrFilePath 3x


Call OptimizeCode_Begin
Dim Ret, checkifOpen As Workbook

    Set checkifOpen = Workbooks.Open(rrFilePath)
    Ret = IsWorkBookOpenNow(rrFilePath)
        
        isExit = False
        
        If checkifOpen.ReadOnly = True Then
            MsgBox ("Rerun file is currently opened by another user." & vbNewLine & vbNewLine & "Have the other user close the file and try again.")
                
                isExit = True
            Exit Sub
        ElseIf Ret = True Then
            isExit = False
        Else
            Workbooks.Open (rrFilePath)
        End If
Call OptimizeCode_End
End Sub
Sub rrWBsave()
    Call OptimizeCode_Begin
        With Workbooks(rrFileName)
            .Save
        End With
    Call OptimizeCode_End
End Sub
Sub FindName(ByVal sName As String)
'Finds and activates the first cell
'with the same content as the double-clicked cell. sName
'is the passed cell content.
Dim rColumn As Range
Dim rFind As Range
Dim rrDC As Worksheet

Set rrDC = Workbooks(rrFileName).Worksheets("Sheet1")

rrDC.Activate

'Set the range rColumn = column A
Set rColumn = Columns("A:A")

'Search column A
Set rFind = rColumn.Find(sName)

'If found the cell is activated.
If Not rFind Is Nothing Then
   rFind.Activate
Else
   'If not found activate cell A1
   MsgBox ("Patient not found.")
   Exit Sub
End If

Set rColumn = Nothing
Set rFind = Nothing

End Sub

Sub Export_Norm_RR()

Call OptimizeCode_Begin

Dim rrWS As Worksheet, rr2pWS As Worksheet
Dim rrCol As Range
Dim rr2pCol, col
Dim rrColors
Dim rrLastRow As Long
Dim c As Range, rrFileDest1 As Range
Dim rrDup, thinBorder As Range

    Set rrWS = Workbooks(rrFileName).Worksheets("Sheet1")                                 'CHANGE WORKSHEET NAME AND FILE EXTENSION
    Set rr2pWS = ThisWorkbook.Worksheets("Reruns To Pull")
        With rrWS
            rrLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
        End With
    Set rrCol = rrWS.Range("A1:A" & rrLastRow).Cells                                                    'USED TO BE rrWS.columns(1) - shortening the search range

    rrColors = Array(RGB(221, 221, 255), RGB(255, 219, 167), _
                      RGB(255, 217, 236), RGB(204, 255, 255), _
                      RGB(255, 255, 102), RGB(179, 179, 179), _
                      RGB(51, 204, 255))
                      
                      
    rr2pCol = Array("A", "D", "G", "J")
    
    Set rrFileDest1 = rrWS.Cells(Rows.Count, "A").End(xlUp).Offset(1, 0)
                                                                                                    'checking to see if any column has patients that don't have blue borders, patients don't have blue border then place header on rerun sheet
    For Each col In rr2pCol
    
        If Not IsEmpty(rr2pWS.Cells(5, col).Value) Then                                             'if 5th row in each column in rr2pCol is not empty then
            Application.FindFormat.Clear                                                            'clear fomat options
            Application.FindFormat.Borders.Weight = xlThin                                          'set find format to find only cells with thin borders, IE not blue borders
            
            Set thinBorder = rr2pWS.Range(rr2pWS.Cells(5, col), rr2pWS.Cells(Rows.Count, col)).Find("*", SearchFormat:=True) 'set the searchable range starting with row 5 to last used cell and .find only formatting of cells (cells with thin borders)
            
              If Not thinBorder Is Nothing Then                                                     'if thinBorder is not nothing then (if a thin border was found) then place the header from Reruns To Pull worksheet to the rerun file
                    With rrFileDest1
                        .Value = CStr(rr2pWS.Cells(2, col).Value & " " & rr2pWS.Cells(4, col).Value)    'Header = string together row 2 and row 4 and export to rerun sheet
                        .Interior.Color = RGB(0, 0, 0)
                        .Font.Color = RGB(255, 255, 255)
                    End With
                    Set rrFileDest1 = rrFileDest1.Offset(1, 0)
                    Else: GoTo NextIteration                                                        'if thin border was not found then go to next column - only time this happens is if there are only blue borders found in the column
                End If
            Application.FindFormat.Clear                                                            'clear find formating options so ctrl+F functions normally
        End If
                                                                                                    'Checking if the patients that have a designated rerun color & no blue border have already been exported to rerun file.  Will only export those patients who have not been exported
        For Each c In rr2pWS.Range(rr2pWS.Cells(5, col), _
                                    rr2pWS.Cells(Rows.Count, col).End(xlUp)).Cells
            If Not IsError(Application.Match(c.Interior.Color, rrColors, 0)) And c.Borders.Weight = xlThin Then     'if cell interior color is a rerun color and has thin borders, then export to column A of rerun worksheet
                rrDup = Application.Match(c, rrCol, 0)                                              'once button is clicked, check for duplication of non-bordered patients
                
                If Not IsError(rrDup) Then                                                          'if any patient with black borders are found on the rerun worksheet, don't export those
            
                Else
                With rrFileDest1                                                                     'only export patient names that have a black border that are not already on the rerun sheet - this prevents duplicate patients being put on the rerun sheet
                    .Value = c.Value
                    .Interior.Color = c.Interior.Color
                    .Font.Color = c.Font.Color
                End With
                     Set rrFileDest1 = rrFileDest1.Offset(1, 0)                                       'this button still places the header on the rerun sheet before this point is reached, this line deletes the header that is already placed.
        With rrWS.Columns(1)
            .ColumnWidth = 25
            .Font.Size = 12
            .WrapText = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlVAlignCenter
        End With
                
                End If
            End If
        Next c
NextIteration:     Next col

    MsgBox ("Reruns have been successfully exported!")
    
Call OptimizeCode_End
End Sub
Sub Export_Initial_Positives()

Dim P2PWS As Worksheet, TrackPositivesFile As Worksheet
Dim TrackingFileLastRow As Long, TrackingFileRng As Range
Dim rr2pCol, TrackPositiveDest As Range, celz As Range, thinPosBorder As Range
Dim PosColorArr As Variant

Set P2PWS = ThisWorkbook.Sheets("Positives To Pull")

Set TrackPositivesFile = Workbooks.Open(PositiveTrackingPath).Sheets("Sheet1")
With TrackPositivesFile
    TrackingFileLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
End With
Set TrackingFileRng = TrackPositivesFile.Range("A1:A" & TrackingFileLastRow).Cells
                      
    rr2pCol = Array("A", "D", "G", "J")
    
    PosColorArr = Array(RGB(255, 0, 0), RGB(179, 179, 179))
    
    Set TrackPositiveDest = TrackPositivesFile.Cells(Rows.Count, "A").End(xlUp).Offset(1, 0)
                                                                                                    'checking to see if any column has patients that don't have blue borders, patients don't have blue border then place header on rerun sheet
    For Each col In rr2pCol
    
        If Not IsEmpty(P2PWS.Cells(5, col).Value) Then                                             'if 5th row in each column in rr2pCol is not empty then
            Application.FindFormat.Clear                                                            'clear fomat options
            Application.FindFormat.Borders.Weight = xlThin                                          'set find format to find only cells with thin borders, IE not blue borders
            
            Set thinPosBorder = P2PWS.Range(P2PWS.Cells(5, col), P2PWS.Cells(Rows.Count, col)).Find("*", SearchFormat:=True) 'set the searchable range starting with row 5 to last used cell and .find only formatting of cells (cells with thin borders)
            
              If Not thinPosBorder Is Nothing Then                                                     'if thinPosBorder is not nothing then (if a thin border was found) then place the header from Reruns To Pull worksheet to the rerun file
                    With TrackPositiveDest
                        .Value = CStr(P2PWS.Cells(2, col).Value & " " & P2PWS.Cells(4, col).Value)    'Header = string together row 2 and row 4 and export to rerun sheet
                        .Interior.Color = RGB(0, 0, 0)
                        .Font.Color = RGB(255, 255, 255)
                    End With
                    Set TrackPositiveDest = TrackPositiveDest.Offset(1, 0)
                    Else: GoTo NextIteration                                                        'if thin border was not found then go to next column - only time this happens is if there are only blue borders found in the column
                End If
            Application.FindFormat.Clear                                                            'clear find formating options so ctrl+F functions normally
        End If
                                                                                                    'Checking if the patients that have a designated rerun color & no blue border have already been exported to rerun file.  Will only export those patients who have not been exported
        For Each celz In P2PWS.Range(P2PWS.Cells(5, col), _
                                    P2PWS.Cells(Rows.Count, col).End(xlUp)).Cells
            
        'DONT NEED TO MATCH COLORS TO ARRAY - INITIAL INTERIOR COLOR POSSIBILITIES ARE GOING TO BED (255,0,0) OR (179,179,179)
            If Not IsError(Application.Match(celz.Interior.Color, PosColorArr, 0)) And celz.Borders.Weight = xlThin Then     'if cell interior color is a rerun color and has thin borders, then export to column A of rerun worksheet
                rrDup = Application.Match(celz, TrackingFileRng, 0)                                              'once button is clicked, check for duplication of non-bordered patients
                
                If Not IsError(rrDup) Then                                                          'if any patient with black borders are found on the rerun worksheet, don't export those
            
                Else
                With TrackPositiveDest                                                                     'only export patient names that have a black border that are not already on the rerun sheet - this prevents duplicate patients being put on the rerun sheet
                    .Value = celz.Value
                    .Interior.Color = celz.Interior.Color
                    .Font.Color = celz.Font.Color
                End With
                     Set TrackPositiveDest = TrackPositiveDest.Offset(1, 0)                                       'this button still places the header on the rerun sheet before this point is reached, this line deletes the header that is already placed.
                With TrackPositivesFile.Columns(1)
                    .ColumnWidth = 25
                    .Font.Size = 12
                    .WrapText = True
                    .HorizontalAlignment = xlCenter
                    .VerticalAlignment = xlVAlignCenter
                End With
                
                End If
            End If
        Next celz
NextIteration:     Next col

    MsgBox ("Reruns have been successfully exported!")
    
Call OptimizeCode_End

End Sub
Sub Export_Bordered_RR()

Call OptimizeCode_Begin

Dim rrWS As Worksheet, rr2pWS As Worksheet
Dim rrCol As Range, BBpt As Range
Dim rr2pCol, col, ptInfo, rrFileMatch, rrFileDest As Range
Dim rrLastRow As Long
        
    Set rrWS = Workbooks(rrFileName).Worksheets("Sheet1")                               'CHANGE WORKSHEET NAME AND FILE EXTENSION
        With rrWS
            rrLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
        End With
    Set rrCol = rrWS.Range("A1:A" & rrLastRow).Cells                                                  'USED TO BE rrWS.columns(1) - shortening the search range
    Set rr2pWS = ThisWorkbook.Worksheets("Reruns To Pull")
    
    rr2pCol = Array("A", "D", "G", "J")                                                               'columns to be scanned and matched
    
    For Each col In rr2pCol                                                                           'loop source columns
        For Each BBpt In rr2pWS.Range(rr2pWS.Cells(5, col), _
                                         rr2pWS.Cells(Rows.Count, col).End(xlUp)).Cells
            If BBpt.Borders.Color = RGB(0, 0, 192) Then
                ptInfo = BBpt.Value                                                                                    'value to look for
                rrFileMatch = Application.Match(ptInfo, rrCol, 0)                                                      'match?
                If Not IsError(rrFileMatch) Then
                    Set rrFileDest = rrWS.Cells(rrFileMatch, Columns.Count).End(xlToLeft).Offset(0, 1)                  'get empty cell
                    rrFileDest.Value = ptInfo                                                                           'put the matched value
                    CopyFormats BBpt, rrFileDest                                                                        'transfer formatting
                    rrFileDest.Offset(0, 1).Value = CStr(rr2pWS.Cells(2, col).Value) & " " & rr2pWS.Cells(4, col).Value 'put the header from the column
                    rrFileDest.Offset(0, 1).Interior.Color = RGB(0, 0, 0)
                    rrFileDest.Offset(0, 1).Font.Color = RGB(255, 255, 255)
                    If BBpt.Font.Strikethrough = True Then
                        rrFileDest.EntireRow.Font.Strikethrough = True
                    End If
                    
                        With rrWS.Range("A:M")
                            .ColumnWidth = 25
                            .Font.Size = 12
                            .WrapText = True
                            .HorizontalAlignment = xlCenter
                            .VerticalAlignment = xlVAlignCenter
                        End With
                        
                End If
            End If
        Next BBpt
    Next col
        
        MsgBox ("Bordered reruns have been successfully exported!")
        
Call OptimizeCode_End
End Sub
Sub Export_Secondary_Positives()

Call OptimizeCode_Begin

Dim P2PCol As Range, TempPosPT As Range
Dim rr2pCol, col, ptInfo, SecondaryPosMatch, rrFileDest As Range
Dim SecondaryTrackingLastRow As Long

Dim pos2pullWS As Worksheet, SecondaryTrackingWS As Worksheet

    Set pos2pullWS = ThisWorkbook.Sheets("Positives To Pull")
    Set SecondaryTrackingWS = Workbooks.Open(PositiveTrackingPath).Sheets("Sheet1")

        With SecondaryTrackingWS
            SecondaryTrackingLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
        End With
    Set P2PCol = SecondaryTrackingWS.Range("A1:A" & SecondaryTrackingLastRow).Cells                                                  'USED TO BE rrWS.columns(1) - shortening the search range
    
    rr2pCol = Array("A", "D", "G", "J")                                                               'columns to be scanned and matched
    
    For Each col In rr2pCol                                                                           'loop source columns
        For Each TempPosPT In pos2pullWS.Range(pos2pullWS.Cells(5, col), _
                                                pos2pullWS.Cells(Rows.Count, col).End(xlUp)).Cells
            If TempPosPT.Borders.Color = RGB(0, 255, 0) Or TempPosPT.Borders.Color = RGB(0, 0, 192) Then
                ptInfo = TempPosPT.Value                                                                                    'value to look for
                SecondaryPosMatch = Application.Match(ptInfo, P2PCol, 0)                                                      'match?
                If Not IsError(SecondaryPosMatch) Then
                    Set rrFileDest = SecondaryTrackingWS.Cells(SecondaryPosMatch, Columns.Count).End(xlToLeft).Offset(0, 1)                  'get empty cell
                    rrFileDest.Value = ptInfo                                                                           'put the matched value
                    CopyFormats TempPosPT, rrFileDest                                                                        'transfer formatting
                    rrFileDest.Offset(0, 1).Value = CStr(pos2pullWS.Cells(2, col).Value) & " " & pos2pullWS.Cells(4, col).Value 'put the header from the column
                    rrFileDest.Offset(0, 1).Interior.Color = RGB(0, 0, 0)
                    rrFileDest.Offset(0, 1).Font.Color = RGB(255, 255, 255)
'                    If TempPosPT.Font.Strikethrough = True Then
'                        rrFileDest.EntireRow.Font.Strikethrough = True
'                    End If
                    
                        With SecondaryTrackingWS.Range("A:M")
                            .ColumnWidth = 25
                            .Font.Size = 12
                            .WrapText = True
                            .HorizontalAlignment = xlCenter
                            .VerticalAlignment = xlVAlignCenter
                        End With
                        
                End If
            End If
        Next TempPosPT
    Next col
        
        MsgBox ("Bordered reruns have been successfully exported!")
        
Call OptimizeCode_End

End Sub
Sub CopyFormats(cFrom As Range, cTo As Range)
    With cTo
        .Interior.Color = cFrom.Interior.Color
        .Borders.Color = cFrom.Borders.Color
        .Borders.Weight = cFrom.Borders.Weight
        .Font.Color = cFrom.Font.Color
    End With
End Sub

