Attribute VB_Name = "E_Rerun_File_Code"
Public isExit As Boolean
Public Property Get rrFilePath() As String
    rrFilePath = "X:\Resulting\FluV19\" & MonthName(Month(Now)) & " " & Year(Date) & " - FRM Rerun Sheet.xlsx"
End Property
Public Property Get rrFileName() As String
    rrFileName = MonthName(Month(Now)) & " " & Year(Date) & " - FRM Rerun Sheet.xlsx"
End Property
'Public Property Get TrackingFile() As String
'     TrackingFile = "C:\Users\jacob\OneDrive\Desktop\10-17-21\FluVid\Tracking Information"
'End Property
'Public Property Get TrackingFileName() As String
'     TrackingFileName = "Tracking Information"
'End Property
Sub Import_PT_To_Racks()

Call OptimizeCode_Begin

Dim ptWS As Worksheet, rrWS As Worksheet
Dim dateRng As Range
Dim ptName As Range, rackRng As Range
Dim rrCol As Range
Dim rackWS As Long, exportPT As Long, rrLastRow As Long
Dim fName As Variant
Dim Currentyear As String, CurrentMonthNoYear As String
Dim MatchRow As Variant, MatchRng As Range

Currentyear = Year(Date)
CurrentMonthNoYear = MonthName(Month(Now))

Set ptWS = ThisWorkbook.Worksheets("Import Patient Information")

For Each dateRng In ptWS.Range("B4:E4")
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
                    .Interior.Color = xlNone        'change cell interior.color back to white
                End With
            Exit Sub                                            'exit sub
        End If
    End If
Next dateRng
    
    For exportPT = 1 To 4
        SendToRacks ThisWorkbook.Worksheets("Import Patient Information").Range("B7:B100").Offset(0, exportPT - 1), _
                    ThisWorkbook.Worksheets("RACK " & exportPT).Range("C6")
    Next exportPT

Const RNG_RACK As String = "C6:N13"

Set rrWS = Workbooks.Open(rrFilePath).Sheets("Sheet1")
With rrWS
    rrLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
End With
Set rrCol = rrWS.Range("A1:A" & rrLastRow).Cells

Range("A1").Select

For rackWS = 1 To 4

    Set rackRng = ThisWorkbook.Worksheets("RACK " & rackWS).Range(RNG_RACK)
        
        rackRng.Borders.Color = RGB(0, 0, 0)
        rackRng.Borders.Weight = xlThin
        
    Set MatchRng = Nothing
     For Each ptName In rackRng.Cells
          MatchRow = Application.Match(ptName, rrCol, 0)
          If Not IsError(MatchRow) Then
'               Set MatchRng = rrWS.Cells(MatchRow, 1)
            If MatchRng Is Nothing Then
                Set MatchRng = ptName
            Else
                Set MatchRng = Application.Union(ptName, MatchRng)
            End If
'               If MatchRng.Interior.Color = invalidColor Then
'                    With ptName.Borders
'                         .Color = invalidColor
'                         .Weight = xlThick
'                    End With
'               ElseIf MatchRng.Interior.Color = posclusterColor Then
'                    With ptName.Borders
'                         .Color = posclusterColor
'                         .Weight = xlThick
'                    End With
'               Else
'                    With ptName.Borders
'                         .Color = clng(bordercolor)
'                         .Weight = xlThick
'                    End With
'               End If
          End If
     Next ptName
     If Not MatchRng Is Nothing Then
        With MatchRng.Borders
            .Color = CLng(BorderColor)                'RGB(102, 0, 102)
            .Weight = xlThick
        End With
     End If
Next rackWS

rrWS.Parent.Close False 'close lookup workbook

Call OptimizeCode_End

fName = Application.GetSaveAsFilename(InitialFileName:="X:\Resulting\FluV19\Analyzed FRM Files\" & Currentyear & "\" & CurrentMonthNoYear & "\" & "FluV19 Resulting Macro(FRM) - ", FileFilter:="Excel Macro-Enabled Workbook Binary (*.XLSB), *.XLSB", Title:="Save As")
If fName = False Then Exit Sub
ActiveWorkbook.SaveAs FileName:=fName

End Sub
Sub UTIrrWBopen()

Call OptimizeCode_Begin
    Dim Ret
    Dim checkifOpen As Workbook
    
    Set checkifOpen = Workbooks.Open(rrFilePath)
    Ret = IsWorkBookOpenNow(rrFilePath)
        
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
Sub rrWBSave()
    Call OptimizeCode_Begin
        With Workbooks(rrFileName)
            .Save
        End With
    Call OptimizeCode_End
End Sub
'Sub TrackingFileWBOpen()
'     Call OptimizeCode_Begin
'
'     Dim NotOpen, FileOpen As Workbook
'
'     Set FileOpen = Workbooks.Open(TrackingFile)
'
'     If FileOpen.ReadOnly = True Then
'
'     ElseIf NotOpen = True Then
'
'     Else
'          Workbooks.Open (TrackingFile)
'     End If
'
'     Call OptimizeCode_End
'End Sub

'Sub FindName(ByVal sName As String)
''Finds and activates the first cell
''with the same content as the double-clicked cell. sName
''is the passed cell content.
'Dim rColumn As Range
'Dim rFind As Range
'Dim rrDC As Worksheet
'
'Set rrDC = Workbooks(rrFileName).Worksheets("Sheet1")
'
'rrDC.Activate
'
''Set the range rColumn = column A
'Set rColumn = Columns("A:A")
'
''Search column A
'Set rFind = rColumn.Find(sName)
'
''If found the cell is activated.
'If Not rFind Is Nothing Then
'   rFind.Activate
'Else
'   'If not found activate cell A1
'   MsgBox ("Patient not found.")
'   Exit Sub
'End If
'
'Set rColumn = Nothing
'Set rFind = Nothing
'
'End Sub
Sub Export_Norm_RR()

Call OptimizeCode_Begin

Dim rrWS As Worksheet, rr2pWS As Worksheet
Dim rr2pCol, col, rrColors, rrDup
Dim rrLastRow As Long
Dim c As Range, rrFileDest1 As Range
Dim thinBorder As Range, rrCol As Range
Dim RackNumber As String, RackDate As String

     Set rrWS = Workbooks(rrFileName).Worksheets("Sheet1")                                 'CHANGE WORKSHEET NAME AND FILE EXTENSION
     Set rr2pWS = ThisWorkbook.Worksheets("Reruns To Pull")
     
        With rrWS
            rrLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
        End With
        
     Set rrCol = rrWS.Range("A1:A" & rrLastRow).Cells                                                    'USED TO BE rrWS.columns(1) - shortening the search range
     
    rrColors = Array(CLng(sars2Color), CLng(infAinfBColor), _
                    CLng(infAsars2Color), CLng(infBsars2Color), _
                    CLng(infAinfBsars2Color), CLng(invalidColor), CLng(posclusterColor), _
                    CLng(analyticalrecheckColor), CLng(RSVinfbColor), CLng(RSVinfaColor), _
                    CLng(RSVsars2Color), CLng(RSVinfainfbColor), CLng(RSVinfasars2Color), _
                    CLng(RSVinfbsars2Color), CLng(RSVinfainfbsars2Color), CLng(rerackColor))
                      
                      
    rr2pCol = Array("A", "D", "G", "J")
    
    Set rrFileDest1 = rrWS.Cells(Rows.Count, "A").End(xlUp).Offset(1, 0)

    For Each col In rr2pCol
        
        If Not IsEmpty(rr2pWS.Cells(5, col).Value) Then                                             'if 5th row in each column in rr2pCol is not empty then
            Application.FindFormat.Clear                                                            'clear fomat options
            Application.FindFormat.Borders.Weight = xlThin                                          'set find format to find only cells with thin borders, IE not blue borders
            
            Set thinBorder = rr2pWS.Range(rr2pWS.Cells(5, col), rr2pWS.Cells(100, col)).Find("*", SearchFormat:=True) 'set the searchable range starting with row 5 to last used cell and .find only formatting of cells (cells with thin borders)
            
                If Not thinBorder Is Nothing Then                                                     'if thinBorder is not nothing then (if a thin border was found) then place the header from Reruns To Pull worksheet to the rerun file
                    RackNumber = rr2pWS.Cells(4, col)
                    RackDate = Left(rr2pWS.Cells(2, col).Value, (InStr(rr2pWS.Cells(2, col).Value, "  ")) - 1) 'Trims DATE  TIME value in A2
                    With rrFileDest1
                        .Value = RackDate & " " & RackNumber
                        .Interior.Color = RGB(0, 0, 0)
                        .Font.Color = RGB(255, 255, 255)
                    End With
                    Set rrFileDest1 = rrFileDest1.Offset(1, 0)
                    Else: GoTo NextIteration                                                        'if thin border was not found then go to next column - only time this happens is if there are only blue borders found in the column
                End If
            Application.FindFormat.Clear                                                            'clear find formating options so ctrl+F functions normally and doesn't save any format search information
        End If
                                                                                                    'Checking if the patients that have a designated rerun color & no blue border have already been exported to rerun file.  Will only export those patients who have not been exported
        For Each c In rr2pWS.Range(rr2pWS.Cells(5, col), rr2pWS.Cells(Rows.Count, col).End(xlUp)).Cells
            If Not IsError(Application.Match(c.Interior.Color, rrColors, 0)) And c.Borders.Weight = xlThin Then     'if cell interior color is a rerun color and has thin borders, then export to column A of rerun worksheet
                rrDup = Application.Match(c, rrCol, 0)                                              'once button is clicked, check for duplication of non-bordered patients
                If Not IsError(rrDup) Then                                                          'if any patient with black borders are found on the rerun worksheet, don't export those
            
                Else
                    With rrFileDest1            'Export ALL rerun Patient ID's to Rerun Sheet
                        .Value = c.Value
                        .Interior.Color = c.Interior.Color
                        .Font.Color = c.Font.Color
                    End With
                    Set rrFileDest1 = rrFileDest1.Offset(1, 0)                                       'this button still places the header on the rerun sheet before this point is reached, this line deletes the header that is already placed.
                End If
            End If
        Next c
NextIteration:     Next col
        With rrWS.Columns("A")
            .ColumnWidth = 25
            .Font.Size = 12
            .WrapText = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlVAlignCenter
        End With
'     Call PositiveTrackingFile
     
    MsgBox ("Reruns have been successfully exported!")
    
Call OptimizeCode_End
End Sub

Sub Export_Bordered_RR()

Call OptimizeCode_Begin

Dim rrWS As Worksheet, rr2pWS As Worksheet
Dim rrCol As Range, BBpt As Range
Dim rr2pCol, col, ptInfo, rrFileMatch, rrFileDest As Range
Dim rrLastRow As Long, RackNum As String, RDate As String
        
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
            If BBpt.Borders.Color = CLng(BorderColor) Then
                ptInfo = BBpt.Value                                                                                    'value to look for
                rrFileMatch = Application.Match(ptInfo, rrCol, 0)                                                      'match?
                If Not IsError(rrFileMatch) Then
                    RackNum = rr2pWS.Cells(4, col)     'rack number
                    RDate = Left(rr2pWS.Cells(2, col).Value, (InStr(rr2pWS.Cells(2, col).Value, "  ")) - 1)   'Trims rack date to isolate date from time
                    Set rrFileDest = rrWS.Cells(rrFileMatch, Columns.Count).End(xlToLeft).Offset(0, 1)                  'get empty cell
                    rrFileDest.Value = ptInfo                                                                           'put the matched value
                    CopyFormats BBpt, rrFileDest                                                                        'transfer formatting
                    rrFileDest.Offset(0, 1).Value = RDate & " " & RackNum
                    rrFileDest.Offset(0, 1).Interior.Color = RGB(0, 0, 0)
                    rrFileDest.Offset(0, 1).Font.Color = RGB(255, 255, 255)
                    If BBpt.Font.Strikethrough = True Then
                        rrFileDest.EntireRow.Font.Strikethrough = True
                    End If
                    
'                    With rrWS.Range("A:M")
'                        .ColumnWidth = 25
'                        .Font.Size = 12
'                        .WrapText = True
'                        .HorizontalAlignment = xlCenter
'                        .VerticalAlignment = xlVAlignCenter
'                    End With
                        
                End If
            End If
        Next BBpt
    Next col
            With rrWS.Range("B:M")
                .ColumnWidth = 25
                .Font.Size = 12
                .WrapText = True
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlVAlignCenter
            End With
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

