VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UTIQuickFilterByID 
   Caption         =   "Quick Filter"
   ClientHeight    =   9450.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4830
   OleObjectBlob   =   "UTIQuickFilterByID.frx":0000
End
Attribute VB_Name = "UTIQuickFilterByID"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub AccessionNumbersList_Click()

Dim ws As Worksheet, ha As String, alastrow As Long
Dim ColDFilter As Range

    Set ws = ThisWorkbook.Sheets("OpenArray Raw Data")
    alastrow = ws.Cells(Rows.Count, "D").End(xlUp).Row
    Set ColDFilter = ws.Range(ws.Cells(10, 4), ws.Cells(alastrow, 4))
        ha = AccessionNumbersList.Value
        ws.Range(ColDFilter.Address).AutoFilter Field:=1, Criteria1:=ha
        
    If ha = "PEC" Then
        Dim FinalResultLastRow As Long, CountRange As Range, FinalCount As Integer
        With ws
            FinalResultLastRow = .Cells(.Rows.Count, "M").End(xlUp).Row
        End With
        Set CountRange = ws.Range(ws.Cells(11, 13), ws.Cells(FinalResultLastRow, 13))
        FinalCount = Application.WorksheetFunction.CountIf(CountRange, "Detected")
        With PECSelected
            .Caption = FinalCount
        End With
    End If
End Sub
Private Sub ClearFilter_Click()
    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Sheets("OpenArray Raw Data")
    If ws.AutoFilterMode = True Then
        With ws
            .AutoFilterMode = False
        End With
    Else
    End If
ws.Range("A1").Activate
End Sub
Private Sub CloseCommandButton_Click()
Dim ws As Worksheet
    
Set ws = ThisWorkbook.Sheets("OpenArray Raw Data")

    If ws.AutoFilterMode = True Then
        With ws
            .AutoFilterMode = False
        End With
    Else
    End If
    ws.Range("A1").Activate
    Unload Me
End Sub
Private Sub ControlsListBox_Click()
Dim ws As Worksheet, ha As String, alastrow As Long
Dim ColDFilter As Range

    Set ws = ThisWorkbook.Sheets("OpenArray Raw Data")
    alastrow = ws.Cells(Rows.Count, "D").End(xlUp).Row
    Set ColDFilter = ws.Range(ws.Cells(10, 4), ws.Cells(alastrow, 4))
        ha = ControlsListBox.Value
        ws.Range(ColDFilter.Address).AutoFilter Field:=1, Criteria1:=ha
    
'    If ha = "PTC 5" Then
'        Dim c As Range, FinalCount As Long, FinalResultLastRow As Long, CountRange As Range
'            FinalResultLastRow = ws.Cells(Rows.Count, "M").End(xlUp).Row
'            Set CountRange = ws.Range(ws.Cells(11, 13), ws.Cells(FinalResultLastRow, 13)).SpecialCells(xlCellTypeVisible)
'            FinalCount = 0
'        For Each c In CountRange.Cells
'            If c.Value = "Detected" Then
'                FinalCount = FinalCount + 1
'            End If
'        Next c
'        With PTC5Label
'            .Caption = FinalCount
'            .BackColor = RGB(0, 255, 0)
'        End With
'    End If
End Sub


Private Sub InconclusiveListBox_Click()
Dim ws As Worksheet, ha As String, alastrow As Long
Dim ColDFilter As Range

    Set ws = ThisWorkbook.Sheets("OpenArray Raw Data")
    alastrow = ws.Cells(Rows.Count, "D").End(xlUp).Row
    Set ColDFilter = ws.Range(ws.Cells(10, 4), ws.Cells(alastrow, 4))
        ha = InconclusiveListBox.Value
        ws.Range(ColDFilter.Address).AutoFilter Field:=1, Criteria1:=ha
End Sub

Private Sub Rerun_Patient_Target_Click()
Dim RerunInfo As Variant, AccessionNumber As String, SingleTarget As String
Dim ImptInfo As Worksheet, Rerun2Pull As Worksheet
Dim FindFullID As Range, Rerun2PullLastRow As Long, Rerun2PullDest As Range

Set ImptInfo = ThisWorkbook.Sheets("Import Patient Information")
Set Rerun2Pull = ThisWorkbook.Sheets("Reruns To Pull")

If Selection.Column = 4 And (Selection.Columns.Count = 2) And (Selection.Rows.Count = 1) Then
    RerunInfo = Selection.Value
    AccessionNumber = RerunInfo(1, 1)
    SingleTarget = RerunInfo(1, 2)
    
    Set FindFullID = ImptInfo.Range("B10:C103").Find(AccessionNumber) 'Patient name, accession number, & Spec ID
    If Not (FindFullID Is Nothing) And AccessionNumber <> "PEC" Then
        If FindFullID.Column = 2 Then
            With Rerun2Pull
                Rerun2PullLastRow = .Cells(.Rows.Count, "C").End(xlUp).Row
                Set Rerun2PullDest = .Range("C" & Rerun2PullLastRow).Offset(1, -2)
                With Rerun2PullDest
                    .Value = FindFullID.Value
                End With
                With Rerun2PullDest.Offset(0, 1)
                    .Value = Trim(FindFullID.Offset(0, -1).Value)
                End With
                With Rerun2PullDest.Offset(0, 2)
                    .Value = SingleTarget
                End With
            End With
        ElseIf FindFullID.Column = 3 Then
            With Rerun2Pull
                Rerun2PullLastRow = .Cells(.Rows.Count, "F").End(xlUp).Row
                Set Rerun2PullDest = .Range("F" & Rerun2PullLastRow).Offset(1, -2)
                With Rerun2PullDest
                    .Value = FindFullID.Value
                End With
                With Rerun2PullDest.Offset(0, 1)
                    .Value = Trim(FindFullID.Offset(0, -2).Value)
                End With
                With Rerun2PullDest.Offset(0, 2)
                    .Value = SingleTarget
                End With
            End With
        End If
    Else
        MsgBox ("Patient name was not found on 'Import Patient Information' Worksheet." & vbNewLine & vbNewLine & "Verify the rack number for the highlighted Accession number")
        Exit Sub
    End If
Else
    MsgBox "Select only one Accession Number and one Target to be rerun."
End If
End Sub

'Private Sub InconclusiveListBox_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
'InconclusiveListBox.Selected(InconclusiveListBox.ListIndex) = False
'End Sub
Public Sub UserForm_Initialize()

Dim ws As Worksheet, lastrow As Long, AccNumberArray As Variant, i As Long, ArrayCount1 As Integer, ArrayCount2 As Integer, ControlsArray As Variant
Dim PEC As String, NEC As String, NTC As String, PTC5 As String
Dim PTC1 As String, PTC2 As String, PTC3 As String, PTC4 As String
Dim SerialNumberLastRow As Long, SerialNumArray As Variant, SerialNumCount As Long
Dim ArrayCount3 As Integer, InconArray As Variant, ResultColumnCount As Long, SampleID As Range, j As Long
Dim InconclCount As Long, NotDCount As Long, DetectedCount As Long


    Me.Top = Application.Top + (Application.UsableHeight / 1) - (Me.Height / 1.45)        'loads userform to left side of screen where excel is located - MOVE LEFT - Number goes towards 0
    Me.Left = Application.Left + (Application.UsableWidth / 1) - (Me.Width / 0.5)     'adjusting me.height & me.width manipulates height + width. - MOVE LEFT - Towards 0

    Set ws = ThisWorkbook.Sheets("OpenArray Raw Data")

    AccessionNumbersList.Clear
    ControlsListBox.Clear
    InconclusiveListBox.Clear
    
        PEC = "PEC"
        NEC = "NEC"
        NTC = "NTC"
        PTC5 = "PTC 5"
        PTC1 = "PTC 1"
        PTC2 = "PTC 2"
        PTC3 = "PTC 3"
        PTC4 = "PTC 4"
        
        ReDim AccNumberArray(1 To 300) As Variant
        ReDim ControlsArray(1 To 80) As Variant
        
        lastrow = ws.Cells(Rows.Count, "D").End(xlUp).Row
        ArrayCount1 = 1
        ArrayCount2 = 1
                'LOAD ACCESSION NUMBERS + CONTROL NAMES INTO RESPECTIVE LISTBOX
        For i = 11 To lastrow
            If Application.WorksheetFunction.CountIf(ws.Range(ws.Cells(i, 4), ws.Cells(lastrow, 4)), ws.Cells(i, 4)) = 1 Then 'if duplicate items exist in list, only load 1 of the duplicate items to the array
                If ws.Cells(i, 4).Value <> PEC And ws.Cells(i, 4).Value <> NEC And ws.Cells(i, 4).Value <> NTC _
                    And ws.Cells(i, 4).Value <> PTC5 And ws.Cells(i, 4).Value <> PTC1 And ws.Cells(i, 4).Value <> PTC2 _
                    And ws.Cells(i, 4).Value <> PTC3 And ws.Cells(i, 4).Value <> PTC4 Then       'specify what you don't want loaded into the array
                    AccNumberArray(ArrayCount1) = ws.Cells(i, 4).Value
                    ArrayCount1 = ArrayCount1 + 1
                ElseIf ws.Cells(i, 4).Value = PEC Or ws.Cells(i, 4).Value = NEC Or ws.Cells(i, 4).Value = NTC Or ws.Cells(i, 4).Value = PTC5 _
                    Or ws.Cells(i, 4).Value = PTC1 Or ws.Cells(i, 4).Value = PTC2 Or ws.Cells(i, 4).Value = PTC3 Or ws.Cells(i, 4).Value = PTC4 Then
                    ControlsArray(ArrayCount2) = ws.Cells(i, 4).Value
                    ArrayCount2 = ArrayCount2 + 1
                End If
            End If
        Next i
        
        ReDim Preserve AccNumberArray(1 To ArrayCount1 - 1)
        ReDim Preserve ControlsArray(1 To ArrayCount2 - 1)
        AccessionNumbersList.List = AccNumberArray
        ControlsListBox.List = ControlsArray
    
        'LOAD INCONCLUSIVE ACCESSION NUMBERS INTO RESPECTIVE LISTBOX
        ResultColumnCount = ws.Cells(Rows.Count, "M").End(xlUp).Row
        InconclCount = 0
        NotDCount = 0
        DetectedCount = 0
        ArrayCount3 = 1
        j = 0
        
        ReDim InconArray(1 To 100) As Variant
    
        For j = 11 To ResultColumnCount Step 2
            If ws.Cells(j, 13).Value = "Inconclusive" Then
                Set SampleID = ws.Cells(j, 13).Offset(0, -9)
                InconArray(ArrayCount3) = SampleID.Value
                InconclCount = InconclCount + 1
                ArrayCount3 = ArrayCount3 + 1
            ElseIf ws.Cells(j, 13).Value = "Not Detected" Then
                NotDCount = NotDCount + 1
            ElseIf ws.Cells(j, 13).Value = "Detected" Then
                DetectedCount = DetectedCount + 1
            End If
        Next j
        If ArrayCount3 = 1 Then
            InconArray(ArrayCount3) = "No Inconclusive Targets Found"
        Else
            ReDim Preserve InconArray(1 To ArrayCount3 - 1)
            InconclusiveListBox.List = InconArray
        End If
        
        With Not_Detected_Label
            .Caption = NotDCount
        End With
        With Detected_Label
            .Caption = DetectedCount
        End With
        With Inconclusive_Label
            .Caption = InconclCount
        End With
        
        
        'LOAD ALL OPENARRAY SERIAL NUMBERS
'        SerialNumberLastRow = ws.Cells(Rows.Count, "I").End(xlUp).Row
'        ReDim SerialNumArray(1 To 4) As String
'        SerialNumCount = 1
'
'        For i = 11 To SerialNumberLastRow
'            If Application.WorksheetFunction.CountIf(ws.Range(ws.Cells(i, 9), ws.Cells(SerialNumberLastRow, 9)), ws.Cells(i, 9)) = 1 Then
'                SerialNumArray(SerialNumCount) = ws.Cells(i, 9).Value
'                SerialNumCount = SerialNumCount + 1
'            End If
'        Next i
'            ReDim Preserve SerialNumArray(1 To 4)
'
'        With OpenArraySN1
'            .Caption = SerialNumArray(1)
'        End With
'        With OpenArraySN2
'            If SerialNumArray(2) = "" Then
'                .Caption = ""
'            Else
'                .Caption = SerialNumArray(2)
'            End If
'        End With
'        With OpenArraySN3
'            If SerialNumArray(3) = "" Then
'                .Caption = ""
'            Else
'                .Caption = SerialNumArray(3)
'            End If
'        End With
'        With OpenArraySN4
'            If SerialNumArray(4) = "" Then
'                .Caption = ""
'            Else
'                .Caption = SerialNumArray(4)
'            End If
'        End With
'
'    With PTC5Label
'        .Caption = ""
'    End With
    
End Sub
