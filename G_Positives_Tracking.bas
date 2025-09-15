Attribute VB_Name = "G_Positives_Tracking"
Public Sub PositiveTrackingFile()

Dim PosTrackingWS As Worksheet
Dim TrackingDup, TrackingFileLastRow As Long, ColArray, RackInfo As String
Dim PosTrackingFileDest As Range, TrackingRng As Range


     Set PosTrackingWS = Workbooks(TrackingFileName).Sheets("Sheet1")

     With PosTrackingWS
          TrackingFileLastRow = .Cells(.Rows.Count, "A").End(xlUp).Row
     End With

     Set TrackingRng = PosTrackingWS.Range("A1:A" & TrackingFileLastRow).Cells               'total searchable range
     Set PosTrackingFileDest = PosTrackingWS.Cells(Rows.Count, "A").End(xlUp).Offset(1, 0)   'export destination

     ColArray = Array("A", "D", "G", "J")

     



End Sub
