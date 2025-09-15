VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Manual_Info_Entry 
   Caption         =   "Quick Entry Form"
   ClientHeight    =   3960
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11355
   OleObjectBlob   =   "Manual_Info_Entry.frx":0000
   ShowModal       =   0   'False
End
Attribute VB_Name = "Manual_Info_Entry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Fill_AMP_Click()
     With r2_Amp
          .Value = r1_Amp.Value
     End With
     With r3_Amp
          .Value = r1_Amp.Value
     End With
     With r4_Amp
          .Value = r1_Amp.Value
     End With
     
End Sub
Private Sub Fill_BEAD_Click()
     With r2_Bead
          .Value = r1_Bead.Value
     End With
     With r3_Bead
          .Value = r1_Bead.Value
     End With
     With r4_Bead
          .Value = r1_Bead.Value
     End With
End Sub
Private Sub Hide_Form_Click()
     Manual_Info_Entry.Hide
End Sub

Private Sub Submit_Information_Click()
     Call OptimizeCode_Begin
     
Dim r1 As Worksheet, r2 As Worksheet, r3 As Worksheet, r4 As Worksheet, rrTopull As Worksheet
Dim r1Samp As Range, r2Samp As Range, r3Samp As Range, r4Samp As Range
Dim r1Ext As Range, r2Ext As Range, r3Ext As Range, r4Ext As Range
Dim r1Ampl As Range, r2Ampl As Range, r3Ampl As Range, r4Ampl As Range
Dim r1Fisher As Range, r2Fisher As Range, r3Fisher As Range, r4Fisher As Range
Dim r1Beads As Range, r2Beads As Range, r3Beads As Range, r4Beads As Range
Dim mmLot As Range, pcrLot As Range, Quant As Range, posControlLot As Range, analyzedBy As Range

Set r1 = ThisWorkbook.Sheets("RACK 1")
Set r2 = ThisWorkbook.Sheets("RACK 2")
Set r3 = ThisWorkbook.Sheets("RACK 3")
Set r4 = ThisWorkbook.Sheets("RACK 4")
Set rrTopull = ThisWorkbook.Sheets("Reruns To Pull")

          'Sample Plate
     Set r1Samp = r1.Range("K1")
          With r1Samp
               .Value = r1_Sample.Value
          End With
     Set r2Samp = r2.Range("K1")
          With r2Samp
               .Value = r2_Sample.Value
          End With
     Set r3Samp = r3.Range("K1")
          With r3Samp
               .Value = r3_Sample.Value
          End With
     Set r4Samp = r4.Range("K1")
          With r4Samp
               .Value = r4_Sample.Value
          End With
          
          'Extracted by
     Set r1Ext = r1.Range("K2")
          With r1Ext
                .Value = r1_Extract.Value
          End With
     Set r2Ext = r2.Range("K2")
          With r2Ext
               .Value = r2_Extract.Value
          End With
     Set r3Ext = r3.Range("K2")
          With r3Ext
               .Value = r3_Extract.Value
          End With
     Set r4Ext = r4.Range("K2")
          With r4Ext
               .Value = r4_Extract.Value
          End With
          
          'Amplified by
     Set r1Ampl = r1.Range("M1")
          With r1Ampl
               .Value = r1_Amp.Value
          End With
     Set r2Ampl = r2.Range("M1")
          With r2Ampl
          .Value = r2_Amp.Value
          End With
     Set r3Ampl = r3.Range("M1")
          With r3Ampl
               .Value = r3_Amp.Value
          End With
     Set r4Ampl = r4.Range("M1")
          With r4Ampl
               .Value = r4_Amp.Value
          End With
          
          'KingFisher
     Set r1Fisher = r1.Range("M2")
          With r1Fisher
               .Value = r1_King.Value
          End With
     Set r2Fisher = r2.Range("M2")
          With r2Fisher
               .Value = r2_King.Value
          End With
     Set r3Fisher = r3.Range("M2")
          With r3Fisher
               .Value = r3_King.Value
          End With
     Set r4Fisher = r4.Range("M2")
          With r4Fisher
               .Value = r4_King.Value
          End With

          'Bead Lot
     Set r1Beads = r1.Range("H14")
          With r1Beads
               .Value = r1_Bead.Value
          End With
     Set r2Beads = r2.Range("H14")
          With r2Beads
               .Value = r2_Bead.Value
          End With
     Set r3Beads = r3.Range("H14")
          With r3Beads
               .Value = r3_Bead.Value
          End With
     Set r4Beads = r4.Range("H14")
          With r4Beads
               .Value = r4_Bead.Value
          End With
          
          'Reruns to Pull Information
     Set mmLot = rrTopull.Range("N5")
          With mmLot
               .Value = Master_Mix.Value
          End With
     Set pcrLot = rrTopull.Range("N6")
          With pcrLot
               .Value = PCR.Value
          End With
     Set Quant = rrTopull.Range("N7")
          With Quant
               .Value = QuantS.Value
          End With
     Set posControlLot = rrTopull.Range("N8")
          With posControlLot
               .Value = posLot
          End With
     Set analyzedBy = rrTopull.Range("N9")
          With analyzedBy
               .Value = Analysis.Value
          End With

     Call OptimizeCode_End
End Sub
Private Sub UserForm_Initialize()
     Call OptimizeCode_Begin
     
     Me.Top = Application.Top + (Application.UsableHeight / 1) - (Me.Height / 1.6)       'MOVE UP - Number goes towards 0
     Me.Left = Application.Left + (Application.UsableWidth / 1) - (Me.Width / 0.99)     'MOVE LEFT - Towards 0
     
     Call OptimizeCode_End
End Sub
