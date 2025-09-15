VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Import_Pt_Rack1_Click()
    ImportPT ("RACK 1")
End Sub
Private Sub Import_Pt_Rack2_Click()
    ImportPT ("RACK 2")
End Sub
Private Sub Import_Pt_Rack3_Click()
    ImportPT ("RACK 3")
End Sub
Private Sub Import_Pt_Rack4_Click()
    ImportPT ("RACK 4")
End Sub
Private Sub Import_Info_Click()
    Call Import_PT_To_Racks
End Sub
Private Sub Quick_Entry_Click()
     Manual_Info_Entry.Show (0)
End Sub
Private Sub View_Update_Notes_Click()
     Update_Notes.Show (0)
End Sub
