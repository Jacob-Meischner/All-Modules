Attribute VB_Name = "H_Create_Table_Update_Pivot"
Sub createTable()

'     Call OptimizeCode_Begin

Dim dLastRow As Long, tableRNG As Range

'     Set tblVar = OAdataWS.ListObjects("Table1")

     With OAdataWS
          dLastRow = .Cells(.Rows.Count, "D").End(xlUp).Row
'          tblVar.Resize Range("D10:M" & dLastRow)
          Set tableRNG = OAdataWS.Range("D10:N" & dLastRow)
          .ListObjects.Add(xlSrcRange, tableRNG, , xlYes).Name = "Table1"
     End With

     With ThisWorkbook
          .RefreshAll
     End With

'Call OptimizeCode_End

End Sub
