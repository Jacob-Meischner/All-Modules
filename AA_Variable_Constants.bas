Attribute VB_Name = "AA_Variable_Constants"
'aFUM, aNIGE, aTER, aVERS, cALB, cPARAP, mAUD, mCAN, mGYP, mNAN, tBEIG, tMUC, tINT, tRUB, tSOUD, tTON, tVIOL, aSPP, cLUN, eFLOC, fSOL, gCAND, nMAN, pONY, sBREV, sSCAB, zSPP, aSTR, sDIM, fXENO
Public Property Get varStorage() As Worksheet
    Set varStorage = ThisWorkbook.Sheets("Target Variables")
End Property
Function aFUM() As Range
     Set aFUM = varStorage.Range("B1:B31").Find("A. fumigatus", LookIn:=xlValues)
'     MsgBox aFUM.Address
End Function
Function aNIGE() As Range
     Set aNIGE = varStorage.Range("B1:B31").Find("A. niger", LookIn:=xlValues)
'     MsgBox aNIGE.Address
End Function
Function aTER() As Range
     Set aTER = varStorage.Range("B1:B31").Find("A. terreus", LookIn:=xlValues)
'     MsgBox aTER.Address
End Function
Function aVERS() As Range
     Set aVERS = varStorage.Range("B1:B31").Find("A. versicolor", LookIn:=xlValues)
'     MsgBox aVERS.Address
End Function
Function cALB() As Range
     Set cALB = varStorage.Range("B1:B31").Find("C. albicans", LookIn:=xlValues)
'     MsgBox cALB.Address
End Function
Function cPARAP() As Range
     Set cPARAP = varStorage.Range("B1:B31").Find("C. parapsilosis", LookIn:=xlValues)
'     MsgBox cPARAP.Address
End Function
Function mAUD() As Range
     Set mAUD = varStorage.Range("B1:B31").Find("M. audouinii", LookIn:=xlValues)
'     MsgBox mAUD.Address
End Function
Function mCAN() As Range
     Set mCAN = varStorage.Range("B1:B31").Find("M. canis", LookIn:=xlValues)
'     MsgBox mCAN.Address
End Function
Function mGYP() As Range
     Set mGYP = varStorage.Range("B1:B31").Find("M. gypseum", LookIn:=xlValues)
'     MsgBox mGYP.Address
End Function
Function mNAN() As Range
     Set mNAN = varStorage.Range("B1:B31").Find("M. nanum", LookIn:=xlValues)
'     MsgBox mNAN.Address
End Function
Function tBEIG() As Range
     Set tBEIG = varStorage.Range("B1:B31").Find("T. beigelii", LookIn:=xlValues)
'     MsgBox tBEIG.Address
End Function
Function tMUC() As Range
     Set tMUC = varStorage.Range("B1:B31").Find("T. mucoides", LookIn:=xlValues)
'     MsgBox tMUC.Address
End Function
Function tINT() As Range
     Set tINT = varStorage.Range("B1:B31").Find("T. interdigitale", LookIn:=xlValues)
'     MsgBox tINT.Address
End Function
Function tRUB() As Range
     Set tRUB = varStorage.Range("B1:B31").Find("T. rubrum", LookIn:=xlValues)
'     MsgBox tRUB.Address
End Function
Function tSOUD() As Range
     Set tSOUD = varStorage.Range("B1:B31").Find("T. soudanense", LookIn:=xlValues)
'     MsgBox tSOUD.Address
End Function
Function tTON() As Range
     Set tTON = varStorage.Range("B1:B31").Find("T. tonsurans", LookIn:=xlValues)
'     MsgBox tTON.Address
End Function
Function tVIOL() As Range
     Set tVIOL = varStorage.Range("B1:B31").Find("T. violaceum", LookIn:=xlValues)
'     MsgBox tVIOL.Address
End Function
Function aSPP() As Range
     Set aSPP = varStorage.Range("B1:B31").Find("Alternaria spp.", LookIn:=xlValues)
'     MsgBox aSPP.Address
End Function
Function cLUN() As Range
     Set cLUN = varStorage.Range("B1:B31").Find("C. lunata", LookIn:=xlValues)
'     MsgBox cLUN.Address
End Function
Function eFLOC() As Range
     Set eFLOC = varStorage.Range("B1:B31").Find("E. floccosum", LookIn:=xlValues)
'     MsgBox eFLOC.Address
End Function
Function fSOL() As Range
     Set fSOL = varStorage.Range("B1:B31").Find("F. solani", LookIn:=xlValues)
'     MsgBox fSOL.Address
End Function
Function gCAND() As Range
     Set gCAND = varStorage.Range("B1:B31").Find("G. candidum", LookIn:=xlValues)
'     MsgBox gCAND.Address
End Function
Function nMAN() As Range
     Set nMAN = varStorage.Range("B1:B31").Find("N. mangiferae", LookIn:=xlValues)
'     MsgBox nMAN.Address
End Function
Function pONY() As Range
     Set pONY = varStorage.Range("B1:B31").Find("P. onychis", LookIn:=xlValues)
'     MsgBox pONY.Address
End Function
Function sBREV() As Range
     Set sBREV = varStorage.Range("B1:B31").Find("S. brevicaulis", LookIn:=xlValues)
'     MsgBox sBREV.Address
End Function
Function sSCAB() As Range
     Set sSCAB = varStorage.Range("B1:B31").Find("S. scabiei", LookIn:=xlValues)
'     MsgBox sSCAB.Address
End Function
Function zSPP() As Range
     Set zSPP = varStorage.Range("B1:B31").Find("Zygosaccharomyces spp.", LookIn:=xlValues)
'     MsgBox zSPP.Address
End Function
Function aSTR() As Range
     Set aSTR = varStorage.Range("B1:B31").Find("A. strictum", LookIn:=xlValues)
'     MsgBox aSTR.Address
End Function
Function sDIM() As Range
     Set sDIM = varStorage.Range("B1:B31").Find("S. dimidiatum", LookIn:=xlValues)
'     MsgBox sDIM.Address
End Function
Function fXENO() As Range
     Set fXENO = varStorage.Range("B1:B31").Find("F-Xeno", LookIn:=xlValues)
'     MsgBox fXENO.Address
End Function
