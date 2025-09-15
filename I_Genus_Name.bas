Attribute VB_Name = "I_Genus_Name"
Function findGenus(NameToChange As String) As String
    If NameToChange = aVERS Then
        findGenus = "Aspergillus spp."
    ElseIf NameToChange = cPARAP Then
        findGenus = "Candida spp."
    ElseIf NameToChange = mNAN Then
        findGenus = "Microsporum spp."
    ElseIf NameToChange = tMUC Then
        findGenus = "Trichosporon spp."
    ElseIf NameToChange = tVIOL Then
        findGenus = "Trichophyton spp."
    End If
End Function
Function MLtoNUM(microbialLoad As String) As Integer
    Select Case microbialLoad
        Case "Low"
            MLtoNUM = 1
        Case "Moderate"
            MLtoNUM = 2
        Case "High"
            MLtoNUM = 3
    End Select
End Function
Function NUMtoML(nuM As Integer) As String
    Select Case nuM
        Case 1
            NUMtoML = "Low"
        Case 2
            NUMtoML = "Moderate"
        Case 3
            NUMtoML = "High"
    End Select
End Function
