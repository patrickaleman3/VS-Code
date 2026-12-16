IgnoreValidationErrors

Dim pt2996 As String = [2996]
Dim id1041 As String = [1041]
Dim id1553 As String = [1553]

'Property Type Fields
If pt2996 = "1 Unit" Then
    [16]=1
    If id1553 <> "PUD" Then
        [1553] = "1 Unit"
    End If
End If

If pt2996 = "2 Units" Then
    [1553] = "2-4 Units"
    [16]=2
End If

If pt2996 = "3-4 Units" Then
    If [#16] < 3 Or [#16] > 4 Then
        MsgBox("The number of units entered is either blank or does not fall within the range of your selection.  Please update the Subject Property Number of Units prior to updating the Property Type.")
        [2996] = PriorValue
    Else
        [1553] = "2-4 Units"
    End If
End If

If pt2996 = "Condominium" Then
    [1041] = "Condominium"
    [1553] = "Condominium"
End If

If pt2996 = "Cooperative" Then
    [1041] = "Cooperative"
    [1553] = "Cooperative"
End If

If pt2996 = "ManufacturedHousing" Then
    If id1553 <> "Manufactured Housing Single Wide" And id1553 <> "Manufactured Housing Multiwide" Then
        MsgBox("The Subject Property Type selected does not coincide with the Subject Property Type Field ID 1553.  Please update the Subject Property Type Field ID 1553 accordingly.")
        [2996] = PriorValue
    Else
        If id1041 <> "PUD" And id1041 <> "ManufacturedHomeCondoPUDCoOp" Then
            [1041] = "ManufacturedHousing"
        End If
        [603] = "Y"
    End If
End If