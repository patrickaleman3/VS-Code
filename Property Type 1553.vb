IgnoreValidationErrors

Dim id1041 As String = [1041]
Dim id1553 As String = [1553]

'Property Type Fields
'Sync up [1041] With [1553] per MLD-10075 (PJA)
If id1553 = "1 Unit" Then
    [2996] = "1 Unit"
    [16] = 1
End If

If id1553 = "2-4 Units" Then
    If [#16] > 2 Then
        [2996] = "3-4 Units"
    ElseIf [#16] = 2
        [2996] = "2 Units"
        [16] = 2
    Else
        MsgBox("The number of units entered is either blank or does not fall within the range of your selection.  Please update the Subject Property Number of Units prior to updating the Property Type.")
        [1553] = PriorValue
    End If
End If

If id1553 = "Condominium" Or id1553 = "Detached Condominium" Then
    [1041] = "Condominium"
    [2996] = "Condominium"
End If

If id1553 = "Cooperative" Then
    [1041] = "Cooperative"
    [2996] = "Cooperative"
End If

If id1553 = "PUD" Then
    If id1041 <> "ManufacturedHousing" Then
        [1041] = "PUD"
    End If
    [2996] = "1 Unit"
End If

If id1553 = "Manufactured Housing Single Wide" Or id1553 = "Manufactured Housing Multiwide" Then
    If id1041 <> "ManufacturedHousing" And id1041 <> "PUD" And id1041 <> "ManufacturedHomeCondoPUDCoOp" Then
        [1041] = "ManufacturedHousing"
    End If
    [2996] = "ManufacturedHousing"
    [603] = "Y"
End If

'Default Property Type
If id1553 = "Manufactured Housing Single Wide" Or id1553 = "Manufactured Housing Multiwide" Then
    [HMDA.X11] = "ManufacturedHousing"
Else
    [HMDA.X11] = "One-to-fourFamily"
End If

'Calculate Property Type for Optimal Blue worst case pricing based on multiple loan fields
If id1553 = "Cooperative" Or id1041 = "Cooperative" Then
    [CX.PROPTYPE.PRICING] = "Coop"
ElseIf [3315] = "Y" Then
    [CX.PROPTYPE.PRICING] = "Condotel"
ElseIf id1553 = "Manufactured Housing Single Wide" Then
    [CX.PROPTYPE.PRICING] = "Manufactured/Single-wide"
ElseIf id1553 = "Manufactured Housing Multiwide" Or id1041.startswith("M") Then
    [CX.PROPTYPE.PRICING] = "Manufactured/Double-wide"
ElseIf [3316] = "Y" Then
    [CX.PROPTYPE.PRICING] = "Non-Warrantable Condo"
ElseIf id1553 = "Condominium" Or id1041.contains("Condo") Then
    [CX.PROPTYPE.PRICING] = "Condo"
ElseIf [ULDD.X187] = "Other" Then
    [CX.PROPTYPE.PRICING] = "Modular"
ElseIf id1553 = "PUD" Or id1041 = "PUD" Then
    [CX.PROPTYPE.PRICING] = "PUD"
Else
    [CX.PROPTYPE.PRICING] = "Single Family"
End If