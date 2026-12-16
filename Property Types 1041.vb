IgnoreValidationErrors

Dim id1041 As String = [1041]
Dim id1553 As String = [1553]

'Property Type Fields
'Sync up [1553] With [1041] per MLD-10075 (PJA)
If (id1041 = "Attached" Or id1041 = "Detached") And [#16] <= 1 Then
    [1553] = "1 Unit"
ElseIf (id1041 = "Attached" Or id1041 = "Detached") And [#16] > 1 Then
    [1553] = "2-4 Units"
ElseIf id1041 = "Condominium" Or id1041 = "HighRiseCondominium" Or id1041 = "DetachedCondo" Then
    [1553] = "Condominium"
ElseIf id1041 = "PUD" And id1553 <> "2-4 Units" And Not id1553.Contains("Manuf") Then
    [1553] = "PUD"
ElseIf id1041 = "Cooperative" Then
    [1553] = "Cooperative"
ElseIf (id1041 = "ManufacturedHousing" Or id1041 = "MHSelect") And Not id1553.Contains("Manuf") And id1553 <> "PUD" Then
    [1553] = "Manufactured Housing Multiwide"
ElseIf id1041 = "ManufacturedHomeCondoPUDCoOp" And Not id1553.Contains("Manuf") And id1553 <> "PUD" And Not id1553.Contains("Condo") Then
    [1553] = "Manufactured Housing Multiwide"
End If

'Manufactured Home Property Type (MLD-8938)
If id1041 = "ManufacturedHousing" Or id1041 = "ManufacturedHomeCondoPUDCoOp" Or id1041 = "MHSelect" Then
    [963] = "PermanentFoundation"
Else [963] = "Other"
End If

'MLD-4603 Default Construction Method Type on non-manufactured properties
If Not id1553.Contains("Manufactured") Then
    [ULDD.X187] = "Site Built"
End If

'Section of the Act Defaults (KS111316)
'Set Section of the Act dropdown
If [1172] = "FHA" And [1401].Contains("203K") Then
    [1039] = "203K"
ElseIf ([1172] = "FHA" And [1881] <> "C.Sec184") And ([1172] = "FHA" And Not [1401].Contains("203K")) Then
    [1039] = "203B"
ElseIf [1881] = "C.Sec184" Then
    [1039] = "184"
Else
    [1039] = ""
End If

'Calculate Property Type For Optimal Blue worst Case pricing based on multiple loan fields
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