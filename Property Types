IgnoreValidationErrors

'Property Type Fields
'Sync up [1553] With [1041] per MLD-10075 (PJA)
If ([1041] = "Attached" Or [1041] = "Detached") And [#16] <= 1 Then
    [1553] = "1 Unit"
ElseIf ([1041] = "Attached" Or [1041] = "Detached") And [#16] > 1 Then
    [1553] = "2-4 Units"
ElseIf [1041] = "Condominium" Or [1041] = "HighRiseCondominium" Then
    [1553] = "Condominium"
ElseIf [1041] = "DetachedCondo" Then
    [1553] = "Detached Condominium"
ElseIf [1041] = "PUD" And [1553] <> "2-4 Units" Then
    [1553] = "PUD"
ElseIf [1041] = "Cooperative" Then
    [1553] = "Cooperative"
ElseIf ([1041] = "ManufacturedHousing" Or [1041] = "ManufacturedHomeCondoPUDCoOp" Or [1041] = "MHSelect") And Not [1553].Contains("Manuf") And [1553] <> "PUD" Then
    [1553] = "Manufactured Housing Multiwide"
End If

'Manufactured Home Property Type (MLD-8938)
If [1041] = "ManufacturedHousing" Or [1041] = "ManufacturedHomeCondoPUDCoOp" Or [1041] = "MHSelect" Then
    [963] = "PermanentFoundation"
Else [963] = "Other"
End If

'MLD-4603 Default Construction Method Type on non-manufactured properties
If Not [1553].Contains("Manufactured") Then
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
If [1553] = "Cooperative" Or [1041] = "Cooperative" Then
    [CX.PROPTYPE.PRICING] = "Coop"
Else
    If [3315] = "Y" Then
        [CX.PROPTYPE.PRICING] = "Condotel"
    Else
        If [1553] = "Manufactured Housing Single Wide" Then
            [CX.PROPTYPE.PRICING] = "Manufactured/Single-wide"
        Else
            If [1553] = "Manufactured Housing Multiwide" Or [1041].startswith("M") Then
                [CX.PROPTYPE.PRICING] = "Manufactured/Double-wide"
            Else
                If [3316] = "Y" Then
                    [CX.PROPTYPE.PRICING] = "Non-Warrantable Condo"
                Else
                    If [1553] = "Condominium" Or [1041].contains("Condo") Then
                        [CX.PROPTYPE.PRICING] = "Condo"
                    Else
                        If [ULDD.X187] = "Other" Then
                            [CX.PROPTYPE.PRICING] = "Modular"
                        Else
                            If [1553] = "PUD" Or [1041] = "PUD" Then
                                [CX.PROPTYPE.PRICING] = "PUD"
                            Else
                                [CX.PROPTYPE.PRICING] = "Single Family"
                            End If