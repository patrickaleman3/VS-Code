IgnoreValidationErrors

Dim channel As String = [CX.BRANCHCHANNEL]
Dim lnType As String = [1172]
Dim prod As String = [1401]
Dim lienPos As String = [420]
Dim purp As String = [19]
Dim pairs As Integer = [4460]
Dim fee As Decimal = 0
Dim numBorr As Integer = [CX.BOT.BORROWERCOUNT]
Dim convBPFee As Decimal = 0

If lnType = "Conventional" Then
    convBPFee = 146.00 * pairs
End If

'Conventional (3/28 ML: Updated to include CO state $1.60 per borrower)
If [14] <> "CO" And
    lnType = "Conventional" And Not prod.ToLower.Contains("invadv") And lienPos <> "SecondLien" Then
    fee = (40.00 * numBorr) + (109.05 * pairs) + convBPFee
Else If [14] = "CO" And
    lnType = "Conventional" And Not prod.ToLower.Contains("invadv") And lienPos <> "SecondLien" Then
    fee = (40.00 * numBorr) + (1.60 * numBorr) + (109.05 * pairs) + convBPFee
End If

'FHA (3/28 ML: Updated to include FHA scenarios - Full Doc add $15.00 per borrower, If CO state include $1.60)
If lnType = "FHA" And [MORNET.X67] = "FullDocumentation" Then
    If ([14] = "CO" And IsEmpty([Log.MS.Date.Approval])) Or (Not IsEmpty([Log.MS.Date.Approval]) And [AUSF.X1] = "DU")
        fee = (40.00 * numBorr) + (1.60 * numBorr) + (15.00 * numBorr) + (109.05 * pairs)
    Else If ([14] <> "CO" And IsEmpty([Log.MS.Date.Approval])) Or (Not IsEmpty([Log.MS.Date.Approval]) And [AUSF.X1] = "DU")
        fee = (40.00 * numBorr) + (15.00 * numBorr) + (109.05 * pairs)
    Else If ([14] = "CO" And (Not IsEmpty([Log.MS.Date.Approval])) And [AUSF.X1] <> "DU")
        fee = (40.00 * numBorr) + (1.60 * numBorr) + (109.05 * pairs)
    Else If ([14] <> "CO" And (Not IsEmpty([Log.MS.Date.Approval])) And [AUSF.X1] <> "DU")
        fee = (40.00 * numBorr) + (109.05 * pairs)
    End If
End If

If fee = 0 Then
    If [14] = "CO" Then
        fee = (40.00 * numBorr) + (109.05 * pairs) + (1.60 * numBorr)
    Else
        fee = (40.00 * numBorr) + (109.05 * pairs)
    End If
End If

[640] = fee
[624] = "CoreLogic Credco"