'Government Loans
If [1172] = "FHA" Or [1172] = "VA" Or [1172] = "FarmersHomeAdministration" Then
[CX.ASF.ATRQMTYPE] = IIf([1172]="FarmersHomeAdministration","USDA",[1172]) & IIf([QM.X25]="Yes"," Safe Harbor QM"," HIgher Priced QM")
'Conventional, NQM, Seconds prior to General QM
Else If [#CX.GQM.MAXAPR] = 0 Then
If [QM.X23] = "Exempt" Then
[CX.ASF.ATRQMTYPE] = "Exempt from ATR"
Else If [QM.X23] = "General ATR" Or [QM.X124] = "does" Then
[CX.ASF.ATRQMTYPE] = "Non-QM"
Else If [QM.X23] = "Qualified Mortgage" And [QM.X25] = "Yes" Then
[CX.ASF.ATRQMTYPE] = "Safe Harbor QM (43-Q)"
Else If [QM.X23] = "Qualified Mortgage" And [QM.X25] <> "Yes" Then
[CX.ASF.ATRQMTYPE] = "Higher Priced QM (43-Q)"
Else
[CX.ASF.ATRQMTYPE] = "QM Error"
End If
'Conventional, NQM, Seconds after General QM
Else If [#CX.GQM.MAXAPR] > 0 Then
If [QM.X23] = "Exempt" Or ([1401].StartsWith("N") And [1811] = "Investor") Then
[CX.ASF.ATRQMTYPE] = "Exempt from ATR"
'Non-QM if exceeding QM Fees or exceeding QM APR or Interest Only Term
Else If [QM.X124] = "does" Or [#799] > [#CX.GQM.MAXAPR] Or [#1177] > 0 Then
[CX.ASF.ATRQMTYPE] = "Non-QM"
'QM if passing fee and APR test and not Interest Only Term and Safe Harbor
Else If [QM.X124] = "does not" And [#799] <= [#CX.GQM.MAXAPR] And [#420] = 0 And [#799] <= [#QM.X61] Then
[CX.ASF.ATRQMTYPE] = "Safe Harbor QM (APOR)"
Else If [QM.X124] = "does not" And [#799] <= [#CX.GQM.MAXAPR] And [#420] = 0 And [#799] > [#QM.X61] Then
[CX.ASF.ATRQMTYPE] = "Higher Priced QM (APOR)"
Else
[CX.ASF.ATRQMTYPE] = "General QM Error"
End If
End If
'End ASF Override Loop for ATR/QM Type code
End If