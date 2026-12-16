IgnoreValidationErrors

Dim qmQual As String = [QM.X124]
Dim hoepaQual As String = [S32DISC.X49]
Dim product As String = [1401]
Dim pos As String = [420]
Dim loanType As String = [1172]
Dim docType As String = [MORNET.X67]
Dim propType As String = [1041]
Dim state As String = [14]

[CX.QMVERIFICATION.DISCNEEDED]=Nothing
[CX.QMVERIFICATIONFEESUPDATE]=""
[CX.QMVERIFDISCALLOWEDINSTATE]=Nothing

'Determine Max Discount Allowed in state
[CX.QMVERIFDISCALLOWEDINSTATE]=IIf(Match(state,"AL","AR","DC","DE","FL","GA","IL","IN","KY","LA","MD","ME","MI","MN","MO","MS","MT","NC","NE","NH","NJ","NY","OH","PA","RI","SC","TN","VA","WV")>=0,250,IIf(state="WI",750,Nothing))

'Determine HOEPA Test Pass
If ([#CX.QMVERIFDISCALLOWEDINSTATE]<=0 And Match(state,"AZ","CA","CO","KS","ND","NV","TX") < 0) Or IsEmpty([3152]) Then
    [CX.QMVERIFICATIONTEST]=""

Else If (product.StartsWith("N") Or pos = "SecondLien" Or (loanType = "VA" And docType = "FullDocumentation") _
    Or (loanType = "FHA" And propType.Contains("Manuf"))) And hoepaQual = "does not" Then
        [CX.QMVERIFICATIONTEST]="PASS"
    
'Else Determine QM Test Pass
Else If (((loanType = "Conventional" And Not product.StartsWith("N")) Or (loanType = "VA" And product.Contains("IRRRL"))) _
    Or loanType = "FarmersHomeAdministration" Or (loanType = "FHA" And Not propType.Contains("Manuf"))) And qmQual = "does not" Then
        [CX.QMVERIFICATIONTEST]="PASS"

'Else add discount and determine if Pass/Fail
Else If (qmQual = "does" Or hoepaQual = "does") Then
    
    'Determine Discount
    If [#CX.QMVERIFDISCALLOWEDINSTATE]<=0 Or IsEmpty([3152]) Then
        [CX.QMVERIFICATION.DISCNEEDED]=Nothing
    ElseIf (loanType="VA" And Not product.Contains("IRRRL") And [MORNET.X67]="FullDocumentation") Or pos = "SecondLien" Or (loanType = "FHA" And propType.Contains("Manuf")) Or product.StartsWith("N") Or product.StartsWith("J") Then
        If [#S32DISC.X48]>0 And [#S32DISC.X101]>0 And [#S32DISC.X48]-[#S32DISC.X101]>0 Then
            [CX.QMVERIFICATION.DISCNEEDED]=[#S32DISC.X48]-[#S32DISC.X101]
        ElseIf [#S32DISC.X48]>0 And [#S32DISC.X101]>0 And [#S32DISC.X48]-[#S32DISC.X101]<=0 Then
            [CX.QMVERIFICATION.DISCNEEDED]=0
        Else
            [CX.QMVERIFICATION.DISCNEEDED]=Nothing
        End If
    Else
        If [#S32DISC.X48]>0 And [#QM.X121]>0 And [#S32DISC.X48]-[#QM.X121]>0 Then
            [CX.QMVERIFICATION.DISCNEEDED]=[#S32DISC.X48]-[#QM.X121]
        ElseIf [#S32DISC.X48]>0 And [#QM.X121]>0 And [#S32DISC.X48]-[#QM.X121]<=0 Then
            [CX.QMVERIFICATION.DISCNEEDED]=0
        Else
            [CX.QMVERIFICATION.DISCNEEDED]=Nothing
        End If
    End If

    'Determine QM Test PASS/FAIL
    If IsEmpty([3152]) Then '[#CX.QMVERIFDISCALLOWEDINSTATE]<=0 Or 
        [CX.QMVERIFICATIONTEST]=""
    ElseIf [#CX.QMVERIFICATION.DISCNEEDED]>[#CX.QMVERIFDISCALLOWEDINSTATE] Or Match(state,"AZ","CA","CO","KS","ND","NV","TX") >= 0 Then
        [CX.QMVERIFICATIONTEST]="FAIL"
    ElseIf [#CX.QMVERIFICATION.DISCNEEDED]<=[#CX.QMVERIFDISCALLOWEDINSTATE] Then
        [CX.QMVERIFICATIONTEST]="PASS"
    Else
        [CX.QMVERIFICATIONTEST]=""
    End If

Else
    'Do nothing'

End If

'Determine if Fee needs to be updated
If [CX.QMVERIFICATIONTEST]="" Then
	[CX.QMVERIFICATIONFEESUPDATE]=""
ElseIf [#CX.QMVERIFICATION.DISCNEEDED]>0 And [#CX.QMVERIFDISCALLOWEDINSTATE]>0 And [#CX.QMVERIFICATION.DISCNEEDED]<[#CX.QMVERIFDISCALLOWEDINSTATE] Then
	[CX.QMVERIFICATIONFEESUPDATE]="Y"
ElseIf [#CX.QMVERIFICATION.DISCNEEDED]<=0 And [#CX.QMVERIFDISCALLOWEDINSTATE]>0 And [#CX.QMVERIFICATION.DISCNEEDED]<[#CX.QMVERIFDISCALLOWEDINSTATE] Then
	[CX.QMVERIFICATIONFEESUPDATE]="N"
ElseIf [#CX.QMVERIFICATION.DISCNEEDED]>0 And [#CX.QMVERIFDISCALLOWEDINSTATE]>0 And [#CX.QMVERIFICATION.DISCNEEDED]>[#CX.QMVERIFDISCALLOWEDINSTATE] Then
	[CX.QMVERIFICATIONFEESUPDATE]="N"
Else
	[CX.QMVERIFICATIONFEESUPDATE]=""
End If

Dim bal As Decimal = [#CX.QMVERIFICATION.DISCNEEDED]
Dim maxallowdisc As Decimal = [#CX.QMVERIFDISCALLOWEDINSTATE]

If bal <= maxallowdisc Then

	If bal>=[#NEWHUD2.X3039] Then 
	bal=bal-[#NEWHUD2.X3039]
	[CX.DISC.SETTLEMENTFEE]=0
	Else
	bal=[#NEWHUD2.X3039]-bal
	[CX.DISC.SETTLEMENTFEE]=bal
    bal=0
	End If
	
	If bal>=[#NEWHUD2.X3072] Then
	bal=bal-[#NEWHUD2.X3072]
	[CX.DISC.CLOSINGFEE]=0
	Else
	bal=[#NEWHUD2.X3072]-bal
	[CX.DISC.CLOSINGFEE]=bal
    bal=0
	End If
	
	If bal>=[#CX.ORIG.SEARCHABSTRACTFEE] Then
	bal=bal-[#CX.ORIG.SEARCHABSTRACTFEE]
	[CX.DISC.SEARCHABSTRACTFEE]=0
	Else
	bal=[#CX.ORIG.SEARCHABSTRACTFEE]-bal
	[CX.DISC.SEARCHABSTRACTFEE]=bal
    bal=0
	End If
	
	If bal>=[#CX.ORIG.NOTARYFEE] Then
	bal=bal-[#CX.ORIG.NOTARYFEE]
	[CX.DISC.NOTARYFEE]=0
	Else
	bal=[#CX.ORIG.NOTARYFEE]-bal
	[CX.DISC.NOTARYFEE]=bal
    bal=0
	End If
	
Else

    [CX.DISC.SETTLEMENTFEE]=Nothing
    [CX.DISC.CLOSINGFEE]=Nothing
    [CX.DISC.SEARCHABSTRACTFEE]=Nothing
    [CX.DISC.NOTARYFEE]=Nothing
	
End If