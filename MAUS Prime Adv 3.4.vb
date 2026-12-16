'Prime Advantage M-AUS logic for all occupancy types version 3.4
ignorevalidationerrors
Dim MaxLoan As Decimal = 0
Dim MinLoan As Decimal = 0
Dim MaxLTV As Decimal = 0
Dim MaxCLTV As Decimal = 0
Dim MaxHRatio As Decimal = 0
Dim MaxTRatio As Decimal = 0
Dim MinReserves As Integer = 0
Dim MinResidual As Decimal = 0
Dim MaxCash As Decimal = 0
Dim MaxGift As Decimal = 0
Dim Value As Decimal = 0
Dim CreditGrade As String = ""
Dim CreditGradeBK As Integer
Dim CreditGradeFC As Integer
Dim CreditGradeSS As Integer
Dim CreditGradeDIL As Integer
Dim CreditGradeLates As Integer
Dim CreditGradeFICO As Integer
Dim Exception As String = ""
Dim Eligibility As String = ""
Dim Message As String = ""
Dim Ineligible As String = ""
Dim History As String = ""
Dim Properties As Integer = 0
Dim IneligibleDTI As Integer = 0
Dim IneligibleLTV As Integer = 0
Dim IneligibleCredit As Integer = 0
Dim IneligibleCollateral As Integer = 0
Dim IneligibleOther As Integer = 0
Dim State As String = [14]
Dim Purpose As String = [19]

ignorevalidationerrors
'Set MAUS Guideline Version Number
[CX.MUS.VERSION] = "3.4"
[CX.MATRIX.VERSION] = "5.4"
[CX.GUIDELINE.VERSION] = "5.2"

'Clear MAUS Status and set to Manual UW
[CX.MUS.ELIGIBILITY] = ""
[1543] = "Manual Underwriting"

'Calculate Residual Income
Fields.Lock("1325")
[1325] = [#1389] - [#1742]

'Calc Cashout Plus Debt Consolidation Amount
If Purpose <> "Purchase" And [#142] <= 0 Then
    [ULDD.RefinanceCashOutAmount] = -[#142]+[#PREQUAL.X250]
End If
'Set Housing Event Seasoning Method (use end date of Appl, Closing, or Note)
[CX.MUS.SEASONINGEND] = "Closing"

'Asset Conversion Ineligibility Message
If [#CX.AD.INCOMEUSED] > 0 And [CX.MUS.INCTYPE] = "" Then
    Ineligible = Ineligible & "Asset Conversion Income is not allowed on Standard Documentation, please clear Asset Conversion income from the Verification of Other Income screen or change the Doc Type to one that allows Asset Conversion." & vbcrLF
    IneligibleOther = IneligibleOther + 1
End If

'Calc BK Eligibility
If Not isempty([2568]) And [2568] <> "None" And isempty([2569]) Then
    Ineligible = Ineligible & "Ineligible: Bankruptcy indicated with no Finalized date." & CHR(13)
Else If [#CX.MUS.BKMONTHS] < 48 And Not isempty([2569]) Then
    Ineligible = Ineligible & "Ineligible Credit: Bankruptcy discharged/dismissed within 48 months." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc FC Eligibility
If [2339]="Y" And isempty([2571]) Then
    Ineligible = Ineligible & "Ineligible Credit: Foreclosure indicated with no Satisfied date." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If [#CX.MUS.FCMONTHS] < 48 And Not isempty([2571]) Then
    Ineligible = Ineligible & "Ineligible Credit: Foreclosure satisfied within 48 months." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc SS/Mod Eligibility
If [#CX.MUS.SSMONTHS] < 48 And Not isempty([CX.UW.SHORTSALE]) Then
    Ineligible = Ineligible & "Ineligible Credit: Short Sale/Mod completed within 48 months." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc DIL Eligibility
If [#CX.MUS.DILMONTHS] < 48 And Not isempty([CX.UW.DEEDINLIEU]) Then
    Ineligible = Ineligible & "Ineligible Credit: 120-day/Deed-in-Lieu completed within 48 months." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Mortgage Late Eligibility 0x30 max
'MLD-8489 PJA - Allow 1/30 late in last 12 months
If [#2558] > 1 Or [#2559]+[#2560]+[#2561]>0 Then
    Ineligible = Ineligible & "Ineligible Credit: Mortgage lates exceed program requirements." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc FICO Eligibility
If [#VASUMM.X23] < 660 Then
    Ineligible = Ineligible & "Ineligible Credit: Primary Wage Earner FICO below minimum 660." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If
If ([#VASUMM.X23] < 700 Or [#353] > 80) And [#1177] > 0 Then
    Ineligible = Ineligible & "Ineligible Credit: Interest Only product does not allow FICO below 700 or LTV > 80%." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'1/16/2025 MLD-8855: Borrowers must have at least one FICO above 660
If ([CX.UWEXCEPTCREDIT1] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Or ([CX.UWEXCEPTCREDIT2] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Then
    If (Not isempty([4004#1]) And Max([#60#1], [#1452#1], [#1415#1]) < 660) Or (Not isempty([4000#2]) And Max([#67#2], [#1450#2], [#1414#2]) < 660) Or (Not isempty([4004#2]) And Max([#60#2], [#1452#2], [#1415#2]) < 660) Or (Not isempty([4000#3]) And Max([#67#3], [#1450#3], [#1414#3]) < 660) Or (Not isempty([4004#3]) And Max([#60#3], [#1452#3], [#1415#3]) < 660) Or (Not isempty([4000#4]) And Max([#67#4], [#1450#4], [#1414#4]) < 660) Or (Not isempty([4004#4]) And Max([#60#4], [#1452#4], [#1415#4]) < 660) Or (Not isempty([4000#5]) And Max([#67#5], [#1450#5], [#1414#5]) < 660) Or (Not isempty([4004#5]) And Max([#60#5], [#1452#5], [#1415#5]) < 660) Or (Not isempty([4000#6]) And Max([#67#6], [#1450#6], [#1414#6]) < 660) Or (Not isempty([4004#6]) And Max([#60#6], [#1452#6], [#1415#6]) < 660) Then
        Ineligible = Ineligible & "Ineligible Credit: All Co-Borrowers must meet the minimum FICO Requirements (CFA 500, CFA+ 620, CPA 660)" & CHR(13)
        IneligibleCredit = IneligibleCredit + 1
    End If
End If

'Third Party Written VOE Condition
If [CX.MUS.INCTYPE] = "Third-Party Written VOE" Then
    Message = Message & "Condition: CMS may issue an initial decision using a hand-written or TPO-provided Written VOE, but must obtain an automated or third-party Written VOE directly from the service provider for the final income calculation." & vbcRLF
End If

'No Credit Grade
[2343] = "N/A"

'Declining Market reduces Max LTV and CLTV by 5%
If [CX.AA.LPNEIGHBORHOOD] = "Declining" Then
    MaxLTV = MaxLTV - 5
    MaxCLTV = MaxCLTV - 5
    Eligibility = Eligibility & "Max LTV reduced by 5% due to Declining Markets in Subject Property area." & CHR(13)
End If


'Elgiblity for Rural Area and CCM Review Date
If [3314] = "Y" And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
    Eligibility = Eligibility & "Eligible Collateral: Appraisal(s) must be reviewed by CCM due to rural property location" & vbcrLF
End If

    

'2nd Appraisal Eligiblity

If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
    If [@Log.MS.Date.FINAL CONDS IN] = DateTime.MinValue Then
        If [#MORNET.X92] > 0 And [#MORNET.X92] <= 2.5 And [#353] <= 80 And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0 Then
            If IsEmpty([CX.COLLATERALUWCOMPLDT])
                Eligibility = Eligibility & "Eligible: CU Completed Date must be provided" & vbCRLF
            End If
            
            If Not IsEmpty([2358]) Then
                Eligibility = Eligibility & "Eligible: Review Type must be ""Blank""" & vbCRLF
            End If
            
            If Not IsEmpty([2361]) Then
                Eligibility = Eligibility & "Eligible: Review Value must be ""Blank"""  & vbCRLF
            End If
        End If
        If (([#MORNET.X92] <= 0 Or [#MORNET.X92] > 2.5 Or [#353] > 80) And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0) Then
            If ([2358] = "" Or [2358] = "CCM") And ([2358] <> "Desk" And [2358] <> "Drive By" And [2358] <> "Full") Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be ""Desk"", ""Full"", or ""Drive By"" when CU Score is Blank or greater than 2.5 or LTV is greater than 80%" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If [#2361] <= 0.00  Then
                Eligibility = Eligibility & "Eligible: Review Value must be provided"  & vbCRLF
            End If
            If [@2360] = DateTime.MinValue Then
                Eligibility = Eligibility & "Eligible: Review Completed Date must be provided"  & vbCRLF
            End If
        End If
        If ([#2] > 2000000 Or [#CX.APPRAISERVAL2ND] > 0) Then
            If [2358] <> "Full" Then
                Eligibility = Eligibility & "Eligible: Review Type must be ""Full""" & vbCRLF
            End If
            'Disabled with MLD-9739 ML
            'If ([@2353] > [@CX.SECONDAPPCMPLT] And [#2361] <> [#2355]) Or ([@2353] < [@CX.SECONDAPPCMPLT] And [#2361] <> [#CX.APPRAISERVAL2ND]) Then
                'Eligibility = Eligibility & "Eligible: Review Value must be the most recent of the Appraised Values" & vbCRLF
            'End If
            'If ([@2353] > [@CX.SECONDAPPCMPLT] And [@2360] <> [@2353]) Or ([@2353] < [@CX.SECONDAPPCMPLT] And [@2360] <> [@CX.SECONDAPPCMPLT]) Then
                'Eligibility = Eligibility & "Eligible: Review Date must be the most recent of the Appraisal dates" & vbCRLF
            'End If
            If ([#CX.APPRAISERVAL2ND] <=0 And [#356] > [#2355]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] < [#2355] And [#356] > [#CX.APPRAISERVAL2ND]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] > [#2355] And [#356] > [#2355])
                Eligibility = Eligibility & "Eligible: Appraised Value must be the lower of the 1st Appraised Value or the 2nd Appraised Value" & vbCRLF
            End If
        End If
        
        If ([#356] >= 2000000 Or [#CX.APPRAISERVAL2ND] >= 2000000) And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
            Eligibility = Eligibility & "Eligible: Carrington Capital Management (CCM) Review Date must be provided" & vbCRLF
        End If
        'Disabled with MLD-9739 ML
        'If [#356] <> [#2355] And [#356] <> [#CX.APPRAISERVAL2ND] And [#356] <> [#2361] Then
        '    Eligibility = Eligibility & "Eligible: Appraised Value must be equal to 1st Appraised Value, 2nd Appraised Value, or Review Value" & vbCRLF
        'End If
    End If
End If




If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
    If [@Log.MS.Date.FINAL CONDS IN] <> DateTime.MinValue Then
        If [#MORNET.X92] > 0 And [#MORNET.X92] <= 2.5 And [#353] <= 80 And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0 Then
            If [@CX.COLLATERALUWCOMPLDT] = DateTime.MinValue Then
                Ineligible = Ineligible & "Ineligible Collateral: CU Completed Date must be provided" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If Not IsEmpty([2358]) Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be Blank" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If Not IsEmpty([2361]) Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Value must be Blank" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
        End If
        
        If (([#MORNET.X92] <= 0 Or [#MORNET.X92] > 2.5 Or [#353] > 80) And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0) Then
            If ([2358] = "" Or [2358] = "CCM") And ([2358] <> "Desk" And [2358] <> "Drive By" And [2358] <> "Full") Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be ""Desk"", ""Full"", or ""Drive By"" when CU Score is Blank or greater than 2.5 or LTV is greater than 80%" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If [#2361] <= 0.00 Or IsEmpty([2361]) Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Value must be provided" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If [@2360] = DateTime.MinValue Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Completed Date must be provided" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
        End If
        
        
        If ([#2] > 2000000 Or [#CX.APPRAISERVAL2ND] > 0) Then
            If [2358] <> "Full" Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be Full" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            'Disabled with MLD-9739 ML
            'If ([@2353] > [@CX.SECONDAPPCMPLT] And [#2361] <> [#2355]) Or ([@2353] < [@CX.SECONDAPPCMPLT] And [#2361] <> [#CX.APPRAISERVAL2ND]) Then
                'Ineligible = Ineligible & "Ineligible Collateral: Review Value must be the most recent of the Appraised Values" & vbCRLF
                'IneligibleCollateral = IneligibleCollateral + 1
            'End If
            'Disabled with MLD-9739 ML
            'If ([@2353] > [@CX.SECONDAPPCMPLT] And [@2360] <> [@2353]) Or ([@2353] < [@CX.SECONDAPPCMPLT] And [@2360] <> [@CX.SECONDAPPCMPLT]) Then
                'Ineligible = Ineligible & "Ineligible Collateral: Review Date must be the most recent of the Appraisal dates" & vbCRLF
                'IneligibleCollateral = IneligibleCollateral + 1
            'End If
            If ([#CX.APPRAISERVAL2ND] <=0 And [#356] > [#2355]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] < [#2355] And [#356] > [#CX.APPRAISERVAL2ND]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] > [#2355] And [#356] > [#2355])
                Ineligible = Ineligible & "Ineligible Collateral: Appraised Value must be the lower of the 1st Appraised Value or the 2nd Appraised Value" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
        End If
        
        
        If ([#356] >= 2000000 Or [#CX.APPRAISERVAL2ND] >= 2000000) And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
            Ineligible = Ineligible & "Ineligible Collateral: Carrington Capital Management (CCM) Review Date must be provided" & vbCRLF
            IneligibleCollateral = IneligibleCollateral + 1
        End If
        'Disabled with MLD-9739 ML
        'If [#356] <> [#2355] And [#356] <> [#CX.APPRAISERVAL2ND] And [#356] <> [#2361] Then
            'Ineligible = Ineligible & "Ineligible Collateral: Appraised Value must be equal to 1st Appraised Value, 2nd Appraised Value, or Review Value" & vbCRLF
            'IneligibleCollateral = IneligibleCollateral + 1
        'End If
        
        If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
            If [@Log.MS.Date.Final Conds In]= DateTime.MinValue And [#CX.APPRAISERVAL2ND] > 0 And [@CX.SECONDAPPCMPLT] = DateTIme.MinValue  Then
                Eligibility = Eligibility & "Eligible: 2nd Appraisal Completed Date required" & vbcrLF
            End If
        End If
        
        If [@Log.MS.Date.Final Conds In] <> DateTime.MinValue And [#CX.APPRAISERVAL2ND] > 0 And [@CX.SECONDAPPCMPLT] = DateTIme.MinValue  Then
            Ineligible = Ineligible & "Ineligible Collateral: 2nd Appraisal Completed Date required" & vbCRLF
            IneligibleCollateral = IneligibleCollateral + 1
        End If
    End If
End If

'2nd Appraisal CTC eligibility MLD-9739
If [@CX.SECONDAPPCMPLT] <> DateTime.MinValue And [@2353] > [@CX.SECONDAPPCMPLT] Then
    If IsEmpty([LOG.MS.Date.Clear to Close]) Then
        Eligibility = Eligibility & "Eligible: The Appraisal Completed Date must be on or before the Second Appraisal Completed Date" & vbCRLF
    Else If Not IsEmpty([Log.MS.Date.CLEAR TO CLOSE]) Then
        Ineligible = Ineligible & "Ineligible Collateral: The Appraisal Completed Date must be on or before the Second Appraisal Completed Date" & vbCRLF
    End If
End If



'Set Thresholds
MaxLoan = 3500000
[PREQUAL.X202] = MaxLoan
If [#2] > MaxLoan Then
    Ineligible = Ineligible & "Ineligible Credit: Loan Amount exceeds maximum loan amount." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Min Loan is $100k for all
MinLoan = 100000
[CX.MUS.MINLOAN] = MinLoan
If [#2] < MinLoan Then
    Ineligible = Ineligible & "Ineligible Credit: Loan Amount below minimum loan amount." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'ITIN Eligibility Updates
If [CX.ITININDICATOR] = "Y" And [19] = "Cash-Out Refinance" Then
    Ineligible = Ineligible & "Ineligible Other: Cash-Out Refinances are not permissible on ITIN Loans" & vbcRLF
    IneligibleOther = IneligibleOther + 1
End If

If [CX.ITININDICATOR] = "Y" And [19] <> "Cash-Out Refinance" And [#VASUMM.X23] < 660 Then
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 660." & vbcRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Vesting ITIN Eligibility
If [CX.VESTING.LLC] = "X" And [1811] <> "Investor" Then
    Ineligible = Ineligible & "Ineligible: Vesting under LLC is available only for Non-Agency Investment Properties." & vbcRLF
End If

Dim notApplicableVOL As Boolean = False
For volCount As Integer = 1 To 45
    Dim vType = Fields("FL" & volCount.ToString("D2") & "08")
    Dim vToBePaid = Fields("FL" & volCount.ToString("D2") & "18")
    If vToBePaid = "Y" And Not (vType = "MortgageLoan" Or vType = "HELOC" Or vType = "Taxes" Or vType = "TaxLien" Or vType = "CollectionsJudgementsAndLiens") Then
        notApplicableVOL = True
        Exit For
    End If
Next

If [CX.VESTING.LLC] = "X" And notApplicableVOL Then
    Ineligible = Ineligible & "Ineligible: Only property-related liens may be paid off when vesting under LLC, verify payoff Account Types on VOL." & vbcRLF
End If

If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") Then
    Eligibility = Eligibility & "Eligible: LTV Is reduced by 5% For ITIN borrowers With a gift of equity. See guidelines For additional requirements." & vbcRLF
End If

If [CX.ITININDICATOR] <> “Y” And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") Then
    Eligibility = Eligibility & "Eligible: Borrowers With a gift of equity are limited To Cash Out LTVs. See guidelines For additional requirements." & vbcRLF
End If

'ITIN Max LTV Updates
'MLD-8489 PJA - Update Minimum Fico on ITIN loans
If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] <> "GiftOfPropertyEquity" Or [URLARGG0218] <> "GiftOfPropertyEquity") And Purpose <> "Cash-Out Refinance" Then
    If [#2] <= 1500000 Then
        If ([1811] = "PrimaryResidence" Or [1811] = "SecondHome") Then
            If [#vasumm.x23] >= 760 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 740 Then
                MaxLTV = 80 'Previously 75
            Else If [#vasumm.x23] >= 720 Then
                MaxLTV = 80 'Previously 70
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 80 'Previously 65
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 75 'New per MLD-8489
            End If
        End If
        If [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 65
            End If
        End If
    Else If [#2] > 1500000 And [#2] <= 2000000 Then
        If ([1811] = "PrimaryResidence" Or [1811] = "SecondHome")Then
            If [#vasumm.x23] >= 760 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 740 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 60
            End If
        End If
        If [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 60
            End If
        End If
    End If
End If

If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") And Purpose <> "Cash-Out Refinance" Then
    If [#2] <= 1500000 Then
        If ([1811] = "PrimaryResidence" Or [1811] = "SecondHome") Then
            If [#vasumm.x23] >= 760 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 740 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 720 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 70
            End If
        End If
        If [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 60
            End If
        End If
    Else If [#2] > 1500000 And [#2] <= 2000000 Then
        If ([1811] = "PrimaryResidence" Or [1811] = "SecondHome")Then
            If [#vasumm.x23] >= 760 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 740 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 720 Then
                MaxLTV = 60
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 55
            End If
        End If
        If [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 60
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 55
            End If
        End If
    End If


'MaxLTV is based on Loan Size, FICO, Purpose, Doc Type and Prop Type and Occupancy
'Max LTV logic for Primary Residence and Second Home <= $1.5M
'MLD-8489 PJA - Update Minimum Fico on Non-ITIN loans
Else If [#2] <= 1500000 Then
    'Full Doc Cash Out - MUS.INCTYPE empty
    If isempty([CX.MUS.INCTYPE]) And Purpose = "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 65
            Else
                MaxLTV = 0
            End If
        End If
        'Alt Doc Cash Out - MUS.INCTYPE not empty (all options mean Alt Doc)
    Else If Not isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 65
            Else
                MaxLTV = 0
            End If
        End If
        'Full Doc Puchase & R/T
    Else If isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 90
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 85
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 85 'Previously 80
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 80 'Previously 75
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 75
            Else
                MaxLTV = 0
            End If
        End If
        'Alt Doc Puchase & R/T
    Else If Not isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 90
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 85
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 85 'Previously 80
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 80 'Previously 75
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 75
            Else
                MaxLTV = 0
            End If
        End If
    End If
    
    'Start LTV Max for Loan Size between $1.5M+ and $2M
Else If [#2] <= 2000000 Then
    'Full Doc Cash Out
    If isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 65
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 60
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        End If
        'Alt Doc Cash Out
    Else If Not isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 65
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 60
            Else If [#vasumm.X23] >= 660 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        End If
        'Full Doc Purchase & R/T
    Else If isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 85
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 80 'Previously 75
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        End If
        'Alt Doc Purchase & R/T
    Else If Not isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 85
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 80 'Previously 75
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        End If
    End If
    
    'Start LTV Max for Loan Size between 2M - 3M
Else If [#2] <= 3000000 Then
    'Full Doc Cash Out
    If isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#VASUMM.X23] >= 720 Then
                MaxLTV = 65
            Else If [#VASUMM.X23] >= 700 Then
                MaxLTV = 65
            Else If [#VASUMM.X23] >= 680 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        End If
        'Alt Doc Cash Out
    Else If Not isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 65
            Else If [#VASUMM.X23] >= 680 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        End If
        'Full Doc Puchase & R/T
    Else If isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 65
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#VASUMM.X23] >= 720 Then
                MaxLTV = 75
            Else If [#VASUMM.X23] >= 700 Then
                MaxLTV = 75
            Else If [#VASUMM.X23] >= 680 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        End If
        'Alt Doc Puchase & R/T
    Else If Not isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 75
            Else If [#VASUMM.X23] >= 680 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            If [#VASUMM.X23] >= 720 Then
                MaxLTV = 75
            Else If [#VASUMM.X23] >= 700 Then
                MaxLTV = 75
            Else If [#VASUMM.X23] >= 680 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        End If
    End If
    
    'Start LTV Max for Loan Size between 3M-3.5M
Else If [#2] <= 3500000 Then
    'Full Doc Cash Out
    If isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            MaxLTV = 0
        End If
        'Alt Doc Cash Out
    Else If Not isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            MaxLTV = 0
        End If
        'Full Doc Puchase & R/T
    Else If isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            MaxLTV = 0
        End If
        'Alt Doc Puchase & R/T
    Else If Not isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 700 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        ElseIf [1811] = "Investor" Then
            MaxLTV = 0
        End If
    End If
    
    'End Loan Size groups
End If

'Primary Res cap
If [1811] = "PrimaryResidence" And [#16] >= 2 And [#16] <=4 Then
    MaxLTV = MaxLTV - 5
    Eligibility = Eligibility & "Max LTV capped at " & MaxLTV & " for 2-4 Units." & CHR(13)
End If
If [1811] = "PrimaryResidence" And ([#16] = 3 Or [#16] = 4) And MaxLTV > 80 Then
    MaxLTV = 80
    Eligibility = Eligibility & "Max LTV capped at " & MaxLTV & " for 3-4 Units." & vbCRLF
End If

'Second Homes (1 Unit Only) Maximum LTV = 80% (Purchase & RT); 70% (Cash Out)
If [1811] = "SecondHome" And [#16] = 1 And Purpose <> "Cash-Out Refinance" And MaxLTV > 80 Then
    MaxLTV = 80
    Eligibility = Eligibility & "Max LTV capped at 80% for 1 unit Second Homes Purchase & RT." & CHR(13)
ElseIf [1811] = "SecondHome" And [#16] = 1 And Purpose = "Cash-Out Refinance" And MaxLTV > 70 Then
    MaxLTV = 70
    Eligibility = Eligibility & "Max LTV capped at 70% for 1 unit Second Homes Cash Out." & CHR(13)
End If

'Investment Properties 3-4 Units = Maximum 70% LTV
If [1811] = "Investor" And ([#16] = 3 Or [#16] = 4) And MaxLTV > 70 Then
    MaxLTV = 70
    Eligibility = Eligibility & "Max LTV capped at " & MaxLTV & " for 3-4 Units." & CHR(13)
End If

'Int Only has max LTV 80%
If [#1177] > 0 And MaxLTV > 80 Then
    MaxLTV = 80
    Eligibility = Eligibility & "Max LTV capped at 80% for Interest Only." & CHR(13)
End If

'MLD-8489 PJA - Update 1st Time Investor Max LTVs; Previously MaxLTV = 65
If [1811] = "Investor" And [CX.MUS.1STINVEST] = "Y" Then
    If [#VASUMM.X23] >= 700 And MaxLTV > 80 Then
        MaxLTV = 80
    Else If [#VASUMM.X23] >= 680 And [#VASUMM.X23] < 700 And MaxLTV > 75 Then
        MaxLTV = 75
    Else If [#VASUMM.X23] < 680 And MaxLTV > 65 Then
        MaxLTV = 65
    End If
End If

'----------Start Max LTV/CLTV adjustments-----------
'Investment Properties 2-4 Units = Reduce Program Maximum LTV by 5%
If [1811] = "Investor" And ([#16] = 2 Or [#16] = 3 Or [#16] = 4) Then
    MaxLTV = MaxLTV - 5
    Eligibility = Eligibility & "Max LTV capped at " & MaxLTV & " for 2-4 Units." & CHR(13)
End If

'For Refi Cashout Listed in last 6 months, reduce Max LTV by 10%
If [CX.MUS.LISTED1] = "Y" And Purpose = "Cash-Out Refinance" And ([2964] = "None" Or [2964] = "1 Year") Then
    MaxLTV = MaxLTV - 10
    Eligibility = Eligibility & "Max LTV reduced by 10% due to Cashout Refi listed in last 6 months with prepay penalty listed less than 2 years." & CHR(13)
End If

'Commented out with MLD-9687
'Max LTV is reduced by 10% due to Tier 3 Rural Property; Rural properties not eligible.
'If [3314] = "Y" Then
'    Ineligible = Ineligible & "Ineligible Collateral: Rural properties not eligible." & CHR(13)
'    IneligibleCollateral = IneligibleCollateral + 1
'    If [#CX.MUS.RURALTIER] = 3 Then
'        MaxLTV = MaxLTV - 10
'    End If
'ElseIf [3314] <> "Y" Then
'    If [#CX.MUS.RURALTIER] = 3 Then
'        MaxLTV = MaxLTV - 10
'        Eligibility = Eligibility & "Eligible: Max LTV is reduced by 10% due to Tier 3 Rural Property." & CHR(13)
'    End If
'End If

'Max CLTV -- matches the max LTV
MaxCLTV = MaxLTV

'Set Max LTV and CLTV
[PREQUAL.X209] = MaxLTV
[PREQUAL.X210] = MaxCLTV
If [#353] > MaxLTV Then
    Ineligible = Ineligible & "Ineligible LTV: LTV exceeds maximum." & CHR(13)
    IneligibleLTV = IneligibleLTV + 1
End If
If [#976] > MaxCLTV Then
    Ineligible = Ineligible & "Ineligible CLTV: CLTV exceeds maximum." & CHR(13)
    IneligibleLTV = IneligibleLTV + 1
End If

'Max Total Ratio Expanded to 50% for FICO > 680, LTV <= 80%, Primary Residence
MaxTRatio = 43
MaxHRatio = 43
If [#vasumm.x23] >= 680 And ([1811] = "PrimaryResidence" Or [1811] = "SecondHome") And [#353] <= 80 Then
    MaxTRatio = 50
    MaxHRatio = 50
    Eligibility = Eligibility & "Max Total Debt Ratio expanded to 50% for Primary Residence / Secondary at or below 80% LTV and FICO at or above 680." & CHR(13)
End If
[1791] = MaxTRatio
[1790] = MaxHRatio
If [#742] > MaxTRatio Then
    Ineligible = Ineligible & "Ineligible DTI: Total Debt Ratio exceeds maximum." & CHR(13)
    IneligibleDTI = IneligibleDTI + 1
End If

'Min Reserves based on loan size (6,9,12)
If [#2] > 2000000 Then
    MinReserves = 12
Else If [#2] > 1500000 Then
    MinReserves = 9
Else
    MinReserves = 6
End If

'Min Reserves set to 12 on all Interest Only loans MLD-9662
If [#1177] > 0 Then
    MinReserves = 12
End If 

'Min Reserves - add 3 months for rental income without a lease
If [CX.MUS.UNLEASED]="Y" Then
    MinReserves = MinReserves + 3
End If

'2nd home or investment property, add additional 2 months reserves for each additional property owned entry other than the subject.
'If [1811]<>"PrimaryResidence" Then
'    If [1825]="2020" Then
'        If Not IsEmpty([FM0150]) And [FM0128]<>"Y" Then
'            MinReserves = MinReserves + 2
'        End If
'        If Not IsEmpty([FM0250]) And [FM0228]<>"Y" Then
'            MinReserves = MinReserves + 2
'        End If
'        If Not IsEmpty([FM0350]) And [FM0328]<>"Y" Then
'            MinReserves = MinReserves + 2
'        End If
'        If Not IsEmpty([FM0450]) And [FM0428]<>"Y" Then
'            MinReserves = MinReserves + 2
'        End If
'    Else
'        If Not IsEmpty([FM0104]) And [FM0128]<>"Y" Then
'            MinReserves = MinReserves + 2
'        End If
'        If Not IsEmpty([FM0204]) And [FM0228]<>"Y" Then
'            MinReserves = MinReserves + 2
'        End If
'        If Not IsEmpty([FM0304]) And [FM0328]<>"Y" Then
'            MinReserves = MinReserves + 2
'        End If
'        If Not IsEmpty([FM0404]) And [FM0428]<>"Y" Then
'            MinReserves = MinReserves + 2
'        End If
'    End If
'End If

'Rural Area Max LTV MLD-9739 ML
If [3314] = "Y" Then
    If MaxLTV > 75 And [19] = "Purchase" Or [19] = "NoCash-Out Refinance" Then
        MaxLTV = 75
    Else If MaxLTV > 75 And [19] = "Cash-Out Refinance" Then
        MaxLTV = 70
    End If
End If

'Add 2 months for each financed property for second home and investment (not primary res)
If [#ULDD.X139] > 1 And [1811] <> "PrimaryResidence" Then
    MinReserves = MinReserves + ([#ULDD.X139] - 1) * 2
    Eligibility = Eligibility & "Minimum Reserves Increased by 2 months for each additional financed property." & CHR(13)
End If

[CX.MUS.MINRESERVES] = MinReserves
If [#1548] < MinReserves Then
    Ineligible = Ineligible & "Ineligible Credit: # Months Reserves below Min Reserve Months." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Max Cashout is $500k for Cash Out OR lower of 2% or $2k for no cashout refi
If Purpose = "Cash-Out Refinance" Then
    If [#353] <= 60 Then
        MaxCash = 1000000
    Else If [#353] > 60 Then
        MaxCash = 750000
    End If
Else If Purpose = "NoCash-Out Refinance" Then
    MaxCash = Min(.02*[2],2000)
End If
[CX.MUS.MAXCASH] = MaxCash
If [#ULDD.RefinanceCashOutAmount] > MaxCash Then
    Ineligible = Ineligible & "Ineligible Other: Cash Out and Consolidation Payoffs exceed Max Cash Out." & CHR(13)
    IneligibleOther = IneligibleOther + 1
End If

'Min Residual Income if $2500 plus $150 per dependent for Primary & 2nd Home Only
MinResidual = 2500 + [#53]*150
[CX.MUS.MINRESIDUAL] = MinResidual
If [#1325] < MinResidual And [1811] <> "Investor"Then
    Ineligible = Ineligible & "Ineligible Credit: Residual Income below minimum required residual income." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Max Gift Funds = 100% minus LTV minus Required Borr Funds
'MLD-8489 PJA - Gift funds now permitted - commenting code out below
'MaxGift = 0
'If Purpose = "Purchase" Then
'    MaxGift =  100 - [#353] - 5
'End If
'[CX.MUS.MAXGIFT] = MaxGift
'If [#CX.MUS.GIFTPERC] > MaxGift Then
'    Ineligible = Ineligible & "Ineligible Credit: Gift Funds exceed maximum gift funds.  Borrower contribution must be increased." & CHR(13)
'    IneligibleCredit = IneligibleCredit + 1
'End If

'Other Ineligibility Rules
'Investment/2nd home properties not eligible
'If [1811] = "Investor" Or [1811] = "SecondHome" Then
'Ineligible = Ineligible & "Ineligible:  Investment Properties not eligible." & CHR(13)
'IneligibleCollateral = IneligibleCollateral + 1
'End If

'Exclude Alternative Product test for auto-cascade loans
If [CX.ALT.PASS] <> "Y" And [VEND.X309] <> "Cascade" Then
    Ineligible = Ineligible & "Ineligible Other: Non-QM product required to Pass the Alternate Product Evaluation.  Evaluation must have at least one reason noted for why the borrower does not qualify for a Conforming loan." & CHR(13)
    IneligibleOther = IneligibleOther + 1
End If

'Appraisal Review Rules
'2nd Appraisal required for HPML flips (no effective date) or loan > $2M for Retail with 6/17/19 appl date
If [2626] = "Banked - Retail" And (([3856] = "Does" And [#CX.APPRAISERVAL2ND]=0) Or ([#2] > 2000000 And [#CX.APPRAISERVAL2ND]=0 And [@3142] >= #6/17/2019#)) Then
    Eligibility = Eligibility & "Eligible: HPML Flip transactions and loan amount > $2M require 2nd appraisal.  Input 2nd Appraised value on Underwriting Summary when appraisal is received." & CHR(13)
End If

'2nd Appraisal required for HPML flips (no effective date) or loan > $2M for Wholesale/Corr with effective date based on submittal >= 6/17/19
If [2626] <> "Banked - Retail" And (([3856] = "Does" And [#CX.APPRAISERVAL2ND]=0) Or ([#2] > 2000000 And [#CX.APPRAISERVAL2ND]=0 And [@TPO.X4] >= #6/17/2019#)) Then
    Eligibility = Eligibility & "Eligible: HPML Flip transactions and loan amount > $2M require 2nd appraisal.  Input 2nd Appraised value on Underwriting Summary when appraisal is received." & CHR(13)
End If

'Set Eligibility Notation if appraised value >= $1.5M and no CCM Appraisal Review completed
If [#356] >= 1500000 And [2358] <> "CCM" And isempty([2360]) Then
    Eligibility = Eligibility & "Eligible: For appraised value >= $1.5M, a Carrington Capital Management (CCM) appraisal required.  Underwriter must submit appraisal to CCM and once a satisfactory review has been completed by CCM, input the Review Type and Review Completion date on the Underwriter Summary form." & CHR(13)
End If

'Set Eligibility Notation if Desk Review or 2nd appraisal is required and not yet input -- required if CU Score > 2.5; LTV > 80% or Loan Amt >= $1.5M (Non-Investment property)
'If (isempty([MORNET.X92]) Or [#MORNET.X92] > 2.5 Or [#2] >=1500000 Or [#353] > 80) And [#2361]=0 And [#CX.APPRAISERVAL2ND]=0 And [1811]<>"Investor" Then
'Eligibility = Eligibility & "Eligible: Desk Review required if Collateral Underwriter score > 2.5 or LTV > 80% or Loan Amount >= $1.5M.  Input Desk Review value on Underwriting Summary when report is received.  Value must be within 10% of appraised value." & CHR(13)
'End If

'Set Eligibility Notation if Desk Review or 2nd appraisal is required and not yet input -- required if LTV > 80% or Loan Amt >= $1.5M (Investment property)
If ([#2] >= 1500000 Or [#353] > 80) And [#2361]=0 And [#CX.APPRAISERVAL2ND]=0 And [1811]="Investor" Then
    Eligibility = Eligibility & "Eligible: Desk Review required if LTV > 80% or Loan Amount >= $1.5M.  Input Desk Review value on Underwriting Summary when report is received.  Value must be within 10% of appraised value." & CHR(13)
End If

'If Desk/Field Review Value is not within 10% of original value
If [#2361]> 0 And [#CX.AR.REVVARIANCE] < -10 And [1401].startswith("N") Then
    Ineligible = Ineligible & "Ineligible Collateral: Desk or Field Review input is more than 10% below the original appraised value. See Guidelines and UW Manager for direction." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Impound Waiver Ineligibility
If [2294] = "No Impounds" And [3135] = "does" Then
    Ineligible = Ineligible & "Ineligible Other: This is an HPML Loan therefore escrows cannot be waived and no Escrow Exception is allowed" & CHR(13)
    IneligibleOther = IneligibleOther + 1
Else If (([2294] = "No Impounds" And [#vasumm.x23] < 700) Or ([2294] = "No Impounds" And [#353] > 80)) And State <> "DC"  Then
    Ineligible = Ineligible & "Ineligible Other: Loan Doesn't Meet the Prime Advantage Escrow Waiver Requirements" & CHR(13)
    IneligibleOther = IneligibleOther + 1
Else If [2294] = "No Impounds" And [#353] > 80 And State = "DC" Then
    Ineligible = Ineligible & "Ineligible Other: Loan Doesn't Meet the Prime Advantage Escrow Waiver Requirements" & CHR(13)
    IneligibleOther = IneligibleOther + 1
Else If [2294] = "No Impounds" Then
    Eligibility = Eligibility & "Eligible: Loan Qualifies For Prime Advantage Escrow Waiver" & CHR(13)
End If

'Tradelines -- Min 2 required
If [#2564] < 2 Then
    Ineligible = Ineligible & "Ineligible Credit: Product does not qualify for Limited Tradelines and require minimum of 2 tradelines.  See guidelines for details." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If [#2564] = 2 Then
    Eligibility = Eligibility & "Eligible: Loan has only 2 tradelines -- they must be reporting for 24+ months with 0x60 payments in last 12 months for both tradelines.  See guidelines for details." & CHR(13)
End If

'State Restrictions
If [2626] = "Correspondent" Then
    If State = "NH" And [1811] = "PrimaryResidence" Then
        Ineligible = Ineligible & "Ineligible Collateral: product not allowed in Primary Residence properties in NH." & CHR(13)
        IneligibleCollateral = IneligibleCollateral + 1
    End If
Else
    If State = "MA" Or (State = "NH" And [1811] = "PrimaryResidence") Then
        Ineligible = Ineligible & "Ineligible Collateral: product not allowed in MA, and Primary Residence properties in NH." & CHR(13)
        IneligibleCollateral = IneligibleCollateral + 1
    End If
End If

'No Int Only in WV and TX50a6
If [#1177] > 0 And (State = "WV" Or State = "TX") Then
    Ineligible = Ineligible & "Ineligible Collateral: Interest Only product not allowed in TX and WV." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Tennessee 2nd Lien
If [2626] <> "Banked - Retail" And State = "TN" And [420] = "SecondLien" Then
    Ineligible = Ineligible & "Ineligible Other: 2nd Lien Products not allowed in the state of TN" & vbcrLF
    IneligibleOther = IneligibleOther + 1
End If

'Coops, Manuf, Rural, Non-Warrantable Condos not eligible
If [1553] = "Cooperative" Or [1041] = "Cooperative" Or [1553].contains("Manuf") Or [1041].contains("Manuf") Or [3316] = "Y" Or (IsEmpty([1066]) Or [1066] = "Leasehold") Or [3314] = "Y" Then
    Ineligible = Ineligible & "Ineligible Collateral: Property type not allowed (Rural, Coops, Manufactured, Leasehold, Non-Warrantable Condo, 3-4 units, etc." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Product Code mismatch rules -- just eligibility message
'UPDATED: PJA/MLD-7551 - New OB Product Code structure does not include Income Types
'If Left([1401],2) <> "NP" Then
'    Eligibility = Eligibility & "WARNING: Product code doesn't match Prime Adv product codes which start with NE.  Update product code and refresh evaluation." & CHR(13)
'Else If [CX.MUS.INCTYPE].contains("24") And Not [1401].contains("BANK24") Then
'    Eligibility = Eligibility & "WARNING: Self-employed use of 24 month bank statements selected and product code doesn't match relevant 24 Bank Statement product code.  Update product code and refresh evaluation." & CHR(13)
'Else If [CX.MUS.INCTYPE].contains("12") And Not [1401].contains("BANK12") Then
'    Eligibility = Eligibility & "WARNING: Self-employed use of 12 month bank statements selected and product code doesn't match relevant 12 Bank Statement product code.  Update product code and refresh evaluation." & CHR(13)
'Else If [CX.MUS.INCTYPE].contains("Alt") And Not [1401].contains("ALT") Then
'    Eligibility = Eligibility & "WARNING: Use of 1-year Alternative Documents and product code doesn't match relevant 1-Year Alternative product code.  Update product code and refresh evaluation." & CHR(13)
'Else If [CX.MUS.INCTYPE].contains("2-Years 1099") And Not [1401].contains("10992YR") Then
'    Eligibility = Eligibility & "WARNING: Self-employed use of 2 year 1099 selected and product code doesn't match relevant 2 Year 1099 product code.  Update product code and refresh evaluation." & CHR(13)
'Else If [CX.MUS.INCTYPE].contains("1-Year 1099") And Not [1401].contains("10991YR") Then
'    Eligibility = Eligibility & "WARNING: Self-employed use of 1 year 1099 selected and product code doesn't match relevant 1 Year 1099 product code.  Update product code and refresh evaluation." & CHR(13)
'Else If [CX.MUS.INCTYPE].contains("2-Years Profit and Loss") And Not [1401].contains("PL2YR") Then
'    Eligibility = Eligibility & "WARNING: Self-employed use of 2 year Profit and Loss selected and product code doesn't match relevant 2 Year Profit and Loss product code.  Update product code and refresh evaluation." & CHR(13)
'Else If [CX.MUS.INCTYPE].contains("1-Year Profit and Loss") And Not [1401].contains("PL1YR") Then
'    Eligibility = Eligibility & "WARNING: Self-employed use of 1 year Profit and Loss selected and product code doesn't match relevant 1 Year Profit and Loss product code.  Update product code and refresh evaluation." & CHR(13)
'Else If isempty([CX.MUS.INCTYPE]) And ([1401].contains("BANK") Or [1401].contains("ALT") Or [1401].contains("1099") Or [1401].contains("PL")) Then
'    Eligibility = Eligibility & "WARNING: Standard Full Doc selected and product code indicates Bank Statement/1099/ProfitAndLoss product code.  Update product code and refresh evaluation." & CHR(13)
'End If

'Seller Concessions exceed 6% for primary/2nd home -- use lower of appraised value or purchase price
'MLD-8489 PJA - Allow Seller Concession limit of 4% for Investments
'PJA // Deprecated Seller Concessions Alerts per MLD-8646
' If Purpose = "Purchase" And [#136] <= [#356] And [#356] > 0 Then
'     Value = [#136]
' Else If Purpose = "Purchase" And [#356] < [#136] And [#356] > 0 Then
'     Value = [#356]
' End If
' If Value > 0 And Purpose = "Purchase" Then
'     If [1811] <> "Investor" And [#CX.CREDITS.SELLER.TOTAL]/Value*100 > 6 Then
'         Ineligible = Ineligible & "Ineligible Other: Max seller concessions limited to 6% of loan amount." & CHR(13)
'         IneligibleOther = IneligibleOther + 1
'     Else If [1811] = "Investor" And [#CX.CREDITS.SELLER.TOTAL]/Value*100 > 4 Then
'         Ineligible = Ineligible & "Ineligible Other: Max seller concessions limited to 4% of loan amount on Investment property." & CHR(13)
'         IneligibleOther = IneligibleOther + 1
'     End If
' End If

'Bank Statements require self-employment from at least one borrower
If [CX.MUS.INCTYPE].contains("Month") And Not([FE0115] = "Y" Or [FE0115#2] = "Y" Or [FE0215] = "Y" Or [FE0215#2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Credit: Bank Statement documentation requires at least one borrower to be self-employed.  Please correct employment on loan application or change documentation type." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'1099 require self-employment from at least one borrower
If [CX.MUS.INCTYPE].contains("1099") And Not([FE0115] = "Y" Or [FE0115#2] = "Y" Or [FE0215] = "Y" Or [FE0215#2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Credit: 1099 documentation requires at least one borrower to be self-employed.  Please correct employment on loan application or change documentation type." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Profit & Loss require self-employment from at least one borrower
If [CX.MUS.INCTYPE].contains("Profit") And Not([FE0115] = "Y" Or [FE0115#2] = "Y" Or [FE0215] = "Y" Or [FE0215#2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Credit: Profit and Loss documentation requires at least one borrower to be self-employed.  Please correct employment on loan application or change documentation type." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Require Mortgage lates to be entered when unverified housing expenses = N
If [CX.MUS.UNVERIF.HOUSING] <> "Y" And (isempty([2558]) Or isempty([2559]) Or isempty([2560]) Or isempty([2561]))
    Ineligible = Ineligible & "Ineligible Other: Please complete # of Mortgage/rental lates. If no lates, enter 0" & CHR(13)
    IneligibleOther = IneligibleOther + 1
End If

'Messages/Conditions
If isempty([CX.ALT.CERTDATE]) Then
    Message = Message & "Message: Underwriter must certify that the Alternate Product Evaluation has been completed with at least one reason why the loan did not qualify for a Conforming product" & CHR(13)
End If
If isempty([Document.DateReceived.CMS - Tangible Net Benefit Form]) And Purpose <> "Purchase" And [14] <> "OH" Then
    Message = Message & "Condition: Refinance must have CMS - Tangible Net Benefit form completed and in the eFolder prior to Approval." & CHR(13)
End If
If isempty([CX.NTB.CERTDATE]) And Purpose <> "Purchase" Then
    Message = Message & "Condition: Underwriter must certify Net Tangible Benefit before Clear to Close.  Go to Net Tangible Benefit form and complete Underwriter Certification." & CHR(13)
End If
If [#2564] < 10 Then
    Message = Message & "Message: Review tradelines to confirm they meet Tradeline requirements per guidelines.  3 reporting for 12+ months with activity in last 12 months; or 2 reporting for 24+ months with activity in last 12 months; 0x60 last 12 months.  Exclude credit lines without obligation to pay." & CHR(13)
End If

'Use of rental without a lease if there is rental income
If [#906] > 0 Then
    Message = Message & "Condition: Use of Rental Income Without a Lease requires 3 months additional reserves to standard requirement." & CHR(13)
End If

'If Asset Conversion Income present, indicate requirements
If [#CX.AD.INCOMEUSED] > 0 Then
    Message = Message & "Condition: Asset Conversion Income should be validated by Underwriter according to guidelines.  36-month seasoning for all assets used required and documentation required to validate assets used." & CHR(13)
End If

'Unverifiable housing history requires VOR/VOM for all months available
If [CX.MUS.UNVERIF.HOUSING] = "Y" Then
    Message = Message & "Message: Unverifiable housing history requires VOR/VOM to be obtained for all months available reflecting paid as agreed." & CHR(13)
End If

'Message if not first time homebuyer but 1003 indicating that all borrowers have not owned in last 3 years
If [934] <> "Y" And [403] = "No" And [1108] <> "Yes" Then
    Message = Message & "Message: 1003 Declarations for borrower(s) indicate no property ownership in last 3 years and First Time Homebuyer indicator is No.  Please confirm that borrower(s) are not First Time Homebuyers or update First Time Homebuyer indicator to Yes." & CHR(13)
End If

'Message if "no primary housing expense" = Y and "unverifiable housing history" = N
If [FR0115] = "NoPrimaryHousingExpense" And [CX.MUS.UNVERIF.HOUSING] <> "Y" Or [FR0215] = "NoPrimaryHousingExpense" And [CX.MUS.UNVERIF.HOUSING] <> "Y" Then
    Message = Message & "Message: Borrower(s) have indicated No Primary Housing Expense, please confirm that the loan has some verifiable housing history or check the Unverifiable Housing History indicator." & CHR(13)
End If

'Set M-AUS Result -- and exception override if authorized based on exception categories
'If exception needs re-approval, add to exception messages
If Not isempty([CX.UWX.CHANGES]) Then
    Exception = Exception & "IMPORTANT: " & [CX.UWX.CHANGES]
End If

'Test LTV and CLTV for valid exception
If IneligibleLTV > 0 And [CX.UWEXCEPTLTVCLTVDECISION] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for LTV/CLTV and LTV/CLTV Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & CHR(13)
End If

'Test Total Debt Ratio for valid exception
If IneligibleDTI > 0 And [CX.UWEXCEPTDEBTRATIODECISION] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for Total Debt Ratio and Total Debt Ratio Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & CHR(13)
End If
If IneligibleCollateral > 0 And [CX.UWEXCEPTCOLLATERALDECISIO] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for Collateral and Collateral Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & CHR(13)
End If
If IneligibleCredit + IneligibleOther > 0 And [CX.UWEXCEPTCREDITDECISION] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for Credit/Other and Credit/Other Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & CHR(13)
End If

'If appropriate exception type is not approved, make loan ineligible
If (IneligibleCredit + IneligibleOther > 0 And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Or (IneligibleCollateral > 0 And [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved") Or (IneligibleDTI > 0 And [CX.UWEXCEPTDEBTRATIODECISION] <> "Approved") Or (IneligibleLTV > 0 And [CX.UWEXCEPTLTVCLTVDECISION] <> "Approved") Then
    [CX.MUS.ELIGIBILITY] = "Manual Ineligible"
Else If Ineligible = "" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
End If

'Show Ineligibility Counts
If Ineligible <> "" Then
    Ineligible = Ineligible & "Ineligibility Summary -- LTV/CLTV Errors: " & IneligibleLTV & " ; DTI Errors: " & IneligibleDTI & " ; Credit Errors: " & IneligibleCredit & " ; Collateral Errors: " & IneligibleCollateral & " ; Other Errors: " & IneligibleOther & CHR(13)
    [CX.MUS.CASCADE.3] = "Manual Ineligible"
Else
    [CX.MUS.CASCADE.3] = "Manual Eligible"
End If

'Set Risk/Eligibility messages
[CX.MUS.RESULTS] = Exception & Ineligible & Eligibility
[CX.MUS.MESSAGES] = Message

'Set Last Updated DateTime; Updated By; and Snapshot History
[CX.MUS.UPDATED] = Now
[CX.MUS.UPDATEDBY] = UserName
History = "Updated on: " & [CX.MUS.UPDATED] & "  Updated by: " & [CX.MUS.UPDATEDBY] & "   Program Type: " & [CX.MUS.PROGRAMTYPE] & "   Eligibility: " & [CX.MUS.ELIGIBILITY] & "   Credit Grade: "& [2343] & "   Mtg Lates (30, 60, 90, 120): " & [#2558] & "," & [#2559] & "," & [#2560] & "," & [#2561] & "    Seasoning (BK, FC, ShortSale/Mod, DIL): " & [#CX.MUS.BKMONTHS] & "," & [#CX.MUS.FCMONTHS] & "," & [#CX.MUS.SSMONTHS] & "," & [#CX.MUS.DILMONTHS] & "   LTV: " & [#353] & "   DTI: " & [#742] & "   Reserve Months: " & [#1548] & "   Residual Income: " & [#1325] & vbCRLF & vbCRLF
[CX.MUS.HISTORY] = History & [CX.MUS.HISTORY]
'End Code
