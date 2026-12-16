'Investor Advantage M-AUS logic for all investment property type version 4.7
IgnoreValidationErrors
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

'Set MAUS Guideline Version Number
[CX.MUS.VERSION] = "4.7"
[CX.MATRIX.VERSION] = "8.9"
[CX.GUIDELINE.VERSION] = "7.0"

'Clear MAUS Status and set to Manual UW
[CX.MUS.ELIGIBILITY] = ""
[1543] = "Manual Underwriting"

'Set Income Doc Types -- reset any other non-standard entries
'[MORNET.X67] = "StreamlineRefinance"
[CX.MUS.INCTYPE] = "Investor - DSCR"

'Calculate Residual Income
Fields.Lock("1325")
[1325] = [#1389] - [#1742]

'Calculate Debt Service Ratio -- use QM screen for qualifying PITIA with exception for Int Only for Fundings prior to 2/24/26
If [@749] < #02/24/2026# Then
    If [#1177] > 0 And [#CX.INTONLYPMT] > 0 Then
        [CX.MUS.DSR] = [#CX.MUS.GROSSRENTS]/(Round(Pmt([#1014]/12/100,[#4]-[#1177],-[#2]),2) + [#229] + [#230] + [#1405] + [#232] + [#233] + [#234] + [#URLA.X144])
    Else If [#QM.X114] > 0 Then  'ARM Loans Non I/O
        [CX.MUS.DSR] = [#CX.MUS.GROSSRENTS]/(Round(Pmt([#1014]/12/100,[4],-[#2]),2) + [#229] + [#230] + [#1405] + [#232] + [#233] + [#234] + [#URLA.X144])
    Else If [#912] > 0 Then  'Fixed Rate Loans, non I/O
        [CX.MUS.DSR] = [#CX.MUS.GROSSRENTS]/[#912]
    Else
        [CX.MUS.DSR] = 0
    End If
End If

'Calculate Debt Service Ratio -- use QM screen for qualifying PITIA with exception for Int Only
If [@749] >= #02/24/2026# Or [@749] = DateTime.MinValue Then
    If [#1177] > 0 And [#CX.INTONLYPMT] > 0 Then
        [CX.MUS.DSR] = [#CX.MUS.GROSSRENTS]/[#912]
    Else If [#QM.X114] > 0 Then  'ARM Loans Non I/O
        [CX.MUS.DSR] = [#CX.MUS.GROSSRENTS]/(Round(Pmt([#1014]/12/100,[4],-[#2]),2) + [#229] + [#230] + [#1405] + [#232] + [#233] + [#234] + [#URLA.X144])
    Else If [#912] > 0 Then  'Fixed Rate Loans, non I/O
        [CX.MUS.DSR] = [#CX.MUS.GROSSRENTS]/[#912]
    Else
        [CX.MUS.DSR] = 0
    End If
End If

'Calc Cashout Plus Debt Consolidation Amount
If Purpose <> "Purchase" And [#142] <= 0 Then
    [ULDD.RefinanceCashOutAmount] = -[#142]+[#PREQUAL.X250]
End If
'Set Housing Event Seasoning Method (use end date of Appl, Closing, or Note)
[CX.MUS.SEASONINGEND] = "Closing"

'MLD-8489 PJA - Reduction of housing event seasoning from 48 to 36 months
'Calc BK Eligibility
If Not IsEmpty([2568]) And [2568] <> "None" And IsEmpty([2569]) Then
    Ineligible = Ineligible & "Ineligible Credit: Bankruptcy indicated with no Finalized date." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
Else If [#CX.MUS.BKMONTHS] < 36 And Not IsEmpty([2569]) Then
    Ineligible = Ineligible & "Ineligible Credit: Bankruptcy discharged/dismissed within 36 months." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc FC Eligibility
If [2339]="Y" And IsEmpty([2571]) Then
    Ineligible = Ineligible & "Ineligible Credit: Foreclosure indicated with no Satisfied date." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
Else If [#CX.MUS.FCMONTHS] < 36 And Not IsEmpty([2571]) Then
    Ineligible = Ineligible & "Ineligible Credit: Foreclosure satisfied within 36 months." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc SS/Mod Eligibility
If [#CX.MUS.SSMONTHS] < 36 And Not IsEmpty([CX.UW.SHORTSALE]) Then
    Ineligible = Ineligible & "Ineligible Credit: Short Sale/Mod completed within 36 months." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc DIL Eligibility
If [#CX.MUS.DILMONTHS] < 36 And Not IsEmpty([CX.UW.DEEDINLIEU]) Then
    Ineligible = Ineligible & "Ineligible Credit: 120-day/Deed-in-Lieu completed within 36 months." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Mortgage Late Eligibility - 'ML 4/27 - Updated with MLD-10122
If ([#2558] > 1 And [19] = "Cash-Out Refinance") Or [#2559]+[#2560]+[#2561]> 0 Then
    Ineligible = Ineligible & "Ineligible Credit: Mortgage lates exceed program requirements." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc FICO Eligibility
If [#CX.MUS.DSR] < 0.75 Then
    If Purpose <> "Cash-Out Refinance" Then
        If [#VASUMM.X23] < 680 Then
            Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 680 for DSCR below 0.75 on Purchases & Rate/Term Refinances." & vbCRLF
            IneligibleCredit = IneligibleCredit + 1
        End If
    Else If Purpose = "Cash-Out Refinance" Then
        If [#VASUMM.X23] < 700 Then
            Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 700 for DSCR below 0.75 on Cash-Out Refinance." & vbCRLF
            IneligibleCredit = IneligibleCredit + 1
        End If
    End If
Else
    If [#VASUMM.X23] < 620 Then
        Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 620." & vbCRLF
        IneligibleCredit = IneligibleCredit + 1
    End If
End If

'1/16/2025 MLD-8855: Borrowers must have at least one FICO above 0
'4/30/2026 ML: Update Borrower FICO Logic with MLD-10123
If ([CX.UWEXCEPTCREDIT1] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Or _
    ([CX.UWEXCEPTCREDIT2] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Then

    Dim maxPairs As Integer = 4  ' Adjust if you support more borrower pairs

    For i As Integer = 1 To maxPairs

        Dim hasBorr  = Fields("4000#" & i) <> ""
        Dim hasCoborr = Fields("4004#" & i) <> ""

        ' Skip this pair entirely if neither slot is populated
        If Not hasBorr And Not hasCoborr Then
            Continue For
        End If

        Dim validBorrFico  = 0
        Dim validBorrBeac  = 0
        Dim validBorrEmpir = 0
        Dim validCoBorrFico  = 0
        Dim validCoBorrBeac  = 0
        Dim validCoBorrEmpir = 0

        Integer.TryParse(Fields("67#"   & i), validBorrFico)
        Integer.TryParse(Fields("1414#" & i), validBorrBeac)
        Integer.TryParse(Fields("1450#" & i), validBorrEmpir)
        Integer.TryParse(Fields("60#"   & i), validCoBorrFico)
        Integer.TryParse(Fields("1415#" & i), validCoBorrBeac)
        Integer.TryParse(Fields("1452#" & i), validCoBorrEmpir)

        Dim borrValidCount   = 0
        Dim coBorrValidCount = 0

        If validBorrFico  > 0 Then
            borrValidCount   = borrValidCount   + 1 
        End If
        If validBorrBeac  > 0 Then
            borrValidCount   = borrValidCount   + 1 
        End If
        If validBorrEmpir > 0 Then
            borrValidCount   = borrValidCount   + 1 
        End If
        If validCoBorrFico  > 0 Then
            coBorrValidCount = coBorrValidCount + 1 
        End If
        If validCoBorrBeac  > 0 Then
            coBorrValidCount = coBorrValidCount + 1 
        End If
        If validCoBorrEmpir > 0 Then
            coBorrValidCount = coBorrValidCount + 1 
        End If

        Dim borrHasMin620   = (validBorrFico  >= 620) Or (validBorrBeac  >= 620) Or (validBorrEmpir  >= 620)
        Dim coBorrHasMin620 = (validCoBorrFico >= 620) Or (validCoBorrBeac >= 620) Or (validCoBorrEmpir >= 620)

        ' --- Two-bureau checks (independent of each other) ---
        If i = 1 And hasBorr And borrValidCount < 2 Then
            Ineligible = Ineligible & "Ineligible Credit: Borrower must have scores from two of the three credit bureaus" & vbCRLF
            IneligibleCredit = IneligibleCredit + 1
        End If

        ' --- 620 minimum checks (run independently, not Else If) ---
        If i > 1 And hasBorr And Not borrHasMin620 Then
            Ineligible = Ineligible & "Ineligible Credit: Additional borrowers must have at least one credit score of 620 or greater." & vbCRLF
            IneligibleCredit = IneligibleCredit + 1
        End If

        If hasCoborr And Not coBorrHasMin620 Then
            Ineligible = Ineligible & "Ineligible Credit: Additional borrowers must have at least one credit score of 620 or greater." & vbCRLF
            IneligibleCredit = IneligibleCredit + 1
        End If

    Next

End If

'No Credit Grade
[2343] = "N/A"

'Set Thresholds
'Max Loan Amount is $3M; Max Loan Amount is $1.5M for R/T & Purchase with DSCR < .75; Max Loan Amount is $1M for Cash Out with DSCR < .75
If [#CX.MUS.DSR] < 0.75 Then
    If Purpose <> "Cash-Out Refinance" Then
        MaxLoan = 1500000
    Else If Purpose = "Cash-Out Refinance" Then
        MaxLoan = 1000000
    End If
Else
    MaxLoan = 3000000
End If

[PREQUAL.X202] = MaxLoan

If [#2] > MaxLoan Then
    Ineligible = Ineligible & "Ineligible Credit: Loan Amount exceeds maximum loan amount." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Min Loan is $100k for all
MinLoan = 100000

[CX.MUS.MINLOAN] = MinLoan

If [#2] < MinLoan Then
    Ineligible = Ineligible & "Ineligible Credit: Loan Amount below minimum loan amount." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'ITIN Eligibility Updates
If [CX.ITININDICATOR] = "Y" And Purpose = "Cash-Out Refinance" Then
    Ineligible = Ineligible & "Ineligible Other: Cash-Out Refinances are not permissible on ITIN Loans" & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

If [CX.ITININDICATOR] = "Y" And Purpose <> "Cash-Out Refinance" And [#VASUMM.X23] < 670 And [#2] <= 1000000 Then
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 670." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

If [CX.ITININDICATOR] = "Y" And Purpose <> "Cash-Out Refinance" And [#VASUMM.X23] < 710 And [#2] > 1000000 And [#2] <= 2000000 Then
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 710." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Vesting ITIN Eligibility
If [CX.VESTING.LLC] = "X" And [1811] <> "Investor" Then
    Ineligible = Ineligible & "Ineligible: Vesting under LLC is available only for Non-Agency Investment Properties." & vbCRLF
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
    Ineligible = Ineligible & "Ineligible: Only property-related liens may be paid off when vesting under LLC, verify payoff Account Types on VOL." & vbCRLF
End If

'Disabled with MLD-9739 ML
'If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") Then
'Eligibility = Eligibility & "Eligible: LTV Is reduced by 5% For ITIN borrowers With a gift of equity. See guidelines For additional requirements." & vbCRLF
'End If

'If [CX.ITININDICATOR] <> “Y” And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") Then
'Eligibility = Eligibility & "Eligible: Borrowers With a gift of equity are limited To Cash Out LTVs. See guidelines For additional requirements." & vbCRLF
'End If

'ITIN Max LTV Updates
'Updated with MLD-9739 ML
If [CX.ITININDICATOR] = "Y" And Purpose <> "Cash-Out Refinance" Then
    If [#2] <= 1000000 Then
        If [#VASUMM.X23] >= 750 Then
            MaxLTV = 80
        Else If [#VASUMM.X23] >= 730 Then
            MaxLTV = 75
        Else If [#VASUMM.X23] < 730 Then
            MaxLTV = 70
        End If
    Else If [#2] > 1000000 And [#2] <= 2000000 Then
        If [#VASUMM.X23] >= 750 Then
            MaxLTV = 70
        Else If [#VASUMM.X23] >= 730 Then
            MaxLTV = 65
        Else If [#VASUMM.X23] >= 710 Then
            MaxLTV = 60
        End If
    End If
    
    'MaxLTV is based on Loan Size, FICO, Purpose, and Debt Service Ratio
    'Updated with MLD-9379 ML
Else If [#2] <= 1000000 Then
    'Start loan size
    If Purpose = "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [#VASUMM.X23] >= 720 Then
            MaxLTV = 75
        Else If [#VASUMM.X23] >= 700 Then
            MaxLTV = 75
        Else If [#VASUMM.X23] >= 680 Then
            MaxLTV = 75
        Else If [#VASUMM.X23] >= 660 Then
            MaxLTV = 70
        Else If [#VASUMM.X23] >= 640 Then
            MaxLTV = 65
        Else If [#VASUMM.X23] >= 620 Then
            MaxLTV = 65
        Else
            MaxLTV = 0
        End If
    Else If Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [#VASUMM.X23] >= 720 Then
            MaxLTV = 85
        Else If [#VASUMM.X23] >= 700 Then
            MaxLTV = 85
        Else If [#VASUMM.X23] >= 680 Then
            MaxLTV = 80
        Else If [#VASUMM.X23] >= 660 Then
            MaxLTV = 75
        Else If [#VASUMM.X23] >= 640 Then
            MaxLTV = 75
        Else If [#VASUMM.X23] >= 620 Then
            MaxLTV = 75
        Else
            MaxLTV = 0
        End If
    End If
    
    If MaxLTV > 70 And [#2558] > 1 And [19] <> "Cash-Out Refinance" And [#2559]+[#2560]+[#2561] = 0 Then
    MaxLTV = 70
    Eligibility = Eligibility & "Max LTV capped at 70% due to mortgage lates." & vbCRLF
    End If
    
    'Start LTV Max for Loan Size > $1M
    'Updated with MLD-9379 ML
Else If [#2] <= 2000000 Then
    If Purpose = "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [#vasumm.x23] >= 720 Then
            MaxLTV = 70
        Else If [#vasumm.x23] >= 700 Then
            MaxLTV = 70
        Else If [#vasumm.x23] >= 680 Then
            MaxLTV = 65
        Else If [#vasumm.x23] >= 660 Then
            MaxLTV = 60
        Else
            MaxLTV = 0
        End If
    Else If Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
        If [#vasumm.x23] >= 720 Then
            MaxLTV = 75
        Else If [#vasumm.x23] >= 700 Then
            MaxLTV = 75
        Else If [#vasumm.x23] >= 680 Then
            MaxLTV = 70
        Else If [#vasumm.x23] >= 660 Then
            MaxLTV = 65
        Else
            MaxLTV = 0
        End If
    End If
Else If [#2] <= 3000000 Then
    If Purpose = "Cash-Out Refinance" Then
        MaxLTV = 0
    Else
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
End If
'End Max LTV

'Max LTV 70% for DSR < 1.0 and >= 0.75; LTV 65% for Purchases, Rate/Term Refinance DSCR < 0.75; LTV 60% for Cash-Out Refinance DSCR < 0.75
If MaxLTV > 70 And [#CX.MUS.DSR] >= 0.75 And [#CX.MUS.DSR] < 1.0 Then
    MaxLTV = 70
    Eligibility = Eligibility & "Max LTV capped at 70% for Debt Coverage Ratio between 0.75 and 0.99. " & vbCRLF
Else If MaxLTV > 65 And [#CX.MUS.DSR] < 0.75 And Purpose <> "Cash-Out Refinance" Then
    MaxLTV = 65
    Eligibility = Eligibility & "Max LTV capped at 65% for Purchases, Rate/Term Refinance with Debt Coverage Ratio less than 0.75. " & vbCRLF
Else If MaxLTV > 60 And [#CX.MUS.DSR] < 0.75 And Purpose = "Cash-Out Refinance" Then
    MaxLTV = 60
    Eligibility = Eligibility & "Max LTV capped at 60% for Cash-Out Refinance with Debt Coverage Ratio less than 0.75. " & vbCRLF
End If

'Prop Type caps  -- Unleased prop refi is 65%; Units is 75%
'MLD-8489 PJA - Increase MaxLTV for Unleased Property from 65% to 70% for R/T Refi (remains at 65% for Cash Out Refi)
If MaxLTV > 75 And [CX.MUS.Unleased] <> "Y" And Purpose <> "Purchase" And [CX.MUS.ISSHORTTERMRENTAL] = "Y" And [#CX.MUS.STRMONTHSVERIF] >= 12 Then
    MaxLTV = 75
    Eligibility = Eligibility & "Max LTV capped at 75% for Short Term Rentals with 12 months rental income verified." & vbCRLF
ElseIf MaxLTV > 70 And ([CX.MUS.UNLEASED] = "Y" And Purpose <> "Purchase" And Purpose <> "Cash-Out Refinance") Then
    MaxLTV = 70
    Eligibility = Eligibility & "Max LTV capped at 70% for unleased subject property being refinanced with no cash out." & vbCRLF
ElseIf MaxLTV > 65 And ([CX.MUS.UNLEASED] = "Y" And Purpose = "Cash-Out Refinance") Then
    MaxLTV = 65
    Eligibility = Eligibility & "Max LTV capped at 65% for unleased subject property being refinanced with cash out." & vbCRLF
ElseIf MaxLTV > 80 And [#16] > 1 Then
    MaxLTV = 80
    Eligibility = Eligibility & "Max LTV capped at 80% for 2-4 Units." & vbCRLF
End If

'First Time Inv caps at 75 or 65 depending on FICO and DSCR
If MaxLTV > 80.00 And ([CX.MUS.1STINVEST] = "Y" And [#VASUMM.X23] >= 700) Then
    MaxLTV = 80
    Eligibility = Eligibility & "Max LTV capped at 80% for 1st time Investor with FICO 700 or greater" & vbCRLF
ElseIf MaxLTV > 75 And ([CX.MUS.1STINVEST] = "Y" And [#VASUMM.X23] >= 680 And [#VASUMM.X23] < 700) Then
    MaxLTV = 75
    Eligibility = Eligibility & "Max LTV Capped at 75% for 1st time Investor with FICO between 680 and 699" & vbCRLF
ElseIf MaxLTV > 65 And ([CX.MUS.1STINVEST] = "Y" And (([#CX.MUS.DSR] < 1.00) Or [#VASUMM.X23] < 680)) Then
    MaxLTV = 65
    Eligibility = Eligibility & "Max LTV capped at 65% for 1st time Investor with FICO below 680 or DSCR below 1.00." & vbCRLF
End If

'Declining Market reduces Max LTV and CLTV by 5%
If [CX.AA.LPNEIGHBORHOOD] = "Declining" Then
    MaxLTV = MaxLTV - 5
    MaxCLTV = MaxCLTV - 5
    Eligibility = Eligibility & "Max LTV reduced by 5% due to Declining Markets in Subject Property area." & vbCRLF
End If

'Rural Area Max LTV MLD-9739 ML
If [3314] = "Y" Then
    If MaxLTV > 75 And ([19] = "Purchase" Or [19] = "NoCash-Out Refinance") Then
        MaxLTV = 75
    Else If MaxLTV > 75 And [19] = "Cash-Out Refinance" Then
        MaxLTV = 70
    End If
End If

'Elgiblity for Rural Area and CCM Review Date
If [3314] = "Y" And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
    Eligibility = Eligibility & "Eligible Collateral: Appraisal(s) must be reviewed by CCM due to rural property location" & vbCRLF
End If

'Non-Warrantable Condos Max LTV // MLD-10154 PJA
If [3316] = "Y" Then
    Eligibility = Eligibility & "Eligible: Non Warrantable Condos must have management approval prior to CTC. LTVs are limited." & vbCRLF
    If MaxLTV > 80 And (Purpose = "Purchase" Or Purpose = "NoCash-Out Refinance") Then
        MaxLTV = 80
        Eligibility = Eligibility & "Max LTV capped at 80% for non-warrantable condos on purchases and no cash-out refinances." & vbCRLF
    Else If MaxLTV > 75 And Purpose = "Cash-Out Refinance" Then
        MaxLTV = 75
        Eligibility = Eligibility & "Max LTV capped at 75% for non-warrantable condos on cash-out refinances." & vbCRLF
    End If
End If

'----------Start Max LTV/CLTV adjustments-----------
'For Refi Cashout Listed in last 6 months, reduce Max LTV by 10%
If [CX.MUS.LISTED1] = "Y" And Purpose = "Cash-Out Refinance" And ([2964] = "None" Or [2964] = "1 Year") Then
    MaxLTV = MaxLTV - 10
    Eligibility = Eligibility & "Max LTV reduced by 10% due to Cashout Refi listed in last 6 months with prepay penalty listed less than 2 years." & vbCRLF
End If

'MLD-9687 - Remove the MAUS Ineligible reason/rule "Ineligible Collateral: Rural properties not eligible" when field 3314 is checked
''Max LTV is reduced by 10% due to Tier 3 Rural Property; Rural properties not eligible.
'If [3314] = "Y" Then
'    Ineligible = Ineligible & "Ineligible Collateral: Rural properties not eligible." & vbCRLF
'    IneligibleCollateral = IneligibleCollateral + 1
'ElseIf [3314] <> "Y" Then
'    If [#CX.MUS.RURALTIER] = 3 Then
'        MaxLTV = MaxLTV - 10
'        Eligibility = Eligibility & "Eligible: Max LTV is reduced by 10% due to Tier 3 Rural Property." & vbCRLF
'    End If
'End If

'Max CLTV -- subord financing not allowed so Max CLTV = Max LTV
MaxCLTV = MaxLTV

'Set Max LTV and CLTV
[PREQUAL.X209] = MaxLTV
[PREQUAL.X210] = MaxCLTV
If [#353] > MaxLTV Then
    Ineligible = Ineligible & "Ineligible LTV: LTV exceeds maximum." & vbCRLF
    IneligibleLTV = IneligibleLTV + 1
End If
If [#976] > MaxCLTV Then
    Ineligible = Ineligible & "Ineligible CLTV: CLTV exceeds maximum." & vbCRLF
    IneligibleLTV = IneligibleLTV + 1
End If

' If [#CX.MUS.DSR] < 0.75 Then
' Ineligible = Ineligible & "Ineligible DTI: Debt Coverage Ratio is below 0.75 for Investor Advantage." & vbCRLF
' IneligibleDTI = IneligibleDTI + 1
' End If

'No Ratios on this product
[1791] = 0
[1790] = 0
'No Income on this product
If [#1389] - [#906#1] - [#906#2] - [#906#3] > 0 Then
    Ineligible = Ineligible & "Ineligible Other: Investor Advantage does not require income documentation, so any income non-rental input must be removed and income documents discarded." & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

'Reserves Min is 3 month
MinReserves = 3
[CX.MUS.MINRESERVES] = MinReserves
If [#1548] < MinReserves Then
    Ineligible = Ineligible & "Ineligible Credit: # Months Reserves below Min Reserve Months." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Cash-out proceeds are permitted for reserves with a FICO score greater than or equal to 620. Gift funds may not be considered
If Purpose = "Cash-Out Refinance" And [#VASUMM.X23]<620 Then
    Ineligible = Ineligible & "Ineligible Credit: Cash-out proceeds are permitted for reserves with a FICO score greater than or equal to 620. Excess gift funds verified in the borrower's bank account prior to closing are permitted for reserves. Gift funds provided at closing may not be considered toward reserves." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Max Cashout is $500k for Cash Out OR lower of 2% or $2k for no cashout refi
If Purpose = "Cash-Out Refinance" Then
    If [353] > 65 Then
        MaxCash = 500000
    Else
        MaxCash = 1000000
    End If
Else If Purpose = "NoCash-Out Refinance" Then
    MaxCash = Min(.02*[#2],2000)
End If
[CX.MUS.MAXCASH] = MaxCash
If [#ULDD.RefinanceCashOutAmount] > MaxCash Then
    Ineligible = Ineligible & "Ineligible Credit: Cash Out and Consolidation Payoffs exceed Max Cash Out." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Min Residual Income is not relevant
[CX.MUS.MINRESIDUAL] = 0

'Gift Funds not allowed
'MaxGift = 0
'[CX.MUS.MAXGIFT] = MaxGift
'If [#CX.MUS.GIFTPERC] > MaxGift Then
'Ineligible = Ineligible & "Ineligible Credit: Gift Funds not allowed for Investor Advantage product." & vbCRLF
'IneligibleCredit = IneligibleCredit + 1
'End If

'No Coop, Manuf, or non-warrantable condos
'Non-Warrantable Condos are Eligible with Management Review // MLD-10154 PJA
If [1553] = "Cooperative" Or [1041] = "Cooperative" Or [1553].contains("Manuf") Or [1041].contains("Manuf") Then
    Ineligible = Ineligible & "Ineligible Collateral: Property type not allowed." & vbCRLF
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Appraisal Review Rules
'2nd Appraisal required for HPML flips (no effective date) or loan > $2M for Retail with 6/17/19 appl date
If [2626] = "Banked - Retail" And (([3856] = "Does" And [#CX.APPRAISERVAL2ND]=0) Or ([#2] > 2000000 And [#CX.APPRAISERVAL2ND]=0 And [@3142] >= #6/17/2019#)) Then
    Eligibility = Eligibility & "Eligible: HPML Flip transactions and loan amount > $2M require 2nd appraisal.  Input 2nd Appraised value on Underwriting Summary when appraisal is received." & vbCRLF
End If
'2nd Appraisal required for HPML flips (no effective date) or loan > $2M for Wholesale/Corr with effective date based on submittal >= 6/17/19
If [2626] <> "Banked - Retail" And (([3856] = "Does" And [#CX.APPRAISERVAL2ND]=0) Or ([#2] > 2000000 And [#CX.APPRAISERVAL2ND]=0 And [@TPO.X4] >= #6/17/2019#)) Then
    Eligibility = Eligibility & "Eligible: HPML Flip transactions and loan amount > $2M require 2nd appraisal.  Input 2nd Appraised value on Underwriting Summary when appraisal is received." & vbCRLF
End If
'Set Eligibility Notation if appraised value >= $1.5M and no CCM Appraisal Review completed
If [#356] >= 1500000 And [2358] <> "CCM" And IsEmpty([2360]) Then
    Eligibility = Eligibility & "Eligible: For appraised value >= $1.5M, a Carrington Capital Management (CCM) appraisal required.  Underwriter must submit appraisal to CCM and once a satisfactory review has been completed by CCM, input the Review Type and Review Completion date on the Underwriter Summary form." & vbCRLF
End If
'Set Eligibility Notation if Desk Review or 2nd appraisal is required and not yet input -- required if CU Score > 2.5; LTV > 80% or Loan Amt >= $1.5M (Non-Investment property)
If (IsEmpty([MORNET.X92]) Or [#MORNET.X92] > 2.5 Or [#2] >=1500000 Or [#353] > 80) And [#2361]=0 And [#CX.APPRAISERVAL2ND]=0 And [1811]<>"Investor" Then
    Eligibility = Eligibility & "Eligible: Desk Review required if LTV > 80% or Loan Amount >= $1.5M.  Input Desk Review value on Underwriting Summary when report is received.  Value must be within 10% of appraised value." & vbCRLF
End If
'Set Eligibility Notation if Desk Review or 2nd appraisal is required and not yet input -- required if LTV > 80% or Loan Amt >= $1.5M (Investment property)
If ([#2] >= 1500000 Or [#353] > 80) And [#2361]=0 And [#CX.APPRAISERVAL2ND]=0 And [1811]="Investor" Then
    Eligibility = Eligibility & "Eligible: Desk Review required if LTV > 80% or Loan Amount >= $1.5M.  Input Desk Review value on Underwriting Summary when report is received.  Value must be within 10% of appraised value." & vbCRLF
End If
'If Desk/Field Review Value is not within 10% of original value
If [#2361]> 0 And [#CX.AR.REVVARIANCE] < -10 And [1401].startswith("N") Then
    Ineligible = Ineligible & "Ineligible Collateral: Desk or Field Review input is more than 10% below the original appraised value. See Guidelines and UW Manager for direction." & vbCRLF
    IneligibleCollateral = IneligibleCollateral + 1
End If

'2nd Appraisal Eligiblity
If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
    If [@Log.MS.Date.FINAL CONDS IN] = DateTime.MinValue Then
        If [#MORNET.X92] > 0 And [#MORNET.X92] <= 2.5 And [#353] <= 80 And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0 Then
            If IsEmpty([CX.COLLATERALUWCOMPLDT]) Then
                Eligibility = Eligibility & "Eligible: CU Completed Date must be provided" & vbCRLF
            End If
            
            If Not IsEmpty([2358]) Then
                Eligibility = Eligibility & "Eligible: Review Type must be ""Blank""" & vbCRLF
            End If
            
            If Not IsEmpty([2361]) Then
                Eligibility = Eligibility & "Eligible: Review Value must be ""Blank"""  & vbCRLF
            End If
        End If
        If ([#MORNET.X92] <= 0 Or [#MORNET.X92] > 2.5 Or [#353] > 80) And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0 Then
            If [2358] <> "Desk" Then
                Eligibility = Eligibility & "Eligible: Review Type must be ""Desk"" when CU Score is Blank or greater than 2.5"  & vbCRLF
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

            If ([#CX.APPRAISERVAL2ND] <=0 And [#356] > [#2355]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] < [#2355] And [#356] > [#CX.APPRAISERVAL2ND]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] > [#2355] And [#356] > [#2355]) Then
                Eligibility = Eligibility & "Eligible: Appraised Value must be the lower of the 1st Appraised Value or the 2nd Appraised Value" & vbCRLF
            End If
        End If
        
        If ([#356] >= 2000000 Or [#CX.APPRAISERVAL2ND] >= 2000000) And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
            Eligibility = Eligibility & "Eligible: Carrington Capital Management (CCM) Review Date must be provided" & vbCRLF
        End If

        'Disabled with MLD-9739 ML
        'If [#356] <> [#2355] And [#356] <> [#CX.APPRAISERVAL2ND] And [#356] <> [#2361] Then
        'Eligibility = Eligibility & "Eligible: Appraised Value must be equal to 1st Appraised Value, 2nd Appraised Value, or Review Value" & vbCRLF
        'End If

    End If
End If

'2nd Appraisal CTC eligibility MLD-9739
If [@CX.SECONDAPPCMPLT] <> DateTime.MinValue And [@2353] > [@CX.SECONDAPPCMPLT] Then
    If IsEmpty([LOG.MS.Date.CLEAR TO CLOSE]) Then
        Eligibility = Eligibility & "Eligible: The Appraisal Completed Date must be on or before the Second Appraisal Completed Date" & vbCRLF
    Else If Not IsEmpty([LOG.MS.Date.CLEAR TO CLOSE]) Then
        Ineligible = Ineligible & "Ineligible Collateral: The Appraisal Completed Date must be on or before the Second Appraisal Completed Date" & vbCRLF
    End If
End If

If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
    If [@Log.MS.Date.FINAL CONDS IN] <> DateTime.MinValue Then
        If [#MORNET.X92] > 0 And [#MORNET.X92] <= 2.5 And [#353] <= 80 And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0 Then
            If [@CX.COLLATERALUWCOMPLDT] = DateTime.MinValue Then
                Ineligible = Ineligible & "Ineligible Collateral: CU Completed Date must be provided" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If Not IsEmpty([2358]) And [#356] < 1500000 Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be Blank" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If Not IsEmpty([2361]) And [#356] < 1500000 Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Value must be Blank" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
        End If
        
        If ([#MORNET.X92] <= 0 Or [#MORNET.X92] > 2.5 Or [#353] > 80) And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0 Then
            If [2358] <> "Desk" Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be ""Desk"" when CU Score is Blank or greater than 2.5" & vbCRLF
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
            'If ([@2353] > [@CX.SECONDAPPCMPLT] And [@2360] <> [@2353]) Or ([@2353] < [@CX.SECONDAPPCMPLT] And [@2360] <> [@CX.SECONDAPPCMPLT]) Then
            'Ineligible = Ineligible & "Ineligible Collateral: Review Date must be the most recent of the Appraisal dates" & vbCRLF
            'IneligibleCollateral = IneligibleCollateral + 1
            'End If
            If ([#CX.APPRAISERVAL2ND] <=0 And [#356] > [#2355]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] < [#2355] And [#356] > [#CX.APPRAISERVAL2ND]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] > [#2355] And [#356] > [#2355]) Then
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
            If [@Log.MS.Date.Final Conds In]= DateTime.MinValue And [#CX.APPRAISERVAL2ND] > 0 And [@CX.SECONDAPPCMPLT] = DateTime.MinValue  Then
                Eligibility = Eligibility & "Eligible: 2nd Appraisal Completed Date required" & vbCRLF
            End If
        End If
        
        If [@Log.MS.Date.Final Conds In] <> DateTime.MinValue And [#CX.APPRAISERVAL2ND] > 0 And [@CX.SECONDAPPCMPLT] = DateTime.MinValue  Then
            Ineligible = Ineligible & "Ineligible Collateral: 2nd Appraisal Completed Date required" & vbCRLF
            IneligibleCollateral = IneligibleCollateral + 1
        End If
    End If
End If

'Other Ineligibility Rules
If [CX.ALT.PASS] <> "Y" Then
    Ineligible = Ineligible & "Ineligible Other: Investor Advantage product required to Pass the Alternate Product Evaluation.  Evaluation must have at least one reason noted for why the borrower does not qualify for a Conforming loan." & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

'ML - Removed ineligible NY CEMA MLD-9284
'If [CUST100FV] <> "N" And State = "NY" Then
'Ineligible = Ineligible & "Ineligible Other: NY CEMA is not permitted for Investor Advantage." & vbCRLF
'IneligibleOther = IneligibleOther + 1
'End If

'Require Mortgage lates to be entered when unverified housing expenses = N
If [CX.MUS.UNVERIF.HOUSING] <> "Y" And (IsEmpty([2558]) Or IsEmpty([2559]) Or IsEmpty([2560]) Or IsEmpty([2561])) Then
    Ineligible = Ineligible & "Ineligible Other: Please complete # of Mortgage/rental lates. If no lates, enter 0" & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

'Impound Waiver Ineligibility
If [@761] = DateTime.MinValue Or [@761] > #11/18/2024# Then
    If [2294] = "No Impounds" And [3135] = "does" Then
        Ineligible = Ineligible & "Ineligible Other: This is an HPML Loan therefore escrows cannot be waived and no Escrow Exception is allowed" & vbCRLF
        IneligibleOther = IneligibleOther + 1
    Else If (([2294] = "No Impounds" And [#vasumm.x23] < 700) Or ([2294] = "No Impounds" And [#353] > 80)) And State <> "DC"  Then
        Ineligible = Ineligible & "Ineligible Other: Loan Doesn't Meet the Investor Advantage Escrow Waiver Requirements" & vbCRLF
        IneligibleOther = IneligibleOther + 1
    Else If [2294] = "No Impounds" And [#353] > 80 And State = "DC" Then
        Ineligible = Ineligible & "Ineligible Other: Loan Doesn't Meet the Investor Advantage Escrow Waiver Requirements" & vbCRLF
        IneligibleOther = IneligibleOther + 1
    Else If [2294] = "No Impounds" Then
        Eligibility = Eligibility & "Eligible: Loan Qualifies For Investor Advantage Escrow Waiver" & vbCRLF
    End If
End If

'Tradelines -- Min 2 required
If [#2564] < 2 Then
    Ineligible = Ineligible & "Ineligible Credit: Investor Advantage loans do not qualify for Limited Tradelines and require minimum of 2 tradelines.  See guidelines for details." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
Else If [#2564] = 2 Then
    Eligibility = Eligibility & "Eligible: Loan has only 2 tradelines -- they must be reporting for 24+ months with 0x60 payments in last 12 months for both tradelines.  See guidelines for details." & vbCRLF
End If

'State Restrictions
If [2626] = "Correspondent" Then
    If State = "NH" And [1811] = "PrimaryResidence" Then
        Ineligible = Ineligible & "Ineligible Collateral: product not allowed in Primary Residence properties in NH." & vbCRLF
        IneligibleCollateral = IneligibleCollateral + 1
    End If
Else
    If (State = "MA" And [1811] <> "Investor") Or (State = "NH" And [1811] = "PrimaryResidence") Then
        Ineligible = Ineligible & "Ineligible Collateral: product not allowed in MA, and Primary Residence properties in NH." & vbCRLF
        IneligibleCollateral = IneligibleCollateral + 1
    End If
End If

'No Int Only in WV and TX50a6
If [#1177] > 0 And (State = "WV" Or [1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Collateral: Interest Only product not allowed on TX50a6 and WV." & vbCRLF
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Product Code mismatch rules
If Not [1401].contains("INVADV") Then
    Ineligible = Ineligible & "Ineligible Other: Property is Investor Advantage and Product code doesn't contain INVADV.  Update product code and refresh evaluation." & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

'Seller Concessions exceed 6% for primary/2nd home or 4% for investment -- use lower of appraised value or purchase price
'PJA // Deprecated Seller Concessions Alerts per MLD-8646
' If Purpose = "Purchase" And [#136] < [#356] And [#356] > 0 Then
'     Value = [#136]
' Else If Purpose = "Purchase" And [#356] < [#136] And [#356] > 0 Then
'     Value = [#356]
' End If
' If Value > 0 And Purpose = "Purchase" Then
'     If [1811] <> "Investor" And [#CX.CREDITS.SELLER.TOTAL]/Value*100 > 6 Then
'         Ineligible = Ineligible & "Ineligible Other: Max seller concessions limited to 6% of loan amount." & vbCRLF
'         IneligibleOther = IneligibleOther + 1
'     Else If [1811] = "Investor" And [#CX.CREDITS.SELLER.TOTAL]/Value*100 > 4 Then
'         Ineligible = Ineligible & "Ineligible Other: Max seller concessions limited to 4% of loan amount on Investment property." & vbCRLF
'         IneligibleOther = IneligibleOther + 1
'     End If
' End If

If [#CX.AD.INCOMEUSED] > 0 Then
    Ineligible = Ineligible & "Ineligible Other: Asset Depletion Income not eligible for Investor Advantage." & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If
'Investment must have housing history
If [1811] = "Investor" And [CX.MUS.UNVERIF.HOUSING] = "Y" Then
    Ineligible = Ineligible & "Ineligible Credit: Investment properties cannot have unverifiable housing history." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Messages/Conditions
If isempty([CX.ALT.CERTDATE]) Then
    Message = Message & "Message: Underwriter must certify that the Alternate Product Evaluation has been completed with at least one reason why the loan did not qualify for a Conforming product" & vbCRLF
End If
If isempty([Document.DateReceived.CMS - Tangible Net Benefit Form]) And Purpose <> "Purchase" And [14] <> "OH" Then
    Message = Message & "Condition: Refinance must have CMS - Tangible Net Benefit form completed and in the eFolder prior to Approval." & vbCRLF
End If
If isempty([CX.NTB.CERTDATE]) And Purpose <> "Purchase" Then
    Message = Message & "Condition: Underwriter must certify Net Tangible Benefit before Clear to Close.  Go to Net Tangible Benefit form and complete Underwriter Certification." & vbCRLF
End If

'Rent Free messages/eligibility
If [CX.RENTFREE]="Y" Then
    Message = Message & "Condition: Borrowers living rent-free are acceptable if (1) A married borrower whose primary residence is titled or leased to their spouse's name only, documentation must be provided to support the borrower occupies the spouse's residence and the mortgage or rent rating on the primary residence complies with Mortgage and Rental Payment Verification; or (2) Borrowers living rent-free at other than at their spouse's residence are acceptable with a minimum 660 FICO and must not be a first-time investor. A signed rent-free letter must be provided from the person providing the borrower's free housing identifying their relationship to the borrower and the location and time period of the borrower's residence." & vbCRLF
End If
If [CX.RENTFREE]="Yes-w/Spouse" Then
    Message = Message & "Condition: For a married borrower whose primary residence is titled or leased to their spouse's name, provide proof borrower occupies the spouse's residence & mortgage or rent rating complies with Mortgage and Rental Payment Verification." & vbCRLF
End If
If [CX.RENTFREE]="Yes-w/Other" And [#VASUMM.X23]>=660 And [CX.MUS.1STINVEST] <> "Y" Then
    Message = Message & "Condition: Rent-free acceptable for experienced investors w/660+ FICO.  Signed rent-free letter must be provided from the person providing the borrower's free housing identifying their relationship to the borrower and the location and time period of the borrower's residence." & vbCRLF
End If
If [CX.RENTFREE]="Yes-w/Other" And ([#VASUMM.X23]<660 Or [CX.MUS.1STINVEST]="Y") Then
    Ineligible = Ineligible & "Ineligible Credit: Living Rent-Free requires min. 660 FICO and Experienced Investor. A credit exception may be considered with applicable compensating factors." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

If [#2564] < 10 Then
    Message = Message & "Message: Review tradelines to confirm they meet Tradeline requirements per guidelines.  3 reporting for 12+ months with activity in last 12 months; or 2 reporting for 24+ months with activity in last 12 months; 0x60 last 12 months.  Exclude credit lines without obligation to pay." & vbCRLF
End If

If [#ULDD.X139] > 5 Then
    Message = Message & "Message: Max financed CMS properties is 5, so confirm that this limit is not exceeded." & vbCRLF
End If

'Message if not first time homebuyer but 1003 indicating that all borrowers have not owned in last 3 years
If [CX.MUS.1STINVEST] <> "Y" And [403] = "No" And [1108] <> "Yes" Then
    Message = Message & "Message: 1003 Declarations for borrower(s) indicate no property ownership in last 3 years and First Time Homebuyer indicator is No.  Please confirm that borrower(s) are not First Time Homebuyers or update First Time Homebuyer indicator to Yes." & vbCRLF
End If

'Message if "no primary housing expense" = Y and "unverifiable housing history" = N
If [FR0115] = "NoPrimaryHousingExpense" And [CX.MUS.UNVERIF.HOUSING] <> "Y" Or [FR0215] = "NoPrimaryHousingExpense" And [CX.MUS.UNVERIF.HOUSING] <> "Y" Then
    Message = Message & "Message: Borrower(s) have indicated No Primary Housing Expense, please confirm that the loan has some verifiable housing history or check the Unverifiable Housing History indicator." & vbCRLF
End If

'Set M-AUS Result -- and exception override if authorized based on exception categories
'If exception needs re-approval, add to exception messages
If Not isempty([CX.UWX.CHANGES]) Then
    Exception = Exception & "IMPORTANT: " & [CX.UWX.CHANGES]
End If

'Test LTV and CLTV for valid exception
If IneligibleLTV > 0 And [CX.UWEXCEPTLTVCLTVDECISION] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for LTV/CLTV and LTV/CLTV Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & vbCRLF
End If

'Test Total Debt Ratio for valid exception
If IneligibleDTI > 0 And [CX.UWEXCEPTDEBTRATIODECISION] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for Total Debt Ratio and Total Debt Ratio Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & vbCRLF
End If

If IneligibleCollateral > 0 And [CX.UWEXCEPTCOLLATERALDECISIO] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for Collateral and Collateral Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & vbCRLF
End If

If IneligibleCredit + IneligibleOther > 0 And [CX.UWEXCEPTCREDITDECISION] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for Credit/Other and Credit/Other Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & vbCRLF
End If

'If appropriate exception type is not approved, make loan ineligible
If (IneligibleCredit + IneligibleOther > 0 And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Or (IneligibleCollateral > 0 And [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved") Or (IneligibleDTI > 0 And [CX.UWEXCEPTDEBTRATIODECISION] <> "Approved") Or (IneligibleLTV > 0 And [CX.UWEXCEPTLTVCLTVDECISION] <> "Approved") Then
    [CX.MUS.ELIGIBILITY] = "Manual Ineligible"
Else If Ineligible = "" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
End If

'Show Ineligibility Counts
If Ineligible > "" Then
    Ineligible = Ineligible & "Ineligibility Summary -- LTV/CLTV Errors: " & IneligibleLTV & " ; DTI Errors: " & IneligibleDTI & " ; Credit Errors: " & IneligibleCredit & " ; Collateral Errors: " & IneligibleCollateral & " ; Other Errors: " & IneligibleOther & vbCRLF
End If

'Set Risk/Eligibility messages
[CX.MUS.RESULTS] = Exception & Ineligible & Eligibility
[CX.MUS.MESSAGES] = Message

'Set Last Updated DateTime; Updated By; and Snapshot History
[CX.MUS.UPDATED] = Now
[CX.MUS.UPDATEDBY] = UserName
History = "Updated on: " & [CX.MUS.UPDATED] & "  Updated by: " & [CX.MUS.UPDATEDBY] & "   Program Type: " & [CX.MUS.PROGRAMTYPE] & "   Eligibility: " & [CX.MUS.ELIGIBILITY] & "   Credit Grade: "& [2343] & "   Mtg Lates (30, 60, 90, 120): " & [#2558] & "," & [#2559] & "," & [#2560] & "," & [#2561] & "    Seasoning (BK, FC, ShortSale/Mod, DIL): " & [#CX.MUS.BKMONTHS] & "," & [#CX.MUS.FCMONTHS] & "," & [#CX.MUS.SSMONTHS] & "," & [#CX.MUS.DILMONTHS] & "  LTV: " & [#353] & "   Debt Service Ratio: " & [#CX.MUS.DSR] & vbCRLF & vbCRLF
[CX.MUS.HISTORY] = History & [CX.MUS.HISTORY]
'End Code
