'Prime Advantage M-AUS logic for all occupancy types version 4.1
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
[CX.MUS.VERSION] = "4.1"
[CX.MATRIX.VERSION] = "6.6"
[CX.GUIDELINE.VERSION] = "6.3"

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
    Ineligible = Ineligible & "Asset Conversion Income is not allowed on Standard Documentation, please clear Asset Conversion income from the Verification of Other Income screen or change the Doc Type to one that allows Asset Conversion." & vbCrLf
    IneligibleOther = IneligibleOther + 1
End If

'Calc BK Eligibility
If Not IsEmpty([2568]) And [2568] <> "None" And IsEmpty([2569]) Then
    Ineligible = Ineligible & "Ineligible: Bankruptcy indicated with no Finalized date." & vbCrLf
Else If [#CX.MUS.BKMONTHS] < 48 And Not IsEmpty([2569]) Then
    Ineligible = Ineligible & "Ineligible Credit: Bankruptcy discharged/dismissed within 48 months." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc FC Eligibility
If [2339]="Y" And IsEmpty([2571]) Then
    Ineligible = Ineligible & "Ineligible Credit: Foreclosure indicated with no Satisfied date." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
Else If [#CX.MUS.FCMONTHS] < 48 And Not IsEmpty([2571]) Then
    Ineligible = Ineligible & "Ineligible Credit: Foreclosure satisfied within 48 months." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc SS/Mod Eligibility
If [#CX.MUS.SSMONTHS] < 48 And Not IsEmpty([CX.UW.SHORTSALE]) Then
    Ineligible = Ineligible & "Ineligible Credit: Short Sale/Mod completed within 48 months." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc DIL Eligibility
If [#CX.MUS.DILMONTHS] < 48 And Not IsEmpty([CX.UW.DEEDINLIEU]) Then
    Ineligible = Ineligible & "Ineligible Credit: 120-day/Deed-in-Lieu completed within 48 months." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Mortgage Late Eligibility 0x30 max
'MLD-8489 PJA - Allow 1/30 late in last 12 months
If [#2558] > 1 Or [#2559]+[#2560]+[#2561]>0 Then
    Ineligible = Ineligible & "Ineligible Credit: Mortgage lates exceed program requirements." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc FICO Eligibility
If [#VASUMM.X23] < 660 Then
    Ineligible = Ineligible & "Ineligible Credit: Primary Wage Earner FICO below minimum 660." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If
If ([#VASUMM.X23] < 700 Or [#353] > 80) And [#1177] > 0 Then
    Ineligible = Ineligible & "Ineligible Credit: Interest Only product does not allow FICO below 700 or LTV > 80%." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'1/16/2025 MLD-8855: Borrowers must have at least one FICO above 660
If ([CX.UWEXCEPTCREDIT1] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Or ([CX.UWEXCEPTCREDIT2] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Then
    If (Not IsEmpty([4004#1]) And Max([#60#1], [#1452#1], [#1415#1]) < 660) Or (Not IsEmpty([4000#2]) And Max([#67#2], [#1450#2], [#1414#2]) < 660) Or (Not IsEmpty([4004#2]) And Max([#60#2], [#1452#2], [#1415#2]) < 660) Or (Not IsEmpty([4000#3]) And Max([#67#3], [#1450#3], [#1414#3]) < 660) Or (Not IsEmpty([4004#3]) And Max([#60#3], [#1452#3], [#1415#3]) < 660) Or (Not IsEmpty([4000#4]) And Max([#67#4], [#1450#4], [#1414#4]) < 660) Or (Not IsEmpty([4004#4]) And Max([#60#4], [#1452#4], [#1415#4]) < 660) Or (Not IsEmpty([4000#5]) And Max([#67#5], [#1450#5], [#1414#5]) < 660) Or (Not IsEmpty([4004#5]) And Max([#60#5], [#1452#5], [#1415#5]) < 660) Or (Not IsEmpty([4000#6]) And Max([#67#6], [#1450#6], [#1414#6]) < 660) Or (Not IsEmpty([4004#6]) And Max([#60#6], [#1452#6], [#1415#6]) < 660) Then
        Ineligible = Ineligible & "Ineligible Credit: All Co-Borrowers must meet the minimum FICO Requirements (CFA 500, CFA+ 620, CPA 660)" & vbCrLf
        IneligibleCredit = IneligibleCredit + 1
    End If
End If

'Primary Wage Earner MUST have 2 credit scores (MLD-10124)
Dim highWageEarner = [CX.HIGHEST.WAGE.EARNER]
If (highWageEarner = "PAIR1.BORROWER" And Count([67#1],[1414#1],[1450#1]) < 2) Or _
    (highWageEarner = "PAIR2.BORROWER" And Count([67#2],[1414#2],[1450#2]) < 2) Or _
    (highWageEarner = "PAIR3.BORROWER" And Count([67#3],[1414#3],[1450#3]) < 2) Or _
    (highWageEarner = "PAIR4.BORROWER" And Count([67#4],[1414#4],[1450#4]) < 2) Or _
    (highWageEarner = "PAIR5.BORROWER" And Count([67#5],[1414#5],[1450#5]) < 2) Or _
    (highWageEarner = "PAIR6.BORROWER" And Count([67#6],[1414#6],[1450#6]) < 2) Or _
    (highWageEarner = "PAIR1.COBORROWER" And Count([60#1],[1415#1],[1452#1]) < 2) Or _
    (highWageEarner = "PAIR2.COBORROWER" And Count([60#2],[1415#2],[1452#2]) < 2) Or _
    (highWageEarner = "PAIR3.COBORROWER" And Count([60#3],[1415#3],[1452#3]) < 2) Or _
    (highWageEarner = "PAIR4.COBORROWER" And Count([60#4],[1415#4],[1452#4]) < 2) Or _
    (highWageEarner = "PAIR5.COBORROWER" And Count([60#5],[1415#5],[1452#5]) < 2) Or _
    (highWageEarner = "PAIR6.COBORROWER" And Count([60#6],[1415#6],[1452#6]) < 2) Then
    Ineligible = Ineligible & "Ineligible Credit: Primary wage earner must have scores from at least two credit bureaus." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Third Party Written VOE Condition
If [CX.MUS.INCTYPE] = "Third-Party Written VOE" Then
    Message = Message & "Condition: CMS may issue an initial decision using a hand-written or TPO-provided Written VOE, but must obtain an automated or third-party Written VOE directly from the service provider for the final income calculation." & vbCrLf
End If

'No Credit Grade
[2343] = "N/A"

'Elgiblity for Rural Area and CCM Review Date
If [3314] = "Y" And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
    Eligibility = Eligibility & "Eligible Collateral: Appraisal(s) must be reviewed by CCM due to rural property location" & vbCrLf
End If

'2nd Appraisal Eligiblity
If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
    If [@LOG.MS.Date.FINAL CONDS IN] = DateTime.MinValue Then
        If [#MORNET.X92] > 0 And [#MORNET.X92] <= 2.5 And [#353] <= 80 And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0 Then
            If IsEmpty([CX.COLLATERALUWCOMPLDT]) Then
                Eligibility = Eligibility & "Eligible: CU Completed Date must be provided" & vbCrLf
            End If
            If Not IsEmpty([2358]) Then
                Eligibility = Eligibility & "Eligible: Review Type must be ""Blank""" & vbCrLf
            End If
            If Not IsEmpty([2361]) Then
                Eligibility = Eligibility & "Eligible: Review Value must be ""Blank"""  & vbCrLf
            End If
        End If
        If (([#MORNET.X92] <= 0 Or [#MORNET.X92] > 2.5 Or [#353] > 80) And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0) Then
            If ([2358] = "" Or [2358] = "CCM") And ([2358] <> "Desk" And [2358] <> "Drive By" And [2358] <> "Full") Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be ""Desk"", ""Full"", or ""Drive By"" when CU Score is Blank or greater than 2.5 or LTV is greater than 80%" & vbCrLf
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If [#2361] <= 0.00 Then
                Eligibility = Eligibility & "Eligible: Review Value must be provided"  & vbCrLf
            End If
            If [@2360] = DateTime.MinValue Then
                Eligibility = Eligibility & "Eligible: Review Completed Date must be provided"  & vbCrLf
            End If
        End If
        If ([#2] > 2000000 Or [#CX.APPRAISERVAL2ND] > 0) Then
            If [2358] <> "Full" Then
                Eligibility = Eligibility & "Eligible: Review Type must be ""Full""" & vbCrLf
            End If
            If ([#CX.APPRAISERVAL2ND] <=0 And [#356] > [#2355]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] < [#2355] And [#356] > [#CX.APPRAISERVAL2ND]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] > [#2355] And [#356] > [#2355]) Then
                Eligibility = Eligibility & "Eligible: Appraised Value must be the lower of the 1st Appraised Value or the 2nd Appraised Value" & vbCrLf
            End If
        End If
        If ([#356] >= 2000000 Or [#CX.APPRAISERVAL2ND] >= 2000000) And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
            Eligibility = Eligibility & "Eligible: Carrington Capital Management (CCM) Review Date must be provided" & vbCrLf
        End If
    End If
End If

If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
    If [@LOG.MS.Date.FINAL CONDS IN] <> DateTime.MinValue Then
        If [#MORNET.X92] > 0 And [#MORNET.X92] <= 2.5 And [#353] <= 80 And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0 Then
            If [@CX.COLLATERALUWCOMPLDT] = DateTime.MinValue Then
                Ineligible = Ineligible & "Ineligible Collateral: CU Completed Date must be provided" & vbCrLf
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If Not IsEmpty([2358]) Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be Blank" & vbCrLf
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If Not IsEmpty([2361]) Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Value must be Blank" & vbCrLf
                IneligibleCollateral = IneligibleCollateral + 1
            End If
        End If
        If (([#MORNET.X92] <= 0 Or [#MORNET.X92] > 2.5 Or [#353] > 80) And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0) Then
            If ([2358] = "" Or [2358] = "CCM") And ([2358] <> "Desk" And [2358] <> "Drive By" And [2358] <> "Full") Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be ""Desk"", ""Full"", or ""Drive By"" when CU Score is Blank or greater than 2.5 or LTV is greater than 80%" & vbCrLf
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If [#2361] <= 0.00 Or IsEmpty([2361]) Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Value must be provided" & vbCrLf
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If [@2360] = DateTime.MinValue Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Completed Date must be provided" & vbCrLf
                IneligibleCollateral = IneligibleCollateral + 1
            End If
        End If
        If ([#2] > 2000000 Or [#CX.APPRAISERVAL2ND] > 0) Then
            If [2358] <> "Full" Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be Full" & vbCrLf
                IneligibleCollateral = IneligibleCollateral + 1
            End If
            If ([#CX.APPRAISERVAL2ND] <=0 And [#356] > [#2355]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] < [#2355] And [#356] > [#CX.APPRAISERVAL2ND]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] > [#2355] And [#356] > [#2355]) Then
                Ineligible = Ineligible & "Ineligible Collateral: Appraised Value must be the lower of the 1st Appraised Value or the 2nd Appraised Value" & vbCrLf
                IneligibleCollateral = IneligibleCollateral + 1
            End If
        End If
        If ([#356] >= 2000000 Or [#CX.APPRAISERVAL2ND] >= 2000000) And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
            Ineligible = Ineligible & "Ineligible Collateral: Carrington Capital Management (CCM) Review Date must be provided" & vbCrLf
            IneligibleCollateral = IneligibleCollateral + 1
        End If
        If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
            If [@LOG.MS.Date.FINAL CONDS IN] = DateTime.MinValue And [#CX.APPRAISERVAL2ND] > 0 And [@CX.SECONDAPPCMPLT] = DateTime.MinValue Then
                Eligibility = Eligibility & "Eligible: 2nd Appraisal Completed Date required" & vbCrLf
            End If
        End If
        If [@LOG.MS.Date.FINAL CONDS IN] <> DateTime.MinValue And [#CX.APPRAISERVAL2ND] > 0 And [@CX.SECONDAPPCMPLT] = DateTime.MinValue Then
            Ineligible = Ineligible & "Ineligible Collateral: 2nd Appraisal Completed Date required" & vbCrLf
            IneligibleCollateral = IneligibleCollateral + 1
        End If
    End If
End If

'2nd Appraisal CTC eligibility MLD-9739
If [@CX.SECONDAPPCMPLT] <> DateTime.MinValue And [@2353] > [@CX.SECONDAPPCMPLT] Then
    If IsEmpty([LOG.MS.Date.CLEAR TO CLOSE]) Then
        Eligibility = Eligibility & "Eligible: The Appraisal Completed Date must be on or before the Second Appraisal Completed Date" & vbCrLf
    Else If Not IsEmpty([LOG.MS.Date.CLEAR TO CLOSE]) Then
        Ineligible = Ineligible & "Ineligible Collateral: The Appraisal Completed Date must be on or before the Second Appraisal Completed Date" & vbCrLf
    End If
End If

'Set Thresholds
MaxLoan = 4000000
[PREQUAL.X202] = MaxLoan
If [#2] > MaxLoan Then
    Ineligible = Ineligible & "Ineligible Credit: Loan Amount exceeds maximum loan amount." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Min Loan is $100k for all
MinLoan = 100000
[CX.MUS.MINLOAN] = MinLoan
If [#2] < MinLoan Then
    Ineligible = Ineligible & "Ineligible Credit: Loan Amount below minimum loan amount." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'ITIN Eligibility Updates
If [CX.ITININDICATOR] = "Y" And [19] = "Cash-Out Refinance" Then
    Ineligible = Ineligible & "Ineligible Other: Cash-Out Refinances are not permissible on ITIN Loans" & vbCrLf
    IneligibleOther = IneligibleOther + 1
End If

If [CX.ITININDICATOR] = "Y" And [19] <> "Cash-Out Refinance" And [#VASUMM.X23] < 660 Then
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 660." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Vesting ITIN Eligibility
If [CX.VESTING.LLC] = "X" And [1811] <> "Investor" Then
    Ineligible = Ineligible & "Ineligible: Vesting under LLC is available only for Non-Agency Investment Properties." & vbCrLf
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
    Ineligible = Ineligible & "Ineligible: Only property-related liens may be paid off when vesting under LLC, verify payoff Account Types on VOL." & vbCrLf
End If

If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") Then
    Eligibility = Eligibility & "Eligible: LTV Is reduced by 5% For ITIN borrowers With a gift of equity. See guidelines For additional requirements." & vbCrLf
End If

If [CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") Then
    Eligibility = Eligibility & "Eligible: Borrowers With a gift of equity are limited To Cash Out LTVs. See guidelines For additional requirements." & vbCrLf
End If

'Short Term Rental Max LTV MLD-10267
If [CX.MUS.ISSHORTTERMRENTAL] = "Y" Then
    If [#CX.MUS.STRMONTHSVERIF] < 12 Then
        If ([19] = "Purchase" Or [19] = "NoCash-Out Refinance") Then
            MaxLTV = 70
        Else If [19] = "Cash-Out Refinance" Then
            MaxLTV = 65
        End If
    End If
    If [#CX.MUS.STRMONTHSVERIF] >= 12 Then
        MaxLTV = 75
    End If
End If

'ITIN Max LTV Updates
'MLD-8489 PJA - Update Minimum Fico on ITIN loans
If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] <> "GiftOfPropertyEquity" Or [URLARGG0218] <> "GiftOfPropertyEquity") And Purpose <> "Cash-Out Refinance" Then
    If [#2] <= 1500000 Then
        If ([1811] = "PrimaryResidence" Or [1811] = "SecondHome") Then
            If [#VASUMM.X23] >= 760 Then
                MaxLTV = 80
            Else If [#VASUMM.X23] >= 740 Then
                MaxLTV = 80 'Previously 75
            Else If [#VASUMM.X23] >= 720 Then
                MaxLTV = 80 'Previously 70
            Else If [#VASUMM.X23] >= 700 Then
                MaxLTV = 80 'Previously 65
            Else If [#VASUMM.X23] >= 660 Then
                MaxLTV = 75 'New per MLD-8489
            End If
        End If
        If [1811] = "Investor" Then
            If [#VASUMM.X23] >= 720 Then
                MaxLTV = 70
            Else If [#VASUMM.X23] >= 700 Then
                MaxLTV = 65
            End If
        End If
    Else If [#2] > 1500000 And [#2] <= 2000000 Then
        If ([1811] = "PrimaryResidence" Or [1811] = "SecondHome")Then
            If [#VASUMM.X23] >= 760 Then
                MaxLTV = 75
            Else If [#VASUMM.X23] >= 740 Then
                MaxLTV = 70
            Else If [#VASUMM.X23] >= 720 Then
                MaxLTV = 65
            Else If [#VASUMM.X23] >= 700 Then
                MaxLTV = 60
            End If
        End If
        If [1811] = "Investor" Then
            If [#VASUMM.X23] >= 720 Then
                MaxLTV = 65
            Else If [#VASUMM.X23] >= 700 Then
                MaxLTV = 60
            End If
        End If
    End If
End If

If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") And Purpose <> "Cash-Out Refinance" Then
    If [#2] <= 1500000 Then
        If ([1811] = "PrimaryResidence" Or [1811] = "SecondHome") Then
            If [#VASUMM.X23] >= 760 Then
                MaxLTV = 75
            Else If [#VASUMM.X23] >= 740 Then
                MaxLTV = 75
            Else If [#VASUMM.X23] >= 720 Then
                MaxLTV = 75
            Else If [#VASUMM.X23] >= 700 Then
                MaxLTV = 75
            Else If [#VASUMM.X23] >= 660 Then
                MaxLTV = 70
            End If
        End If
    Else If [1811] = "Investor" Then
        If [#VASUMM.X23] >= 720 Then
            MaxLTV = 65
        Else If [#VASUMM.X23] >= 700 Then
            MaxLTV = 60
        End If
    End If
Else If [#2] > 1500000 And [#2] <= 2000000 Then
    If ([1811] = "PrimaryResidence" Or [1811] = "SecondHome")Then
        If [#VASUMM.X23] >= 760 Then
            MaxLTV = 70
        Else If [#VASUMM.X23] >= 740 Then
            MaxLTV = 65
        Else If [#VASUMM.X23] >= 720 Then
            MaxLTV = 60
        Else If [#VASUMM.X23] >= 700 Then
            MaxLTV = 55
        End If
    End If
    If [1811] = "Investor" Then
        If [#VASUMM.X23] >= 720 Then
            MaxLTV = 60
        Else If [#VASUMM.X23] >= 700 Then
            MaxLTV = 55
        End If
    End If
End If

'MaxLTV is based on Loan Size, FICO, Purpose, Doc Type and Prop Type and Occupancy
'Max LTV logic for Primary Residence and Second Home <= $1.5M
'MLD-8489 PJA - Update Minimum Fico on Non-ITIN loans
'MLD-10135 ML - Updated Thresholds for Max Loan amount of 4000000
If [CX.MUS.ISSHORTTERMRENTAL] <> "Y" Then
    If [#2] <= 1500000 Then
        'Full Doc Cash Out - MUS.INCTYPE empty
        If IsEmpty([CX.MUS.INCTYPE]) And Purpose = "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 70
                Else
                    MaxLTV = 0
                End If
            ElseIf [1811] = "Investor" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 65
                Else
                    MaxLTV = 0
                End If
            End If
            'Alt Doc Cash Out - MUS.INCTYPE not empty (all options mean Alt Doc)
        Else If Not IsEmpty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 70
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 70
                Else
                    MaxLTV = 0
                End If
            ElseIf [1811] = "Investor" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 65
                Else
                    MaxLTV = 0
                End If
            End If
            'Full Doc Puchase & R/T
        Else If IsEmpty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 90
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 85
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 85 'Previously 80
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 80 'Previously 75
                Else
                    MaxLTV = 0
                End If
            ElseIf [1811] = "Investor" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 75
                Else
                    MaxLTV = 0
                End If
            End If
            'Alt Doc Puchase & R/T
        Else If Not IsEmpty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 90
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 85
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 85 'Previously 80
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 80 'Previously 75
                Else
                    MaxLTV = 0
                End If
            ElseIf [1811] = "Investor" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 75
                Else
                    MaxLTV = 0
                End If
            End If
        End If
        
        
        'Start LTV Max for Loan Size between $1.5M+ and $2M
    Else If [#2] <= 2000000 Then
        'Full Doc Cash Out
        If IsEmpty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 70
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 70
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 65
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
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 60
                Else
                    MaxLTV = 0
                End If
            End If
            'Alt Doc Cash Out
        Else If Not IsEmpty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 70
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 65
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
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 60
                Else
                    MaxLTV = 0
                End If
            End If
            'Full Doc Purchase & R/T
        Else If IsEmpty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 85
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 70
                Else
                    MaxLTV = 0
                End If
            ElseIf [1811] = "Investor" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 80 'Previously 75
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 70
                Else
                    MaxLTV = 0
                End If
            End If
            'Alt Doc Purchase & R/T
        Else If Not IsEmpty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 85
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 70
                Else
                    MaxLTV = 0
                End If
            ElseIf [1811] = "Investor" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 80 'Previously 75
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 660 Then
                    MaxLTV = 70
                Else
                    MaxLTV = 0
                End If
            End If
        End If
        
        'Start LTV Max for Loan Size between 2M - 3M
    Else If [#2] <= 3000000 Then
        'Full Doc Cash Out
        If IsEmpty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 70
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 680 Then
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
        Else If Not IsEmpty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 70
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 680 Then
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
            'Full Doc Puchase & R/T
        Else If IsEmpty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 680 Then
                    MaxLTV = 70
                Else If [#VASUMM.X23] >= 660 Then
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
        Else If Not IsEmpty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 80
                Else If [#VASUMM.X23] >= 700 Then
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
        If IsEmpty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 60
                Else
                    MaxLTV = 0
                End If
            ElseIf [1811] = "Investor" Then
                MaxLTV = 0
            End If
            'Alt Doc Cash Out
        Else If Not IsEmpty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 65
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 60
                Else
                    MaxLTV = 0
                End If
            ElseIf [1811] = "Investor" Then
                MaxLTV = 0
            End If
            'Full Doc Puchase & R/T
        Else If IsEmpty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 70
                Else
                    MaxLTV = 0
                End If
            ElseIf [1811] = "Investor" Then
                MaxLTV = 0
            End If
            'Alt Doc Puchase & R/T
        Else If Not IsEmpty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
                If [#VASUMM.X23] >= 720 Then
                    MaxLTV = 75
                Else If [#VASUMM.X23] >= 700 Then
                    MaxLTV = 70
                Else
                    MaxLTV = 0
                End If
            ElseIf [1811] = "Investor" Then
                MaxLTV = 0
            End If
        End If
    Else If [#2] <= 4000000 Then
        If [1811] = "PrimaryResidence" Or [1811] = "SecondHome" Then
            If [#VASUMM.X23] >= 720 Then
                If Purpose = "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
                    MaxLTV = 60
                ElseIf Purpose <> "Cash-Out Refinance" Then
                    MaxLTV = 70
                Else
                    MaxLTV = 0
                End If
            Else
                MaxLTV = 0
            End If
        Else
            MaxLTV = 0
        End If
        
        'End Loan Size groups
    End If
End If

'Primary Res cap
If [1811] = "PrimaryResidence" And [#16] >= 2 And [#16] <=4 Then
    MaxLTV = MaxLTV - 5
    Eligibility = Eligibility & "Max LTV capped at " & MaxLTV & " for 2-4 Units." & vbCrLf
End If

If [1811] = "PrimaryResidence" And ([#16] = 3 Or [#16] = 4) And MaxLTV > 80 Then
    MaxLTV = 80
    Eligibility = Eligibility & "Max LTV capped at " & MaxLTV & " for 3-4 Units." & vbCrLf
End If

'Second Homes (1 Unit Only) Maximum LTV = 80% (Purchase & RT); 70% (Cash Out)
If [1811] = "SecondHome" And [#16] = 1 And Purpose <> "Cash-Out Refinance" And MaxLTV > 80 Then
    MaxLTV = 80
    Eligibility = Eligibility & "Max LTV capped at 80% for 1 unit Second Homes Purchase & RT." & vbCrLf
ElseIf [1811] = "SecondHome" And [#16] = 1 And Purpose = "Cash-Out Refinance" And MaxLTV > 70 Then
    MaxLTV = 70
    Eligibility = Eligibility & "Max LTV capped at 70% for 1 unit Second Homes Cash Out." & vbCrLf
End If

'Investment Properties 3-4 Units = Maximum 70% LTV
If [1811] = "Investor" And ([#16] = 3 Or [#16] = 4) And MaxLTV > 70 Then
    MaxLTV = 70
    Eligibility = Eligibility & "Max LTV capped at " & MaxLTV & " for 3-4 Units." & vbCrLf
End If

'Int Only has max LTV 80%
If [#1177] > 0 And MaxLTV > 80 Then
    MaxLTV = 80
    Eligibility = Eligibility & "Max LTV capped at 80% for Interest Only." & vbCrLf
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

'Condotels Max LTV // MLD-10193 EA
If [3315] = "Y" Then
    Eligibility = Eligibility & "Eligible: Condotels must have management approval prior to CTC. LTVs are limited." & vbCRLF
    If MaxLTV > 75 And (Purpose = "Purchase" Or Purpose = "NoCash-Out Refinance") Then
        MaxLTV = 75
        Eligibility = Eligibility & "Max LTV capped at 75% for condotels on purchases and no cash-out refinances." & vbCRLF
    Else If MaxLTV > 65 And Purpose = "Cash-Out Refinance" Then
        MaxLTV = 65
        Eligibility = Eligibility & "Max LTV capped at 65% for condotels on cash-out refinances." & vbCRLF
    End If
End If

'Rural Area Max LTV MLD-9739 ML
If [3314] = "Y" Then
    If MaxLTV > 75 And ([19] = "Purchase" Or [19] = "NoCash-Out Refinance") Then
        MaxLTV = 75
    Else If MaxLTV > 75 And [19] = "Cash-Out Refinance" Then
        MaxLTV = 70
    End If
End If

'----------Start Max LTV/CLTV adjustments-----------
'Investment Properties 2-4 Units = Reduce Program Maximum LTV by 5%
'Declining Market reduces Max LTV and CLTV by 5%
If [CX.AA.LPNEIGHBORHOOD] = "Declining" Then
    MaxLTV = MaxLTV - 5
    MaxCLTV = MaxCLTV - 5
    Eligibility = Eligibility & "Max LTV reduced by 5% due to Declining Markets in Subject Property area." & vbCrLf
End If

If [1811] = "Investor" And ([#16] = 2 Or [#16] = 3 Or [#16] = 4) Then
    MaxLTV = MaxLTV - 5
    Eligibility = Eligibility & "Max LTV capped at " & MaxLTV & " for 2-4 Units." & vbCrLf
End If

'For Refi Cashout Listed in last 6 months, reduce Max LTV by 10%
If [CX.MUS.LISTED1] = "Y" And Purpose = "Cash-Out Refinance" And ([2964] = "None" Or [2964] = "1 Year") Then
    MaxLTV = MaxLTV - 10
    Eligibility = Eligibility & "Max LTV reduced by 10% due to Cashout Refi listed in last 6 months with prepay penalty listed less than 2 years." & vbCrLf
End If

'Max CLTV -- matches the max LTV
MaxCLTV = MaxLTV

'Set Max LTV and CLTV
[PREQUAL.X209] = MaxLTV
[PREQUAL.X210] = MaxCLTV

If [#353] > MaxLTV Then
    Ineligible = Ineligible & "Ineligible LTV: LTV exceeds maximum." & vbCrLf
    IneligibleLTV = IneligibleLTV + 1
End If

If [#976] > MaxCLTV Then
    Ineligible = Ineligible & "Ineligible CLTV: CLTV exceeds maximum." & vbCrLf
    IneligibleLTV = IneligibleLTV + 1
End If

'Max Total Ratio Expanded to 50% for FICO > 680, LTV <= 80%, Primary Residence
MaxTRatio = 43
MaxHRatio = 43
If [#VASUMM.X23] >= 680 And ([1811] = "PrimaryResidence" Or [1811] = "SecondHome") And [#353] <= 80 Then
    MaxTRatio = 50
    MaxHRatio = 50
    Eligibility = Eligibility & "Max Total Debt Ratio expanded to 50% for Primary Residence / Secondary at or below 80% LTV and FICO at or above 680." & vbCrLf
End If

[1791] = MaxTRatio
[1790] = MaxHRatio

If [#742] > MaxTRatio Then
    Ineligible = Ineligible & "Ineligible DTI: Total Debt Ratio exceeds maximum." & vbCrLf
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
'Updated logic -- MLD-10322 (PJA)
If [CX.MUS.UNLEASED] = "Y" And ([#1005] > 0 Or ([FM0128] = "Y" And [#FM0120] > 0)) Then
    MinReserves = MinReserves + 3
    Eligibility = Eligibility & "Reserve requirement increased by 3 months due to use of rental income without a lease." & vbCRLF
End If

'Add 2 months for each financed property for second home and investment (not primary res)
If [#ULDD.X139] > 1 And [1811] <> "PrimaryResidence" Then
    MinReserves = MinReserves + ([#ULDD.X139] - 1) * 2
    Eligibility = Eligibility & "Minimum Reserves Increased by 2 months for each additional financed property." & vbCrLf
End If

[CX.MUS.MINRESERVES] = MinReserves

If [#1548] < MinReserves Then
    Ineligible = Ineligible & "Ineligible Credit: # Months Reserves below Min Reserve Months." & vbCrLf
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
    MaxCash = Min(.02*[#2],2000)
End If

[CX.MUS.MAXCASH] = MaxCash

If [#ULDD.RefinanceCashOutAmount] > MaxCash Then
    Ineligible = Ineligible & "Ineligible Other: Cash Out and Consolidation Payoffs exceed Max Cash Out." & vbCrLf
    IneligibleOther = IneligibleOther + 1
End If

'Min Residual Income if $2500 plus $150 per dependent for Primary & 2nd Home Only
MinResidual = 2500 + [#53]*150

[CX.MUS.MINRESIDUAL] = MinResidual

If [#1325] < MinResidual And [1811] <> "Investor"Then
    Ineligible = Ineligible & "Ineligible Credit: Residual Income below minimum required residual income." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Exclude Alternative Product test for auto-cascade loans
If [CX.ALT.PASS] <> "Y" And [VEND.X309] <> "Cascade" Then
    Ineligible = Ineligible & "Ineligible Other: Non-QM product required to Pass the Alternate Product Evaluation.  Evaluation must have at least one reason noted for why the borrower does not qualify for a Conforming loan." & vbCrLf
    IneligibleOther = IneligibleOther + 1
End If

'Appraisal Review Rules
'2nd Appraisal required for HPML flips (no effective date) or loan > $2M for Retail with 6/17/19 appl date
If [2626] = "Banked - Retail" And (([3856] = "Does" And [#CX.APPRAISERVAL2ND]=0) Or ([#2] > 2000000 And [#CX.APPRAISERVAL2ND]=0 And [@3142] >= #6/17/2019#)) Then
    Eligibility = Eligibility & "Eligible: HPML Flip transactions and loan amount > $2M require 2nd appraisal.  Input 2nd Appraised value on Underwriting Summary when appraisal is received." & vbCrLf
End If

'2nd Appraisal required for HPML flips (no effective date) or loan > $2M for Wholesale/Corr with effective date based on submittal >= 6/17/19
If [2626] <> "Banked - Retail" And (([3856] = "Does" And [#CX.APPRAISERVAL2ND]=0) Or ([#2] > 2000000 And [#CX.APPRAISERVAL2ND]=0 And [@TPO.X4] >= #6/17/2019#)) Then
    Eligibility = Eligibility & "Eligible: HPML Flip transactions and loan amount > $2M require 2nd appraisal.  Input 2nd Appraised value on Underwriting Summary when appraisal is received." & vbCrLf
End If

'Set Eligibility Notation if appraised value >= $1.5M and no CCM Appraisal Review completed
If [#356] >= 1500000 And [2358] <> "CCM" And IsEmpty([2360]) Then
    Eligibility = Eligibility & "Eligible: For appraised value >= $1.5M, a Carrington Capital Management (CCM) appraisal required.  Underwriter must submit appraisal to CCM and once a satisfactory review has been completed by CCM, input the Review Type and Review Completion date on the Underwriter Summary form." & vbCrLf
End If

'Set Eligibility Notation if Desk Review or 2nd appraisal is required and not yet input -- required if LTV > 80% or Loan Amt >= $1.5M (Investment property)
If ([#2] >= 1500000 Or [#353] > 80) And [#2361]=0 And [#CX.APPRAISERVAL2ND]=0 And [1811]="Investor" Then
    Eligibility = Eligibility & "Eligible: Desk Review required if LTV > 80% or Loan Amount >= $1.5M.  Input Desk Review value on Underwriting Summary when report is received.  Value must be within 10% of appraised value." & vbCrLf
End If

'If Desk/Field Review Value is not within 10% of original value
If [#2361]> 0 And [#CX.AR.REVVARIANCE] < -10 And [1401].startswith("N") Then
    Ineligible = Ineligible & "Ineligible Collateral: Desk or Field Review input is more than 10% below the original appraised value. See Guidelines and UW Manager for direction." & vbCrLf
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Impound Waiver Ineligibility
If [2294] = "No Impounds" And [3135] = "does" Then
    Ineligible = Ineligible & "Ineligible Other: This is an HPML Loan therefore escrows cannot be waived and no Escrow Exception is allowed" & vbCrLf
    IneligibleOther = IneligibleOther + 1
Else If (([2294] = "No Impounds" And [#VASUMM.X23] < 700) Or ([2294] = "No Impounds" And [#353] > 80)) And State <> "DC" Then
    Ineligible = Ineligible & "Ineligible Other: Loan Doesn't Meet the Prime Advantage Escrow Waiver Requirements" & vbCrLf
    IneligibleOther = IneligibleOther + 1
Else If [2294] = "No Impounds" And [#353] > 80 And State = "DC" Then
    Ineligible = Ineligible & "Ineligible Other: Loan Doesn't Meet the Prime Advantage Escrow Waiver Requirements" & vbCrLf
    IneligibleOther = IneligibleOther + 1
Else If [2294] = "No Impounds" Then
    Eligibility = Eligibility & "Eligible: Loan Qualifies For Prime Advantage Escrow Waiver" & vbCrLf
End If

'Tradelines -- Min 2 required
If [#2564] < 2 Then
    Ineligible = Ineligible & "Ineligible Credit: Product does not qualify for Limited Tradelines and require minimum of 2 tradelines.  See guidelines for details." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
Else If [#2564] = 2 Then
    Eligibility = Eligibility & "Eligible: Loan has only 2 tradelines -- they must be reporting for 24+ months with 0x60 payments in last 12 months for both tradelines.  See guidelines for details." & vbCrLf
End If

'State Restrictions
If [2626] = "Correspondent" Then
    If State = "NH" And [1811] = "PrimaryResidence" Then
        Ineligible = Ineligible & "Ineligible Collateral: product not allowed in Primary Residence properties in NH." & vbCrLf
        IneligibleCollateral = IneligibleCollateral + 1
    End If
Else
    If State = "MA" Or (State = "NH" And [1811] = "PrimaryResidence") Then
        Ineligible = Ineligible & "Ineligible Collateral: product not allowed in MA, and Primary Residence properties in NH." & vbCrLf
        IneligibleCollateral = IneligibleCollateral + 1
    End If
End If

'No Int Only in WV and TX50a6
If [#1177] > 0 And (State = "WV" Or State = "TX") Then
    Ineligible = Ineligible & "Ineligible Collateral: Interest Only product not allowed in TX and WV." & vbCrLf
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Tennessee 2nd Lien
If [2626] <> "Banked - Retail" And State = "TN" And [420] = "SecondLien" Then
    Ineligible = Ineligible & "Ineligible Other: 2nd Lien Products not allowed in the state of TN" & vbCrLf
    IneligibleOther = IneligibleOther + 1
End If

'Coops, Manuf, Rural, Non-Warrantable Condos not eligible
'Non-Warrantable Condos are Eligible with Management Review // MLD-10154 PJA
'Rural Properties are eligible with CCM Review MLD-9687/ Bug MLDP-15926
If [1553] = "Cooperative" Or [1041] = "Cooperative" Or [1553].contains("Manuf") Or [1041].contains("Manuf") Or IsEmpty([1066]) Then
    Ineligible = Ineligible & "Ineligible Collateral: Property type not allowed (Coops, Manufactured, Leasehold, 3-4 units, etc." & vbCrLf
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Leasehold Eligibility MLD-10152
If [1066] = "Leasehold" Then
    Eligibility = Eligibility & "Eligible: Leasehold estates may be eligible. Access the Leasehold popup form To determine eligibility."
End If

'Bank Statements require self-employment from at least one borrower
If [CX.MUS.INCTYPE].contains("Month") And Not([FE0115] = "Y" Or [FE0115#2] = "Y" Or [FE0215] = "Y" Or [FE0215#2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Credit: Bank Statement documentation requires at least one borrower to be self-employed.  Please correct employment on loan application or change documentation type." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'1099 require self-employment from at least one borrower
If [CX.MUS.INCTYPE].contains("1099") And Not([FE0115] = "Y" Or [FE0115#2] = "Y" Or [FE0215] = "Y" Or [FE0215#2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Credit: 1099 documentation requires at least one borrower to be self-employed.  Please correct employment on loan application or change documentation type." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Profit & Loss require self-employment from at least one borrower
If [CX.MUS.INCTYPE].contains("Profit") And Not([FE0115] = "Y" Or [FE0115#2] = "Y" Or [FE0215] = "Y" Or [FE0215#2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Credit: Profit and Loss documentation requires at least one borrower to be self-employed.  Please correct employment on loan application or change documentation type." & vbCrLf
    IneligibleCredit = IneligibleCredit + 1
End If

'Require Mortgage lates to be entered when unverified housing expenses = N
If [CX.MUS.UNVERIF.HOUSING] <> "Y" And (IsEmpty([2558]) Or IsEmpty([2559]) Or IsEmpty([2560]) Or IsEmpty([2561])) Then
    Ineligible = Ineligible & "Ineligible Other: Please complete # of Mortgage/rental lates. If no lates, enter 0" & vbCrLf
    IneligibleOther = IneligibleOther + 1
End If

'MAUS High Risk
If [1811] = "Investor" And [CX.MAUS.HighRisk] = "Y" Then
    Eligibility = Eligibility & "Eligible: High Risk County: AVM Required. Obtain Desk Review for variances with appraised value up to 9.99%, field review for variances of 10%-19.99% or no hit, or Second Appraisal for variances of 20%+. Order Collateral Review on Underwriting Additional Authorization screen once all collateral docs are received." & vbCRLF
End If

'Messages/Conditions
If IsEmpty([CX.ALT.CERTDATE]) Then
    Message = Message & "Message: Underwriter must certify that the Alternate Product Evaluation has been completed with at least one reason why the loan did not qualify for a Conforming product" & vbCrLf
End If
If IsEmpty([Document.DateReceived.CMS - Tangible Net Benefit Form]) And Purpose <> "Purchase" And [14] <> "OH" Then
    Message = Message & "Condition: Refinance must have CMS - Tangible Net Benefit form completed and in the eFolder prior to Approval." & vbCrLf
End If
If IsEmpty([CX.NTB.CERTDATE]) And Purpose <> "Purchase" Then
    Message = Message & "Condition: Underwriter must certify Net Tangible Benefit before Clear to Close.  Go to Net Tangible Benefit form and complete Underwriter Certification." & vbCrLf
End If
If [#2564] < 10 Then
    Message = Message & "Message: Review tradelines to confirm they meet Tradeline requirements per guidelines.  3 reporting for 12+ months with activity in last 12 months; or 2 reporting for 24+ months with activity in last 12 months; 0x60 last 12 months.  Exclude credit lines without obligation to pay." & vbCrLf
End If

'Use of rental without a lease if there is rental income
If [#906] > 0 Then
    Message = Message & "Condition: Use of Rental Income Without a Lease requires 3 months additional reserves to standard requirement." & vbCrLf
End If

'If Asset Conversion Income present, indicate requirements
If [#CX.AD.INCOMEUSED] > 0 Then
    Message = Message & "Condition: Asset Conversion Income should be validated by Underwriter according to guidelines.  36-month seasoning for all assets used required and documentation required to validate assets used." & vbCrLf
End If

'Unverifiable housing history requires VOR/VOM for all months available
If [CX.MUS.UNVERIF.HOUSING] = "Y" Then
    Message = Message & "Message: Unverifiable housing history requires VOR/VOM to be obtained for all months available reflecting paid as agreed." & vbCrLf
End If

'Message if not first time homebuyer but 1003 indicating that all borrowers have not owned in last 3 years
If [934] <> "Y" And [403] = "No" And [1108] <> "Yes" Then
    Message = Message & "Message: 1003 Declarations for borrower(s) indicate no property ownership in last 3 years and First Time Homebuyer indicator is No.  Please confirm that borrower(s) are not First Time Homebuyers or update First Time Homebuyer indicator to Yes." & vbCrLf
End If

'Message if "no primary housing expense" = Y and "unverifiable housing history" = N
If [FR0115] = "NoPrimaryHousingExpense" And [CX.MUS.UNVERIF.HOUSING] <> "Y" Or [FR0215] = "NoPrimaryHousingExpense" And [CX.MUS.UNVERIF.HOUSING] <> "Y" Then
    Message = Message & "Message: Borrower(s) have indicated No Primary Housing Expense, please confirm that the loan has some verifiable housing history or check the Unverifiable Housing History indicator." & vbCrLf
End If

'Set M-AUS Result -- and exception override if authorized based on exception categories
'If exception needs re-approval, add to exception messages
If Not IsEmpty([CX.UWX.CHANGES]) Then
    Exception = Exception & "IMPORTANT: " & [CX.UWX.CHANGES]
End If

'Test LTV and CLTV for valid exception
If IneligibleLTV > 0 And [CX.UWEXCEPTLTVCLTVDECISION] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for LTV/CLTV and LTV/CLTV Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & vbCrLf
End If

'Test Total Debt Ratio for valid exception
If IneligibleDTI > 0 And [CX.UWEXCEPTDEBTRATIODECISION] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for Total Debt Ratio and Total Debt Ratio Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & vbCrLf
End If
If IneligibleCollateral > 0 And [CX.UWEXCEPTCOLLATERALDECISIO] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for Collateral and Collateral Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & vbCrLf
End If
If IneligibleCredit + IneligibleOther > 0 And [CX.UWEXCEPTCREDITDECISION] = "Approved" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
    Exception = Exception & "*** Eligibility Exception Authorized for Credit/Other and Credit/Other Ineligibility Reasons will be ignored by M-AUS.  See UW Exception details on Underwriting Additional Authorization form. ***" & vbCrLf
End If

'If appropriate exception type is not approved, make loan ineligible
If (IneligibleCredit + IneligibleOther > 0 And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Or (IneligibleCollateral > 0 And [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved") Or (IneligibleDTI > 0 And [CX.UWEXCEPTDEBTRATIODECISION] <> "Approved") Or (IneligibleLTV > 0 And [CX.UWEXCEPTLTVCLTVDECISION] <> "Approved") Then
    [CX.MUS.ELIGIBILITY] = "Manual Ineligible"
Else If Ineligible = "" Then
    [CX.MUS.ELIGIBILITY] = "Manual Eligible"
End If

'Show Ineligibility Counts
If Ineligible <> "" Then
    Ineligible = Ineligible & "Ineligibility Summary -- LTV/CLTV Errors: " & IneligibleLTV & " ; DTI Errors: " & IneligibleDTI & " ; Credit Errors: " & IneligibleCredit & " ; Collateral Errors: " & IneligibleCollateral & " ; Other Errors: " & IneligibleOther & vbCrLf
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
History = "Updated on: " & [CX.MUS.UPDATED] & "  Updated by: " & [CX.MUS.UPDATEDBY] & "   Program Type: " & [CX.MUS.PROGRAMTYPE] & "   Eligibility: " & [CX.MUS.ELIGIBILITY] & "   Credit Grade: "& [2343] & "   Mtg Lates (30, 60, 90, 120): " & [#2558] & "," & [#2559] & "," & [#2560] & "," & [#2561] & "    Seasoning (BK, FC, ShortSale/Mod, DIL): " & [#CX.MUS.BKMONTHS] & "," & [#CX.MUS.FCMONTHS] & "," & [#CX.MUS.SSMONTHS] & "," & [#CX.MUS.DILMONTHS] & "   LTV: " & [#353] & "   DTI: " & [#742] & "   Reserve Months: " & [#1548] & "   Residual Income: " & [#1325] & vbCrLf & vbCrLf
[CX.MUS.HISTORY] = History & [CX.MUS.HISTORY]
'End Code
