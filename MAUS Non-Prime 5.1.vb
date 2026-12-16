'Non-Prime M-AUS logic for version 5.1 (all occupancy types)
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
[CX.MUS.VERSION] = "5.1"
[CX.MATRIX.VERSION] = "10.9"
[CX.GUIDELINE.VERSION] = "10.0"

'Clear MAUS Status and set to Manual UW
[CX.MUS.ELIGIBILITY] = ""
[1543] = "Manual Underwriting"

'Calculate Residual Income
Fields.Lock("1325")
[1325] = [#1389] - [#1742]

If [#CX.AD.INCOMEUSED] > 0 And [CX.MUS.INCTYPE] = "" Then
    Ineligible = Ineligible & "Asset Conversion Income is not allowed on Standard Documentation, please clear Asset Conversion income from the Verification of Other Income screen or change the Doc Type to one that allows Asset Conversion." & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

'Calc Cashout Plus Debt Consol. Amount
If Purpose <> "Purchase" And [#142] <= 0 Then
    [ULDD.RefinanceCashOutAmount] = -[#142]+[#PREQUAL.X250]
End If

'Set Housing Event Seasoning Method (use end date of Appl, Closing, or Note)
[CX.MUS.SEASONINGEND] = "Closing"

'Calc BK Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
If [2568] = "13" And [2570] = "Discharged" Then
    CreditGradeBK = 1
    Eligibility = Eligibility & "Eligible: Discharged BK 13 eligible if discharged prior to closing." & vbCRLF
Else If [2568] = "13" And IsEmpty([2570]) Then
    CreditGradeBK = 1
    Eligibility = Eligibility & "Eligible: Active BK 13 eligible if 12-month repayment period elapsed, plan payments made on time for last 12 months, and court has given written permission to enter into loan transaction." & vbCRLF
Else If [2568] = "13" And [#CX.MUS.BKMONTHS] >= 12 Then
    CreditGradeBK = 1
Else If Not IsEmpty([2568]) And [2568] <> "None" And IsEmpty([2569]) Then
    CreditGradeBK = 9
    Ineligible = Ineligible & "Ineligible Credit: Bankruptcy 7 or 11 indicated with no Finalized date." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
Else If [#CX.MUS.BKMONTHS] >= 24 Or IsEmpty([2569]) Then
    CreditGradeBK = 1
Else If [#CX.MUS.BKMONTHS] >= 12 Then
    CreditGradeBK = 4
Else
    CreditGradeBK = 5
End If

'Calc FC Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
If [2339]="Y" And IsEmpty([2571]) Then
    CreditGradeFC = 9
    Ineligible = Ineligible & "Ineligible Credit: Foreclosure indicated with no Satisfied date." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
Else If [#CX.MUS.FCMONTHS] >= 24 Or IsEmpty([2571]) Then
    CreditGradeFC = 1
Else If [#CX.MUS.FCMONTHS] >= 12 Then
    CreditGradeFC = 4
Else
    CreditGradeFC = 5
    Eligibility = Eligibility & "Eligible: Recent Foreclosure requires 0x30 since housing event." & vbCRLF
End If

'Calc SS/Mod Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
If [#CX.MUS.SSMONTHS] >= 24 Or IsEmpty([CX.UW.SHORTSALE]) Then
    CreditGradeSS = 1
Else If [#CX.MUS.SSMONTHS] >= 12 Then
    CreditGradeSS = 4
Else
    CreditGradeSS = 5
    Eligibility = Eligibility & "Eligible: Recent Shortsale/Mod. requires 0x30 since housing event." & vbCRLF
End If

'Calc DIL Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
If [#CX.MUS.DILMONTHS] >= 24 Or IsEmpty([CX.UW.DEEDINLIEU]) Then
    CreditGradeDIL = 1
Else If [#CX.MUS.DILMONTHS] >= 12 Then
    CreditGradeDIL = 4
Else
    CreditGradeDIL = 5
    Eligibility = Eligibility & "Eligible: Recent Deed In Lieu requires 0x30 since housing event." & vbCRLF
End If

'Calc Lates Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
If ([#CX.MUS.LATESSINCEEVENT] > 0 Or IsEmpty([CX.MUS.LATESSINCEEVENT])) And (CreditGradeBK = 5 Or CreditGradeFC = 5 Or CreditGradeSS = 5 Or CreditGradeDIL = 5) Then
    'Recent Housing Event can't have any lates
    CreditGradeLates = 9
    Ineligible = Ineligible & "Ineligible Credit: With Recent House Event (Credit Grade C), number of lates since BK/FC field must be completed and must be zero lates since event." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
Else If Not IsEmpty([CX.MUS.LATESSINCEEVENT]) And [#CX.MUS.LATESSINCEEVENT]=0 And (CreditGradeBK = 5 Or CreditGradeFC = 5 Or CreditGradeSS = 5 Or CreditGradeDIL = 5) Then
    'Recent Housing Event with no lates is OK
    CreditGradeLates = 5
Else If [#2561] > 0 And Not (CreditGradeBK = 5 Or CreditGradeFC = 5 Or CreditGradeSS = 5 Or CreditGradeDIL = 5) Then
    CreditGradeLates = 9
    Ineligible = Ineligible & "Ineligible Credit: Mortgage lates exceed program requirements." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
Else If [#2559]+[#2560]+[#2561] > 0 Then
    CreditGradeLates = 4
Else
    CreditGradeLates = 1
End If

Dim newqualscore As Integer = [#VASUMM.X23]
'Tradelines -- Min 2 required unless PrimRes/SecondHome, 10% borr contribution, and 6 mos reserves
'Updated for Investor exemption of Limited Tradelines; investment properties with limited tradelines ineligible without credit exception -- MLD-10322 (PJA)
If [#2564] < 2 And ((100 - [#353] - [#CX.MUS.GIFTPERC] < 10) Or [#1548] < 6 Or Not IsEmpty([CX.MUS.INCTYPE])) Then
    Ineligible = Ineligible & "Ineligible Credit: Minimum of 2 qualifying tradelines required and loan does not qualify for Limited Tradelines exemption.  See guidelines for details." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
Else If [1811] = "Investor" And [#2564] < 2 And Not ([CX.UWEXCEPTCREDITDECISION] = "Approved" And ([CX.UWEXCEPTCREDIT1] = "Tradelines" Or [CX.UWEXCEPTCREDIT2] = "Tradelines")) Then
    Ineligible = Ineligible & "Ineligible: Limited Tradelines not permitted for Investment Properties." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
Else If [#2564] < 2 And [1811] <> "Investor" Then
    Eligibility = Eligibility & "Eligible: Loan qualifies under Limited Tradelines requirements, but additional restrictions may apply.  See guidelines for details." & vbCRLF
    If [#VASUMM.X23] <= 580 Then
        newqualscore = [#VASUMM.X23]
    Else
        newqualscore = 580
    End If
Else If [#2564] = 2 Then
    Eligibility = Eligibility & "Eligible: Loan has only 2 tradelines -- they must be reporting for 24+ months with 0x60 payments in last 12 months for both tradelines.  See guidelines for details." & vbCRLF
End If

'Calc FICO Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
'MLD-8489 PJA - Alt Doc now 600 FICO (Previously 620) - REMOVED per MLD-10321 (PJA)
CreditGradeFICO = 1
If newqualscore <> 0 And newqualscore < 550 Then
    CreditGradeFICO = 9
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 550." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
Else If newqualscore < 620 And ([1811]="SecondHome" Or [934] = "Y") Then
    CreditGradeFICO = 9
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 620 for Second Home or 1st Time Homebuyer." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'LOGIC REMOVED (from above): FICO eligibility restriction for Alt Doc no longer a restriction - MLD-10321 (PJA)
'Else If newqualscore < 600 And Not IsEmpty([CX.MUS.INCTYPE]) Then
'    CreditGradeFICO = 9
'    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 600 for Alt. Doc programs." & vbCRLF
'    IneligibleCredit = IneligibleCredit + 1
'End If

'1/16/2025 MLD-8855: Borrowers must have at least one FICO above 550
If ([CX.UWEXCEPTCREDIT1] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Or ([CX.UWEXCEPTCREDIT2] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Then
    If (Max([#67#1], [#1450#1], [#1414#1]) < 500) Or (Not IsEmpty([4004#1]) And Max([#60#1], [#1452#1], [#1415#1]) < 500) Or (Not IsEmpty([4000#2]) And Max([#67#2], [#1450#2], [#1414#2]) < 500) Or (Not IsEmpty([4004#2]) And Max([#60#2], [#1452#2], [#1415#2]) < 500) Or (Not IsEmpty([4000#3]) And Max([#67#3], [#1450#3], [#1414#3]) < 500) Or (Not IsEmpty([4004#3]) And Max([#60#3], [#1452#3], [#1415#3]) < 500) Or (Not IsEmpty([4000#4]) And Max([#67#4], [#1450#4], [#1414#4]) < 500) Or (Not IsEmpty([4004#4]) And Max([#60#4], [#1452#4], [#1415#4]) < 500) Or (Not IsEmpty([4000#5]) And Max([#67#5], [#1450#5], [#1414#5]) < 500) Or (Not IsEmpty([4004#5]) And Max([#60#5], [#1452#5], [#1415#5]) < 500) Or (Not IsEmpty([4000#6]) And Max([#67#6], [#1450#6], [#1414#6]) < 500) Or (Not IsEmpty([4004#6]) And Max([#60#6], [#1452#6], [#1415#6]) < 500) Then
        Ineligible = Ineligible & "Ineligible Credit: All Borrowers must meet the minimum FICO Requirements (CFA 500, CFA+ 620, CPA 660)" & vbCRLF
        IneligibleCredit = IneligibleCredit + 1
    End If
End If

'Take worst Of credit grade calcs And translate To grade String (1=A, 4=B, 5=C, 9=FAIL)
CreditGrade = Max(CreditGradeBK,CreditGradeFC,CreditGradeSS,CreditGradeDIL,CreditGradeLates,CreditGradeFICO)
[2343] = Pick(CreditGrade,"None","A","None","None","B","C","","","","FAIL")

'Set Thresholds
'Max Loan Amount is $750k for C Grade
If [2343] = "C"  Then
    MaxLoan = 750000
Else
    MaxLoan = 1500000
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

'Third Party Written VOE Condition
If [CX.MUS.INCTYPE] = "Third-Party Written VOE" Then
    Message = Message & "Condition: CMS may issue an initial decision using a hand-written or TPO-provided Written VOE, but must obtain an automated or third-party Written VOE directly from the service provider for the final income calculation." & vbCRLF
End If

'ITIN Eligibility Updates
If [CX.ITININDICATOR] = "Y" And [19] = "Cash-Out Refinance" Then
    Ineligible = Ineligible & "Ineligible Other: Cash-Out Refinances are not permissible on ITIN Loans" & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

If [CX.ITININDICATOR] = "Y" And [19] <> "Cash-Out Refinance" And [#VASUMM.X23] < 590 Then
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 590." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Vesting ITIN Eligibility
If [CX.VESTING.LLC] = "X" And [1811] <> "Investor" Then
    Ineligible = Ineligible & "Ineligible: Vesting under LLC is available only for Non-Agency Investment Properties." & vbCRLF
End If

If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") Then
    Eligibility = Eligibility & "Eligible: LTV Is reduced by 5% For ITIN borrowers With a gift of equity. See guidelines For additional requirements." & vbCRLF
End If

If [CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") Then
    Eligibility = Eligibility & "Eligible: Borrowers With a gift of equity are limited To Cash Out LTVs. See guidelines For additional requirements." & vbCRLF
End If

'Check VOL for any non-property related liens being paid off when vesting under LLC
'Check VOL for any non property related liens being paid off on all Investment Properties, regardless of LLC -- MLD-10322 (PJA)
Dim notApplicableVOL As Boolean = False

For volCount As Integer = 1 To 45
    Dim vType = Fields("FL" & volCount.ToString("D2") & "08")
    Dim vToBePaid = Fields("FL" & volCount.ToString("D2") & "18")
    If vToBePaid = "Y" And Not (vType = "MortgageLoan" Or vType = "HELOC" Or vType = "Taxes" Or vType = "TaxLien" Or vType = "CollectionsJudgementsAndLiens") Then
        notApplicableVOL = True
        Exit For
    End If
Next

If [1811] = "Investor" And notApplicableVOL Then
    Ineligible = Ineligible & "Ineligible: Only property-related liens may be paid off for business purpose loans, verify payoff Account Types on VOL." & vbCRLF
Else If [CX.VESTING.LLC] = "X" And notApplicableVOL Then
    Ineligible = Ineligible & "Ineligible: Only property-related liens may be paid off when vesting under LLC, verify payoff Account Types on VOL." & vbCRLF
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

'ITIN Max LTV Updates *Excluding Gift of Equity
If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] <> "GiftOfPropertyEquity" Or [URLARGG0218] <> "GiftOfPropertyEquity") And Purpose <> "Cash-Out Refinance" Then
    If [#2] <= 750000 And [CX.2343] = "A" Then
        If [#VASUMM.X23] >= 680 Then
            MaxLTV = 70
        Else If [#VASUMM.X23] >= 660 Then
            MaxLTV = 65
        Else If [#VASUMM.X23] >= 620 Then
            MaxLTV = 60
        Else If [#VASUMM.X23] >= 590 Then
            MaxLTV = 55
        End If
    Else If [#2] <= 750000 And [CX.2343] = "B" Then
        If [#VASUMM.X23] >= 680 Then
            MaxLTV = 65
        Else If [#VASUMM.X23] >= 620 Then
            MaxLTV = 60
        Else If [#VASUMM.X23] >= 590 Then
            MaxLTV = 55
        End If
    Else If [#2] <= 750000 And [CX.2343] = "C" Then
        If [#VASUMM.X23] >= 590 Then
            MaxLTV = 50
        End If
    Else If [#2] > 750000 And [#2] <= 1500000 And [CX.2343] = "A" Then
        If [#VASUMM.X23] >= 680 Then
            MaxLTV = 65
        Else If [#VASUMM.X23] >= 660 Then
            MaxLTV = 60
        Else If [#VASUMM.X23] >= 620 Then
            MaxLTV = 55
        Else If [#VASUMM.X23] >= 590 Then
            MaxLTV = 50
        End If
    Else If [#2] > 750000 And [#2] <= 1500000 And [CX.2343] = "B" Then
        If [#VASUMM.X23] >= 680 Then
            MaxLTV = 60
        Else If [#VASUMM.X23] >= 660 Then
            MaxLTV = 55
        Else If [#VASUMM.X23] >= 620 Then
            MaxLTV = 50
        Else If [#VASUMM.X23] >= 590 Then
            MaxLTV = 45
        End If
    End If
End If

'ITIN Max LTV with Gift of Equity
If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") And Purpose <> "Cash-Out Refinance" Then
    If [#2] <= 750000 And [CX.2343] = "A" Then
        If [#VASUMM.X23] >= 680 Then
            MaxLTV = 65
        Else If [#VASUMM.X23] >= 660 Then
            MaxLTV = 60
        Else If [#VASUMM.X23] >= 620 Then
            MaxLTV = 55
        Else If [#VASUMM.X23] >= 590 Then
            MaxLTV = 50
        End If
    Else If [#2] <= 750000 And [CX.2343] = "B" Then
        If [#VASUMM.X23] >= 680 Then
            MaxLTV = 60
        Else If [#VASUMM.X23] >= 620 Then
            MaxLTV = 55
        Else If [#VASUMM.X23] >= 590 Then
            MaxLTV = 50
        End If
    Else If [#2] <= 750000 And [CX.2343] = "C" Then
        If [#VASUMM.X23] >= 590 Then
            MaxLTV = 45
        End If
    Else If [#2] > 750000 And [#2] <= 1500000 And [CX.2343] = "A" Then
        If [#VASUMM.X23] >= 680 Then
            MaxLTV = 60
        Else If [#VASUMM.X23] >= 660 Then
            MaxLTV = 55
        Else If [#VASUMM.X23] >= 620 Then
            MaxLTV = 50
        Else If [#VASUMM.X23] >= 590 Then
            MaxLTV = 45
        End If
    Else If [#2] > 750000 And [#2] <= 1500000 And [CX.2343] = "B" Then
        If [#VASUMM.X23] >= 680 Then
            MaxLTV = 55
        Else If [#VASUMM.X23] >= 660 Then
            MaxLTV = 50
        Else If [#VASUMM.X23] >= 620 Then
            MaxLTV = 45
        Else If [#VASUMM.X23] >= 590 Then
            MaxLTV = 40
        End If
    End If
    
    'MaxLTV is based on Credit Grade, Loan Amount, FICO, Purpose, and Prop Type
    'Max LTV Grid (1=A, 4=B, 5=C, 9=FAIL)
    'Updated with MLD-9739 ML
Else If ([#2] <= 750000 And Purpose = "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y") Or (([#2] <= 750000 And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y") And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))  Then
    If newqualscore >= 640 Then
        MaxLTV = Pick(CreditGrade, 0, 70, 0, 0, 70, 55, 0, 0, 0, 0)
    Else If newqualscore >= 620 Then
        MaxLTV = Pick(CreditGrade, 0, 70, 0, 0, 65, 55, 0, 0, 0, 0)
    Else If newqualscore >= 580 Then
        MaxLTV = Pick(CreditGrade, 0, 65, 0, 0, 60, 55, 0, 0, 0, 0)
    Else If newqualscore >= 550 Then
        MaxLTV = Pick(CreditGrade, 0, 60, 0, 0, 60, 55, 0, 0, 0, 0)
    End If
Else If [#2] <= 750000 And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" And ([URLARGG0118] <> "GiftOfPropertyEquity" Or [URLARGG0218] <> "GiftOfPropertyEquity") Then
    If newqualscore >= 640 Then
        MaxLTV = Pick(CreditGrade, 0, 80, 0, 0, 75, 60, 0, 0, 0, 0)
    Else If newqualscore >= 620 Then
        MaxLTV = Pick(CreditGrade, 0, 75, 0, 0, 70, 60, 0, 0, 0, 0)
    Else If newqualscore >= 580 Then
        MaxLTV = Pick(CreditGrade, 0, 70, 0, 0, 70, 60, 0, 0, 0, 0)
    Else If newqualscore >= 550 Then
        MaxLTV = Pick(CreditGrade, 0, 65, 0, 0, 65, 60, 0, 0, 0, 0)
    End If
Else If ([#2] > 750000 And Purpose = "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y") Or (([#2] > 750000 And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y") And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity")) Then
    If newqualscore >= 640 Then
        MaxLTV = Pick(CreditGrade, 0, 65, 0, 0, 60, 0, 0, 0, 0, 0)
    Else If newqualscore >= 620 Then
        MaxLTV = Pick(CreditGrade, 0, 65, 0, 0, 60, 0, 0, 0, 0, 0)
    Else If newqualscore >= 580 Then
        MaxLTV = Pick(CreditGrade, 0, 60, 0, 0, 55, 0, 0, 0, 0, 0)
    Else If newqualscore >= 550 Then
        MaxLTV = Pick(CreditGrade, 0, 55, 0, 0, 55, 0, 0, 0, 0, 0)
    End If
Else If [#2] > 750000 And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" And ([URLARGG0118] <> "GiftOfPropertyEquity" Or [URLARGG0218] <> "GiftOfPropertyEquity") Then
    If newqualscore >= 640 Then
        MaxLTV = Pick(CreditGrade, 0, 75, 0, 0, 70, 0, 0, 0, 0, 0)
    Else If newqualscore >= 620 Then
        MaxLTV = Pick(CreditGrade, 0, 70, 0, 0, 65, 0, 0, 0, 0, 0)
    Else If newqualscore >= 580 Then
        MaxLTV = Pick(CreditGrade, 0, 65, 0, 0, 60, 0, 0, 0, 0, 0)
    Else If newqualscore >= 550 Then
        MaxLTV = Pick(CreditGrade, 0, 60, 0, 0, 55, 0, 0, 0, 0, 0)
    End If
End If

'Max 75% for Units
If MaxLTV > 75 And [#16] > 1 Then
    MaxLTV = 75
    Eligibility = Eligibility & "Max LTV capped at 75% for 2-4 Units." & vbCRLF
End If

'Max 70% for 2nd Home
If MaxLTV > 70 And [1811] = "SecondHome" Then
    MaxLTV = 70
    Eligibility = Eligibility & "Max LTV capped at 70% for Second Home." & vbCRLF
End If

If [1811] = "Investor" And [CX.MUS.1STINVEST] = "Y" And MaxLTV > 65 Then
    MaxLTV = 65
End If

'Max CLTV -- 90% standard except on TX Home Equity
If [CX.TXHOMEEQUITY] = "Y" Then
    MaxCLTV = 80
Else
    MaxCLTV = 90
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

'MLD-8489 PJA - Max LTV 65% for Alt Docs, Purch/Rate & term / Max LTV 60% for Alt Docs, Cash Out where FICO > 600
'UPDATE to impose Max LTV 65% for Alt Docs where FICO < 620 regardless of Purpose and FICOs between 600-619 - MLD-10321 (PJA)
If Not IsEmpty([CX.MUS.INCTYPE]) And [#VASUMM.X23] < 620 Then
    If MaxLTV > 65 Then
        MaxLTV = 65
    End If
End If

'Rural Area Max LTV MLD-9739 ML
If [3314] = "Y" Then
    If MaxLTV > 75 And ([19] = "Purchase" Or [19] = "NoCash-Out Refinance") Then
        MaxLTV = 75
    Else If MaxLTV > 70 And [19] = "Cash-Out Refinance" Then
        MaxLTV = 70
    End If
End If

'----------Start Max LTV/CLTV adjustments-----------
'For Refi Cashout Listed in last 6 months, reduce Max LTV by 10%
If [CX.MUS.LISTED1] = "Y" And Purpose = "Cash-Out Refinance" And [2964] <> "2 Years" Then
    MaxLTV = MaxLTV - 10
    Eligibility = Eligibility & "Max LTV reduced by 10% due to Cashout Refi listed in last 6 months." & vbCRLF
End If

'Declining Market reduces Max LTV and CLTV by 5%
If [CX.AA.LPNEIGHBORHOOD] = "Declining" Then
    MaxLTV = MaxLTV - 5
    MaxCLTV = MaxCLTV - 5
    Eligibility = Eligibility & "Max LTV reduced by 5% due to Declining Markets in Subject Property area." & vbCRLF
End If

'Elgiblity for Rural Area and CCM Review Date
If [3314] = "Y" And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
    Eligibility = Eligibility & "Eligible Collateral: Appraisal(s) must be reviewed by CCM due to rural property location" & vbCRLF
End If

'Investment Property -- MLD-10322 (PJA)
If [1811] = "Investor" Then   
    'Max LTV reduced by 5% for Credit Grade A/B (CLTV = LTC as subordinate financing is not allowed for investment properties) -- MLD-10322 (PJA)
    If [2343] = "A" Or [2343] = "B" Then
        MaxLTV = MaxLTV - 5
        MaxCLTV = MaxLTV
        Eligibility = Eligibility & "Max LTV and CLTV reduced by 5% due to Investment Property." & vbCRLF
    End If

    'Cash-Out LOE required -- MLD-10322 (PJA)
    If Purpose = "Cash-Out Refinance" Then
        Eligibility = Eligibility & "Eligible: Cash Out Refinances are limited to Business Purpose.  Borrower must provide a Cash Out LOE." & vbCRLF
    End If

    'Credit Grade C ineligible without credit exception Other or Seasoning -- MLD-10322 (PJA)
    If [2343] = "C" And Not ([CX.UWEXCEPTCREDITDECISION] = "Approved" And ([CX.UWEXCEPTCREDIT1] = "Other" Or [CX.UWEXCEPTCREDIT2] = "Other" Or [CX.UWEXCEPTCREDIT1] = "Seasoning" Or [CX.UWEXCEPTCREDIT2] = "Seasoning")) Then
        Ineligible = Ineligible & "Ineligible: Grade C not permitted for Investment Properties." & vbCRLF
        IneligibleCredit = IneligibleCredit + 1
    End If
End If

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

'Max Total Ratio based on FICO and Grade
If newqualscore >= 620 Then
    MaxTRatio = Pick(CreditGrade, 0, 50, 0, 0, 50, 43, 0, 0, 0, 0)
Else
    MaxTRatio = 43
End If

[1791] = MaxTRatio
[1790] = MaxTRatio

If [#742] > MaxTRatio Then
    Ineligible = Ineligible & "Ineligible DTI: Total Debt Ratio exceeds max." & vbCRLF
    IneligibleDTI = IneligibleDTI + 1
End If

'Min Reserves based on Loan Size, 1st time HB, Limited Tradelines, Second Home, Non-Perm Alien
If [#2] <= 750000 Then
    MinReserves = 3
Else
    MinReserves = 6
End If

'Investment Properties added to Minimum Reserves requirement of 6 -- MLD-10322 (PJA)
If [934] = "Y" Or [#2564] < 2 Or [1811] = "SecondHome" Or [1811] = "Investor" Or Not IsEmpty([CX.MUS.INCTYPE]) Or [CX.MUS.UNVERIF.HOUSING] = "Y" Then
    MinReserves = 6
    Eligibility = Eligibility & "Min Reserves increase to 6 months for First Time Home Buyers, Second Homes, Investment Properties, Bank Statements, Unverifiable Housing History, and Limited Tradelines." & vbCRLF
End If

'Reserves reduced to 3 months if primary res, LTV <= 10% below MaxLTV and DTI <= 43%
If [1811] = "PrimaryResidence" And [#742] <= 43 And MaxLTV - [#353] >= 10 Then
    MinReserves = 3
    Eligibility = Eligibility & "Min Reserves reduced to 3 months based on LTV below Max LTV by 10% or more and DTI <= 43%." & vbCRLF
End If

'Add 2 months for each financed property for 2nd home and investment (not Primary Res)
If [#ULDD.X139] > 1 And [1811] <> "PrimaryResidence" Then
    MinReserves = MinReserves + ([ULDD.X139]-1)*2
    Eligibility = Eligibility & "Minimum Reserves increased by 2 months for each additional financed property." & vbCRLF
End If

'Use of Rental Income without a lease requires an additional 3 months of reserves for all occupancy types -- MLD-10322 (PJA)
If [CX.MUS.UNLEASED] = "Y" And ([#1005] > 0 Or ([FM0128] = "Y" And [#FM0120] > 0)) Then
    MinReserves = MinReserves + 3
    Eligibility = Eligibility & "Reserve requirement increased by 3 months due to use of rental income without a lease." & vbCRLF
End If

[CX.MUS.MINRESERVES] = MinReserves

If [#1548] < MinReserves Then
    Ineligible = Ineligible & "Ineligible Credit: # Months Reserves below Min Reserve Months." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Max Cashout is $250k for Cash Out OR lower of 2% or $2k for no cashout refi
If Purpose = "Cash-Out Refinance" Then
    If [#353] <= 60 Then
        MaxCash = 500000
    Else
        MaxCash = 250000
    End If
Else If Purpose = "NoCash-Out Refinance" Then
    MaxCash = Min(.02*[#2],2000)
End If

[CX.MUS.MAXCASH] = MaxCash

If [#ULDD.RefinanceCashOutAmount] > MaxCash Then
    Ineligible = Ineligible & "Ineligible Credit: Cash Out and Consolidation Payoffs exceed Max Cash Out." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Require Mortgage lates to be entered when unverified housing expenses = N
If [CX.MUS.UNVERIF.HOUSING] <> "Y" And (IsEmpty([2558]) Or IsEmpty([2559]) Or IsEmpty([2560]) Or IsEmpty([2561])) Then
    Ineligible = Ineligible & "Ineligible Other: Please complete # of Mortgage/rental lates. If no lates, enter 0" & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

'Min Residual Income if $1500 plus $150 per dependent
If [1811] = "Investor" Then
    'No requirements for investment
Else
    MinResidual = 1500 + [#53]*150
    [CX.MUS.MINRESIDUAL] = MinResidual
    If [#1325] < MinResidual And [1811] <> "Investor" Then
        Ineligible = Ineligible & "Ineligible Credit: Residual Income below minimum required." & vbCRLF
        IneligibleCredit = IneligibleCredit + 1
    End If
End If

'Max Gift Funds = 100% minus LTV minus Required Borr Funds
MaxGift = 0
If Purpose = "Purchase" Then
    If [1811] = "Investor" Then
        MaxGift = 0
        'Second Home, Loan > 453100 and Unverified housing require 10% borrower funds
    Else If [1811] = "SecondHome" Or [#2] > 453100 Or [CX.MUS.UNVERIF.HOUSING] = "Y" Then
        MaxGift = 100 - [#353] - 10
        'If 5% below Max LTV or extra 3 month reserves excluding the gift funds then no borrower contribution required
    Else If [#1548] - [#CX.MUS.MINRESERVES] >= 3 Or [#PREQUAL.X209] - [#353] >= 5 Then
        MaxGift = 100 - [#353]
        'Otherwise 5% borrower funds required
    Else
        MaxGift =  100 - [#353] - 5
    End If
End If

[CX.MUS.MAXGIFT] = MaxGift

If [#CX.MUS.GIFTPERC] > MaxGift Then
    Ineligible = Ineligible & "Ineligible Credit: Gift Funds exceed maximum gift funds.  Borrower contribution must be increased." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Vesting ITIN Eligibility
If [CX.VESTING.LLC] = "X" And [1811] <> "Investor" Then
    Ineligible = Ineligible & "Ineligible: Vesting under LLC is available only for Non-Agency Investment Properties." & vbCRLF
End If

If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfCash" Or [URLARGG0218] = "GiftOfPropertyEquity") Then
    Eligibility = Eligibility & "Eligible: LTV Is reduced by 5% For ITIN borrowers With a gift Of equity.?See guidelines For additional requirements." & vbCRLF
End If

If [CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfCash" Or [URLARGG0218] = "GiftOfPropertyEquity") Then
    Eligibility = Eligibility & "Eligible: Borrowers With a gift Of equity are limited To Cash Out LTVs.?See guidelines For additional requirements." & vbCRLF
End If

'2nd Appraisal Eligibility
If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
    If [@LOG.MS.Date.FINAL CONDS IN] = DateTime.MinValue Then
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
        If (([#MORNET.X92] <= 0 Or [#MORNET.X92] > 2.5 Or [#353] > 80) And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0 And ([2358] = "" Or [2358] = "CCM") And ([2358] <> "Desk" And [2358] <> "Drive By" And [2358] <> "Full")) Then
            If ([2358] = "" Or [2358] = "CCM") And ([2358] <> "Desk" And [2358] <> "Drive By" And [2358] <> "Full") Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be ""Desk"" when CU Score is Blank or greater than 2.5 or LTV is greater than 80%" & vbCRLF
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
            If ([#CX.APPRAISERVAL2ND] <=0 And [#356] > [#2355]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] < [#2355] And [#356] > [#CX.APPRAISERVAL2ND]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] > [#2355] And [#356] > [#2355]) Then
                Eligibility = Eligibility & "Eligible: Appraised Value must be the lower of the 1st Appraised Value or the 2nd Appraised Value" & vbCRLF
            End If
        End If
        
        If ([#356] >= 2000000 Or [#CX.APPRAISERVAL2ND] >= 2000000) And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
            Eligibility = Eligibility & "Eligible: Carrington Capital Management (CCM) Review Date must be provided" & vbCRLF
        End If
    End If
End If

If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
    If [@LOG.MS.Date.FINAL CONDS IN] <> DateTime.MinValue Then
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
        If (([#MORNET.X92] <= 0 Or [#MORNET.X92] > 2.5 Or [#353] > 80) And [#2] <= 2000000 And [#CX.APPRAISERVAL2ND] <= 0 And ([2358] = "" Or [2358] = "CCM") And ([2358] <> "Desk" And [2358] <> "Drive By" And [2358] <> "Full")) Then
            If ([2358] = "" Or [2358] = "CCM") And ([2358] <> "Desk" And [2358] <> "Drive By" And [2358] <> "Full") Then
                Ineligible = Ineligible & "Ineligible Collateral: Review Type must be ""Desk"" when CU Score is Blank or greater than 2.5 or LTV is greater than 80%" & vbCRLF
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
            If ([#CX.APPRAISERVAL2ND] <=0 And [#356] > [#2355]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] < [#2355] And [#356] > [#CX.APPRAISERVAL2ND]) Or ([#CX.APPRAISERVAL2ND] > 0 And [#CX.APPRAISERVAL2ND] > [#2355] And [#356] > [#2355]) Then
                Ineligible = Ineligible & "Ineligible Collateral: Appraised Value must be the lower of the 1st Appraised Value or the 2nd Appraised Value" & vbCRLF
                IneligibleCollateral = IneligibleCollateral + 1
            End If
        End If
        If ([#356] >= 2000000 Or [#CX.APPRAISERVAL2ND] >= 2000000) And [@CX.CCMREVIEWDATE] = DateTime.MinValue Then
            Ineligible = Ineligible & "Ineligible Collateral: Carrington Capital Management (CCM) Review Date must be provided" & vbCRLF
            IneligibleCollateral = IneligibleCollateral + 1
        End If
        If [CX.UWEXCEPTCOLLATERALDECISIO] <> "Approved" Then
            If [@LOG.MS.Date.FINAL CONDS IN]= DateTime.MinValue And [#CX.APPRAISERVAL2ND] > 0 And [@CX.SECONDAPPCMPLT] = DateTime.MinValue  Then
                Eligibility = Eligibility & "Eligible: 2nd Appraisal Completed Date required" & vbCRLF
            End If
        End If
        
        If [@LOG.MS.Date.FINAL CONDS IN] <> DateTime.MinValue And [#CX.APPRAISERVAL2ND] > 0 And [@CX.SECONDAPPCMPLT] = DateTime.MinValue  Then
            Ineligible = Ineligible & "Ineligible Collateral: 2nd Appraisal Completed Date required" & vbCRLF
            IneligibleCollateral = IneligibleCollateral + 1
        End If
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

'Other Ineligibility Rules
'Investment/2nd home properties not eligible
'Second Homes Eligible updated 2/10/2021 TyRodriguez
'Investment Properties eligible - MLD-10322 (PJA)
'If [1811] = "Investor" Then
'    Ineligible = Ineligible & "Ineligible:  Investment Properties not eligible." & vbCRLF
'    IneligibleCollateral = IneligibleCollateral + 1
'End If

'Exclude Alternative Product test for auto-cascade loans
If [CX.ALT.PASS] <> "Y" And [VEND.X309] <> "Cascade" Then
    Ineligible = Ineligible & "Ineligible Other: Non-Prime product required to Pass the Alt Product Evaluation. Evaluation must have at least one reason for why the borrower does not qualify for a Conforming loan." & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

'Impound Waiver Ineligibility
If [2294] = "No Impounds" And [3135] = "does" Then
    Ineligible = Ineligible & "Ineligible Other: This is an HPML Loan therefore escrows cannot be waived and no Escrow Exception is allowed" & vbCRLF
    IneligibleOther = IneligibleOther + 1
Else If [2294] = "No Impounds" And State = "DC" And [#353] <= 80 Then
    Eligibility = Eligibility & "Eligible: Loan Qualifies For Near-Prime Escrow Waiver" & vbCRLF
Else If [2294] = "No Impounds" Then
    Ineligible = Ineligible & "Ineligible Other: Escrow waivers are not permitted on Non-Prime products except for loans in DC with an LTV of 80 or lower" & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

'Interest Only must have 620 FICO and Grade A
If [#1177] > 0 And (newqualscore < 620 Or [2343] <> "A") Then
    Ineligible = Ineligible & "Ineligible Credit: Interest Only product must have minimum 620 FICO and must be Grade A to qualify." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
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

'Set Eligibility Notation if Desk Review or 2nd appraisal is required and not yet input -- required if LTV > 80% or Loan Amt >= $1.5M (Investment property)
If ([#2] >= 1500000 Or [#353] > 80) And [#2361]=0 And [#CX.APPRAISERVAL2ND]=0 And [1811]="Investor" Then
    Eligibility = Eligibility & "Eligible: Desk Review required if LTV > 80% or Loan Amount >= $1.5M.  Input Desk Review value on Underwriting Summary when report is received.  Value must be within 10% of appraised value." & vbCRLF
End If

'MAUS High Risk
If [1811] = "Investor" And [CX.MAUS.HighRisk] = "Y" Then
    Eligibility = Eligibility & "Eligible: High Risk County: AVM Required. Obtain Desk Review for variances with appraised value up to 9.99%, field review for variances of 10%-19.99% or no hit, or Second Appraisal for variances of 20%+. Order Collateral Review on Underwriting Additional Authorization screen once all collateral docs are received." & vbCRLF
End If

'If Desk/Field Review Value is not within 10% of original value
If [#2361]> 0 And [#CX.AR.REVVARIANCE] < -10 And [1401].startswith("N") Then
    Ineligible = Ineligible & "Ineligible Collateral: Desk or Field Review input is more than 10% below the original appraised value. See Guidelines and UW Manager for direction." & vbCRLF
    IneligibleCollateral = IneligibleCollateral + 1
End If

If State = "MA" And [2626] <> "Correspondent" Then
    Ineligible = Ineligible & "Ineligible Collateral: Non-Prime product not allowed in MA." & vbCRLF
    IneligibleCollateral = IneligibleCollateral + 1
End If

'No Int Only in WV and TX
If [#1177] > 0 And (State = "WV" Or State = "TX" Or [1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Collateral: Interest Only product not allowed in TX and WV." & vbCRLF
    IneligibleCollateral = IneligibleCollateral + 1
End If

If [1811] = "SecondHome" And [#16] > 1 Then
    Ineligible = Ineligible & "Ineligible Collateral: Second homes limited to 1-unit properties." & vbCRLF
    IneligibleCollateral = IneligibleCollateral + 1
End If

'No Coop, Manuf, or Unwarrantable Condos
'Non-Warrantable Condos are Eligible with Management Review // MLD-10154 PJA
If [1553] = "Cooperative" Or [1041] = "Cooperative" Or [1553].contains("Manuf") Or [1041].contains("Manuf") Then
    Ineligible = Ineligible & "Ineligible Collateral: Property type not allowed." & vbCRLF
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Tennessee 2nd Lien
If [2626] <> "Banked - Retail" And State = "TN" And [420] = "SecondLien" Then
    Ineligible = Ineligible & "Ineligible Other: 2nd Lien Products not allowed in the state of TN" & vbCRLF
    IneligibleOther = IneligibleOther + 1
End If

'For First Time Investor ineligible
'First time investor with FICO < 620 ineligible without credit exception FICO -- MLD-10322 (PJA)
If [CX.MUS.1STINVEST] = "Y" And [1811] <> "Investor" Then
    Ineligible = Ineligible & "Ineligible Other: First time investor not eligible." & vbCRLF
    IneligibleOther = IneligibleOther + 1
Else If [1811] = "Investor" And [CX.MUS.1STINVEST] = "Y" And [#VASUMM.X23] < 620 And Not ([CX.UWEXCEPTCREDITDECISION] = "Approved" And ([CX.UWEXCEPTCREDIT1] = "FICO" Or [CX.UWEXCEPTCREDIT2] = "FICO")) Then
    Ineligible = Ineligible & "Ineligible: Minimum FICO of 620 required for First Time Investors." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Product Code mismatch to credit grade by matching last character of product with last character of credit grade
'UPDATED: PJA/MLD-7551 - New OB Product Code structure does not include Income Types or Credit Grades, therefore only checking for TX/TXCONVERT
If State = "TX" And [1811] <> "PrimaryResidence" And ([1401].contains("TX") Or [1401].contains("CONVERT") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") Then
    Eligibility = Eligibility & "WARNING: 2nd Home and Investment Properties do not qualify for Texas Home Equity or Texas Conversion product codes.  Update product code and refresh evaluation." & vbCRLF
End If

'Asset Conversion not eligible
'LOGIC REMOVED: Asset Conversion no longer ineligible for alt doc type - MLD-10321 (PJA)
'If [#CX.AD.INCOMEUSED] > 0 Then
'    Ineligible = Ineligible & "Ineligible Other: Asset Conversion Income not eligible." & vbCRLF
'    IneligibleOther = IneligibleOther + 1
'End If

'Unverifiable housing history must have min 10% borrower contribution
If [CX.MUS.UNVERIF.HOUSING] = "Y" And (100 - [#353] - [#CX.MUS.GIFTPERC] < 10) Then
    Ineligible = Ineligible & "Ineligible Credit: Unverifiable housing history requires minimum 10% borrower contribution. See guidelines." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Unverifiable housing history cannot use Alt Doc - JeMarcelo: added rule exclusion if Rent-Free
If [CX.MUS.UNVERIF.HOUSING] = "Y" And [CX.RENTFREE]<>"Y" And [CX.RENTFREE] <> "Yes-w/Spouse" And [CX.RENTFREE] <> "Yes-w/Other" And Not IsEmpty([CX.MUS.INCTYPE]) Then
    Ineligible = Ineligible & "Ineligible Credit: Unverifiable housing history not permitted for Alt Doc Types (1-year Alt Doc or Bank Statements). See guidelines." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Rent Free eligibility
If ([CX.RENTFREE] = "Y" Or [CX.RENTFREE] = "Yes-w/Spouse" Or [CX.RENTFREE] = "Yes-w/Other") Then
    If Not (([1811] = "PrimaryResidence" Or [1811] = "SecondHome") And [#1548]>=6 And IsEmpty([CX.MUS.INCTYPE])) Then
        Ineligible = Ineligible & "Ineligible Credit: Living Rent-Free is only eligible for Full Doc, Primary & Second Homes with a minimum of 6 months reserves." & vbCRLF
        IneligibleCredit = IneligibleCredit + 1
    End If
End If

'Bank Statements require self-employment from at least one borrower
If [CX.MUS.INCTYPE].contains("Month") And Not([FE0115] = "Y" Or [FE0115#2] = "Y" Or [FE0215] = "Y" Or [FE0215#2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Credit: Bank Statement documentation requires at least one borrower to be self-employed.  Please correct employment on loan application or change doc. type." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'No Score Alternative guidelines
Dim highWageEarner = [CX.HIGHEST.WAGE.EARNER]

If highWageEarner <> "" Then
    Dim whichPair = GetChar(highWageEarner,5)
    Dim whichBorr = GetChar(highWageEarner,7)
    Dim score1 As Integer
    Dim score2 As Integer
    Dim score3 As Integer
    
    If whichBorr = "B" Then
        score1 = Fields("#67#" & whichPair.ToString)
        score2 = Fields("#1414#" & whichPair.ToString)
        score3 = Fields("#1450#" & whichPair.ToString)
    Else If whichBorr = "C" Then
        score1 = Fields("#60#" & whichPair.ToString)
        score2 = Fields("#1415#" & whichPair.ToString)
        score3 = Fields("#1452#" & whichPair.ToString)
    End If
    
    If Max(score1,score2,score3) = Sum(score1,score2,score3) Or (([4000]<>"" And [#CX.PAIR1.BORROWER.FICO]=0) Or ([4004]<>"" And [#CX.PAIR1.COBORROWER.FICO]=0) Or _
        ([4000#2]<>"" And [#CX.PAIR2.BORROWER.FICO]=0) Or ([4004#2]<>"" And [#CX.PAIR2.COBORROWER.FICO]=0) Or _
        ([4000#3]<>"" And [#CX.PAIR3.BORROWER.FICO]=0) Or ([4004#3]<>"" And [#CX.PAIR3.COBORROWER.FICO]=0) Or _
        ([4000#4]<>"" And [#CX.PAIR4.BORROWER.FICO]=0) Or ([4004#4]<>"" And [#CX.PAIR4.COBORROWER.FICO]=0) Or _
        ([4000#5]<>"" And [#CX.PAIR5.BORROWER.FICO]=0) Or ([4004#5]<>"" And [#CX.PAIR5.COBORROWER.FICO]=0) Or _
        ([4000#6]<>"" And [#CX.PAIR6.BORROWER.FICO]=0) Or ([4004#6]<>"" And [#CX.PAIR6.COBORROWER.FICO]=0)) Then
        Message = Message & "Message: No Score Alternative guidelines must be met: 24-month housing rating required, Full Doc income only, and no 0x60 or greater lates, new collections, or new charge-offs in the past 24 months" & vbCRLF
        
        If Sum([#2559],[#2560],[#2561]) > 0 Then
            Ineligible = Ineligible & "Ineligible Credit: Mortgage lates do not comply with No Score Alternative requirements of 0x60x12." & vbCRLF
            IneligibleCredit = IneligibleCredit + 1
        End If
        
        If [CX.MUS.UNVERIF.HOUSING]="Y" Or [CX.RENTFREE]="Yes-w/Other" Then
            Ineligible = Ineligible & "Ineligible Credit: No Score Alternative does not permit Unverified Housing or Rent Free." & vbCRLF
            IneligibleCredit = IneligibleCredit + 1
        End If
        
        If [CX.MUS.INCTYPE]<>"" Then
            Ineligible = Ineligible & "Ineligible Credit: Alt Doc income types are not permitted under the No Score Alternative guidelines." & vbCRLF
            IneligibleCredit = IneligibleCredit + 1
        End If
        
        If Val([#1484]) > 0 And Val([#1484]) < 550 Then
            Ineligible = Ineligible & "Ineligible Credit: No Score Alternative does not permit only one fico < 550." & vbCRLF
            IneligibleCredit = IneligibleCredit + 1
        End If
        
        If ([4004]<>"" And Val([#1502])>0 And Val([#1502])<500) Or _
            ([4000#2]<>"" And Val([#1484#2])>0 And Val([#1484#2])<500) Or ([4004#2]<>"" And Val([#1502#2])>0 And Val([#1502#2])<500) Or _
            ([4000#3]<>"" And Val([#1484#3])>0 And Val([#1484#3])<500) Or ([4004#3]<>"" And Val([#1502#3])>0 And Val([#1502#3])<500) Or _
            ([4000#4]<>"" And Val([#1484#4])>0 And Val([#1484#4])<500) Or ([4004#4]<>"" And Val([#1502#4])>0 And Val([#1502#4])<500) Or _
            ([4000#5]<>"" And Val([#1484#5])>0 And Val([#1484#5])<500) Or ([4004#5]<>"" And Val([#1502#5])>0 And Val([#1502#5])<500) Or _
            ([4000#6]<>"" And Val([#1484#6])>0 And Val([#1484#6])<500) Or ([4004#6]<>"" And Val([#1502#6])>0 And Val([#1502#6])<500) Then
            Ineligible = Ineligible & "Ineligible Credit: No Score Alternative does not permit fico < 500." & vbCRLF
            IneligibleCredit = IneligibleCredit + 1
        End If
        
        If MaxLTV > 65 Then
            [PREQUAL.X209] = 65
        End If
        
        [CX.CREDITSCORENOTUSED] = "Y"
    End If
End If

'No Score Alternative ineligible for investment properties withour a Credit Exception for FICO -- MLD-10321 (PJA)
If [1811] = "Investor" And [CX.CREDITSCORENOTUSED] = "Y" And Not ([CX.UWEXCEPTCREDITDECISION] = "Approved" And ([CX.UWEXCEPTCREDIT1] = "FICO" Or [CX.UWEXCEPTCREDIT2] = "FICO")) Then
    Ineligible = Ineligible & "Ineligible: No Score Option is not permitted with Investment Properties." & vbCRLF
    IneligibleCredit = IneligibleCredit + 1
End If

'Messages/Conditions
If IsEmpty([CX.ALT.CERTDATE]) Then
    Message = Message & "Message: Underwriter must certify that the Alt. Product Evaluation has been completed with at least one reason why the loan did not qualify for a Conforming product" & vbCRLF
End If
If IsEmpty([Document.DateReceived.CMS - Tangible Net Benefit Form]) And Purpose <> "Purchase" And [14] <> "OH" Then
    Message = Message & "Condition: Refinance must have CMS - Tangible Net Benefit form completed and in the eFolder prior to Approval." & vbCRLF
End If
If IsEmpty([CX.NTB.CERTDATE]) And Purpose <> "Purchase" Then
    Message = Message & "Condition: Underwriter must certify Net Tangible Benefit before Clear to Close.  Go to Net Tangible Benefit form and complete Underwriter Cert." & vbCRLF
End If
If [934] = "Y" Then
    Message = Message & "Condition: First time homebuyer requires verification of 12 month's rent and reserves from borrower's own funds." & vbCRLF
End If
If [#2564] < 10 Then
    Message = Message & "Message: Review tradelines to confirm they meet Tradeline requirements per guidelines.  3 reporting for 12+ months with activity in last 12 months; or 2 reporting for 24+ months with activity in last 12 months; 0x60 last 12 months.  Exclude credit lines without obligation to pay." & vbCRLF
End If
If State = "NY" And [3331] <> "Jumbo" And [1811] = "Investor" Then
    Message = Message & "Condition: NY conforming balance investment loan requires Business Purpose Affidavit signed with closing docs" & vbCRLF
End If

'Unverifiable housing history requires VOR/VOM for all months available
If [CX.MUS.UNVERIF.HOUSING] = "Y" Then
    Message = Message & "Message: Unverifiable housing history requires VOR/VOM to be obtained for all months available reflecting paid as agreed." & vbCRLF
End If

'Set M-AUS Result -- and exception override if authorized based on exception categories
'If exception needs re-approval, add to exception messages
If Not IsEmpty([CX.UWX.CHANGES]) Then
    Exception = Exception & "IMPORTANT: " & [CX.UWX.CHANGES] & vbCRLF
End If

'Message if "no primary housing expense" = Y and "unverifiable housing history" = N
If [FR0115] = "NoPrimaryHousingExpense" And [CX.MUS.UNVERIF.HOUSING] <> "Y" Or [FR0215] = "NoPrimaryHousingExpense" And [CX.MUS.UNVERIF.HOUSING] <> "Y" Then
    Message = Message & "Message: Borrower(s) have indicated No Primary Housing Expense, please confirm that the loan has some verifiable housing history or check the Unverifiable Housing History indicator." & vbCRLF
End If

'Require Bank Statements for low-FICO P&L Borrowers - MLD-10321 (PJA)
If [#VASUMM.X23] < 600 And ([CX.MUS.INCTYPE] = "1-Year Profit and Loss" Or [CX.MUS.INCTYPE] = "2-Years Profit and Loss") Then
    Message = Message & "Condition: Profit & Loss borrowers with FICO < 600 must provide at least 2 months bank statements to support 80% of the P&L average monthly revenue." & vbCRLF
End If

'Require Adverse Credit Explanation for certain borrowers - MLD-10321 (PJA)
If ([#CX.MUS.BKMONTHS] > 0 And [#CX.MUS.BKMONTHS] < 12) Or ([#VASUMM.X23] < 600 And Not IsEmpty([CX.MUS.INCTYPE])) Then
    Message = Message & "Condition: Borrower(s) must provide a signed written letter of explanation for any non-medical adverse credit within 24 months of closing." & vbCRLF
End If

'Require Cash-out Refinance borrower explanations - MLD-10321 (PJA)
If purpose = "Cash-Out Refinance" Then
    If ([#CX.MUS.BKMONTHS] > 0 And [#CX.MUS.BKMONTHS] < 12) Or ([#VASUMM.X23] < 600 And Not IsEmpty([CX.MUS.INCTYPE])) Then
        Message = Message & "Condition: Borrower(s) must explain purpose of cash out." & vbCRLF
    End If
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
    [CX.MUS.CASCADE.1] = "Manual Ineligible"
Else
    [CX.MUS.CASCADE.1] = "Manual Eligible"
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
