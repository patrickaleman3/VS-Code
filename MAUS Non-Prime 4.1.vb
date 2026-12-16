'Non-Prime M-AUS logic for version 4.1 (all occupancy types)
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
[CX.MUS.VERSION] = "4.1"
[CX.MATRIX.VERSION] = "9.6"
[CX.GUIDELINE.VERSION] = "8.8"

'Clear MAUS Status and set to Manual UW
[CX.MUS.ELIGIBILITY] = ""
[1543] = "Manual Underwriting"

'Calculate Residual Income
Fields.Lock("1325")
[1325] = [#1389] - [#1742]

'Asset Coversion Ineligibility Message
'If [CX.MUS.INCTYPE] = "Asset Conversion" And [#CX.AD.INCOMEUSED] = 0 Then
'    Ineligible = Ineligible & "Ineligible Credit: Asset Conversion documentation type, but no Asset Conversion has been input.  Please update loan application or change documentation type." & vbcrLF
'    IneligibleCredit = IneligibleCredit + 1
'End If

If [#CX.AD.INCOMEUSED] > 0 And [CX.MUS.INCTYPE] = "" Then
   Ineligible = Ineligible & "Asset Conversion Income is not allowed on Standard Documentation, please clear Asset Conversion income from the Verification of Other Income screen or change the Doc Type to one that allows Asset Conversion." & vbcrLF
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
    Eligibility = Eligibility & "Eligible: Discharged BK 13 eligible if discharged prior to closing." & CHR(13)
Else If [2568] = "13" And isempty([2570]) Then
    CreditGradeBK = 1
    Eligibility = Eligibility & "Eligible: Active BK 13 eligible if 12-month repayment period elapsed, plan payments made on time for last 12 months, and court has given written permission to enter into loan transaction." & CHR(13)
Else If [2568] = "13" And [#CX.MUS.BKMONTHS] >= 12 Then
    CreditGradeBK = 1
Else If Not isempty([2568]) And [2568] <> "None" And isempty([2569]) Then
    CreditGradeBK = 9
    Ineligible = Ineligible & "Ineligible Credit: Bankruptcy 7 or 11 indicated with no Finalized date." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If [#CX.MUS.BKMONTHS] >= 24 Or isempty([2569]) Then
    CreditGradeBK = 1
Else If [#CX.MUS.BKMONTHS] >= 12 Then
    CreditGradeBK = 4
Else
    CreditGradeBK = 5
End If

'Calc FC Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
If [2339]="Y" And isempty([2571]) Then
    CreditGradeFC = 9
    Ineligible = Ineligible & "Ineligible Credit: Foreclosure indicated with no Satisfied date." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If [#CX.MUS.FCMONTHS] >= 24 Or isempty([2571]) Then
    CreditGradeFC = 1
Else If [#CX.MUS.FCMONTHS] >= 12 Then
    CreditGradeFC = 4
Else
    CreditGradeFC = 5
    Eligibility = Eligibility & "Eligible: Recent Foreclosure requires 0x30 since housing event." & CHR(13)
End If

'Calc SS/Mod Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
If [#CX.MUS.SSMONTHS] >= 24 Or isempty([CX.UW.SHORTSALE]) Then
    CreditGradeSS = 1
Else If [#CX.MUS.SSMONTHS] >= 12 Then
    CreditGradeSS = 4
Else
    CreditGradeSS = 5
    Eligibility = Eligibility & "Eligible: Recent Shortsale/Mod. requires 0x30 since housing event." & CHR(13)
End If

'Calc DIL Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
If [#CX.MUS.DILMONTHS] >= 24 Or isempty([CX.UW.DEEDINLIEU]) Then
    CreditGradeDIL = 1
Else If [#CX.MUS.DILMONTHS] >= 12 Then
    CreditGradeDIL = 4
Else
    CreditGradeDIL = 5
    Eligibility = Eligibility & "Eligible: Recent Deed In Lieu requires 0x30 since housing event." & CHR(13)
End If

'Calc Lates Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
If ([#CX.MUS.LATESSINCEEVENT] > 0 Or isempty([CX.MUS.LATESSINCEEVENT])) And (CreditGradeBK = 5 Or CreditGradeFC = 5 Or CreditGradeSS = 5 Or CreditGradeDIL = 5) Then
    'Recent Housing Event can't have any lates
    CreditGradeLates = 9
    Ineligible = Ineligible & "Ineligible Credit: With Recent House Event (Credit Grade C), number of lates since BK/FC field must be completed and must be zero lates since event." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If Not isempty([CX.MUS.LATESSINCEEVENT]) And [#CX.MUS.LATESSINCEEVENT]=0 And (CreditGradeBK = 5 Or CreditGradeFC = 5 Or CreditGradeSS = 5 Or CreditGradeDIL = 5) Then
    'Recent Housing Event with no lates is OK
    CreditGradeLates = 5
Else If [#2561] > 0 And Not (CreditGradeBK = 5 Or CreditGradeFC = 5 Or CreditGradeSS = 5 Or CreditGradeDIL = 5) Then
    CreditGradeLates = 9
    Ineligible = Ineligible & "Ineligible Credit: Mortgage lates exceed program requirements." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If [#2559]+[#2560]+[#2561] > 0 Then
    CreditGradeLates = 4
Else
    CreditGradeLates = 1
End If

Dim newqualscore As Integer = [#vasumm.x23]
'Tradelines -- Min 2 required unless PrimRes/SecondHome, 10% borr contribution, and 6 mos reserves
If [#2564] < 2 And ([1811] = "Investor" Or (100 - [#353] - [#CX.MUS.GIFTPERC] < 10) Or [#1548] < 6 Or Not Isempty([CX.MUS.INCTYPE])) Then
    Ineligible = Ineligible & "Ineligible Credit: Minimum of 2 qualifying tradelines required and loan does not qualify for Limited Tradelines exemption.  See guidelines for details." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If [#2564] < 2 Then
    Eligibility = Eligibility & "Eligible: Loan qualifies under Limited Tradelines requirements, but additional restrictions may apply.  See guidelines for details." & CHR(13)
    If [#vasumm.x23] <= 580 Then
        newqualscore = [#vasumm.x23]
    Else
        newqualscore = 580
    End If
Else If [#2564] = 2 Then
    Eligibility = Eligibility & "Eligible: Loan has only 2 tradelines -- they must be reporting for 24+ months with 0x60 payments in last 12 months for both tradelines.  See guidelines for details." & CHR(13)
End If

'Calc FICO Credit Grade (1=A, 4=B, 5=C, 9=FAIL)
'MLD-8489 PJA - Alt Doc now 600 FICO (Previously 620)
CreditGradeFICO = 1
If newqualscore < 550 Then
    CreditGradeFICO = 9
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 550." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If newqualscore < 620 And ([1811]="SecondHome" Or [934] = "Y") Then
    CreditGradeFICO = 9
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 620 for Second Home or 1st Time Homebuyer." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If newqualscore < 600 And Not isempty([CX.MUS.INCTYPE]) Then
    CreditGradeFICO = 9
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 600 for Alt. Doc programs." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'1/16/2025 MLD-8855: Borrowers must have at least one FICO above 550
If ([CX.UWEXCEPTCREDIT1] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Or ([CX.UWEXCEPTCREDIT2] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Then
    If (Not isempty([4004#1]) And Max([#60#1], [#1452#1], [#1415#1]) < 500) Or (Not isempty([4000#2]) And Max([#67#2], [#1450#2], [#1414#2]) < 500) Or (Not isempty([4004#2]) And Max([#60#2], [#1452#2], [#1415#2]) < 500) Or (Not isempty([4000#3]) And Max([#67#3], [#1450#3], [#1414#3]) < 500) Or (Not isempty([4004#3]) And Max([#60#3], [#1452#3], [#1415#3]) < 500) Or (Not isempty([4000#4]) And Max([#67#4], [#1450#4], [#1414#4]) < 500) Or (Not isempty([4004#4]) And Max([#60#4], [#1452#4], [#1415#4]) < 500) Or (Not isempty([4000#5]) And Max([#67#5], [#1450#5], [#1414#5]) < 500) Or (Not isempty([4004#5]) And Max([#60#5], [#1452#5], [#1415#5]) < 500) Or (Not isempty([4000#6]) And Max([#67#6], [#1450#6], [#1414#6]) < 500) Or (Not isempty([4004#6]) And Max([#60#6], [#1452#6], [#1415#6]) < 500) Then
        Ineligible = Ineligible & "Ineligible Credit: All Co-Borrowers must meet the minimum FICO Requirements (CFA 500, CFA+ 620, CPA 660)" & CHR(13)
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

'Third Party Written VOE Condition
If [CX.MUS.INCTYPE] = "Third-Party Written VOE" Then
    Message = Message & "Condition: CMS may issue an initial decision using a hand-written or TPO-provided Written VOE, but must obtain an automated or third-party Written VOE directly from the service provider for the final income calculation." & vbcRLF
End If 

'ITIN Eligibility Updates
If [CX.ITININDICATOR] = "Y" And [19] = "Cash-Out Refinance" Then
    Ineligible = Ineligible & "Ineligible Other: Cash-Out Refinances are not permissible on ITIN Loans" & vbcRLF
    IneligibleOther = IneligibleOther + 1
End If

If [CX.ITININDICATOR] = "Y" And [19] <> "Cash-Out Refinance" And [#VASUMM.X23] < 590 Then
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 590." & vbcRLF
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

'ITIN Max LTV Updates *Excluding Gift of Equity
If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] <> "GiftOfPropertyEquity" Or [URLARGG0218] <> "GiftOfPropertyEquity") And Purpose <> "Cash-Out Refinance" Then   
    If [#2] <= 750000 And [CX.2343] = "A" Then
        If [#vasumm.x23] >= 680 Then
            MaxLTV = 70
        Else If [#vasumm.x23] >= 660 Then
            MaxLTV = 65
        Else If [#vasumm.x23] >= 620 Then
            MaxLTV = 60
        Else If [#vasumm.x23] >= 590 Then
            MaxLTV = 55
        End If
    Else If [#2] <= 750000 And [CX.2343] = "B" Then
        If [#vasumm.x23] >= 680 Then
            MaxLTV = 65
        Else If [#vasumm.x23] >= 620 Then
            MaxLTV = 60
        Else If [#vasumm.x23] >= 590 Then
            MaxLTV = 55
        End If
    Else If [#2] <= 750000 And [CX.2343] = "C" Then
        If [#vasumm.x23] >= 590 Then
            MaxLTV = 50
        End If
    Else If [#2] > 750000 And [#2] <= 1500000 And [CX.2343] = "A" Then
        If [#vasumm.x23] >= 680 Then
            MaxLTV = 65
        Else If [#vasumm.x23] >= 660 Then
            MaxLTV = 60
        Else If [#vasumm.x23] >= 620 Then
            MaxLTV = 55
        Else If [#vasumm.x23] >= 590 Then
            MaxLTV = 50
        End If
    Else If [#2] > 750000 And [#2] <= 1500000 And [CX.2343] = "B" Then
        If [#vasumm.x23] >= 680 Then
            MaxLTV = 60
        Else If [#vasumm.x23] >= 660 Then
            MaxLTV = 55
        Else If [#vasumm.x23] >= 620 Then
            MaxLTV = 50
        Else If [#vasumm.x23] >= 590 Then
            MaxLTV = 45
        End If
    End If
End If

'ITIN Max LTV with Gift of Equity 
If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") And Purpose <> "Cash-Out Refinance" Then
    If [#2] <= 750000 And [CX.2343] = "A" Then
        If [#vasumm.x23] >= 680 Then
            MaxLTV = 65
        Else If [#vasumm.x23] >= 660 Then
            MaxLTV = 60
        Else If [#vasumm.x23] >= 620 Then
            MaxLTV = 55
        Else If [#vasumm.x23] >= 590 Then
            MaxLTV = 50
        End If
    Else If [#2] <= 750000 And [CX.2343] = "B" Then
        If [#vasumm.x23] >= 680 Then
            MaxLTV = 60
        Else If [#vasumm.x23] >= 620 Then
            MaxLTV = 55
        Else If [#vasumm.x23] >= 590 Then
            MaxLTV = 50
        End If
    Else If [#2] <= 750000 And [CX.2343] = "C" Then
        If [#vasumm.x23] >= 590 Then
            MaxLTV = 45
        End If
    Else If [#2] > 750000 And [#2] <= 1500000 And [CX.2343] = "A" Then
        If [#vasumm.x23] >= 680 Then
            MaxLTV = 60
        Else If [#vasumm.x23] >= 660 Then
            MaxLTV = 55
        Else If [#vasumm.x23] >= 620 Then
            MaxLTV = 50
        Else If [#vasumm.x23] >= 590 Then
            MaxLTV = 45
        End If
    Else If [#2] > 750000 And [#2] <= 1500000 And [CX.2343] = "B" Then
        If [#vasumm.x23] >= 680 Then
            MaxLTV = 55
        Else If [#vasumm.x23] >= 660 Then
            MaxLTV = 50
        Else If [#vasumm.x23] >= 620 Then
            MaxLTV = 45
        Else If [#vasumm.x23] >= 590 Then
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
    Eligibility = Eligibility & "Max LTV capped at 75% for 2-4 Units." & CHR(13)
End If
'Max 70% for 2nd Home
If MaxLTV > 70 And [1811] = "SecondHome"
    MaxLTV = 70
    Eligibility = Eligibility & "Max LTV capped at 70% for Second Home." & CHR(13)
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

'MLD-8489 PJA - Max LTV 65% for Alt Docs, Purch/Rate & term / Max LTV 60% for Alt Docs, Cash Out where FICO > 600
If Not isempty([CX.MUS.INCTYPE]) And [#VASUMM.X23] >= 600 And [#VASUMM.X23] < 620 Then
    If MaxLTV > 65 And Purpose <> "Cash-Out Refinance" Then
        MaxLTV = 65
    Else If MaxLTV > 60 And Purpose = "Cash-Out Refinance" Then
        MaxLTV = 60
    End If
End If

'----------Start Max LTV/CLTV adjustments-----------
'For Refi Cashout Listed in last 6 months, reduce Max LTV by 10%
If [CX.MUS.LISTED1] = "Y" And Purpose = "Cash-Out Refinance" And [2964] <> "2 Years" Then
    MaxLTV = MaxLTV - 10
    Eligibility = Eligibility & "Max LTV reduced by 10% due to Cashout Refi listed in last 6 months." & CHR(13)
End If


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

'Max Total Ratio based on FICO and Grade
If newqualscore >= 620 Then
    MaxTRatio = Pick(CreditGrade, 0, 50, 0, 0, 50, 43, 0, 0, 0, 0)
Else
    MaxTRatio = 43
End If
[1791] = MaxTRatio
[1790] = MaxTRatio
If [#742] > MaxTRatio Then
    Ineligible = Ineligible & "Ineligible DTI: Total Debt Ratio exceeds max." & CHR(13)
    IneligibleDTI = IneligibleDTI + 1
End If

'Min Reserves based on Loan Size, 1st time HB, Limited Tradelines, Second Home, Non-Perm Alien
If [#2] <= 750000 Then
    MinReserves = 3
Else
    MinReserves = 6
End If
If [934] = "Y" Or [#2564] < 2 Or [1811] = "SecondHome" Or Not isempty([CX.MUS.INCTYPE]) Or [CX.MUS.UNVERIF.HOUSING] = "Y" Then
    MinReserves = 6
    Eligibility = Eligibility & "Min Reserves increase to 6 months for First Time Home Buyers, Second Homes, Bank Statements, Unverifiable Housing History, and Limited Tradelines." & CHR(13)
End If

'Reserves reduced to 3 months if primary res, LTV <= 10% below MaxLTV and DTI <= 43%
If [1811] = "PrimaryResidence" And [#742] <= 43 And MaxLTV - [#353] >= 10 Then
    MinReserves = 3
    Eligibility = Eligibility & "Min Reserves reduced to 3 months based on LTV below Max LTV by 10% or more and DTI <= 43%." & CHR(13)
End If

'Add 2 months for each financed property for 2nd home and investment (not Primary Res)
If [#ULDD.X139] > 1 And [1811] <> "PrimaryResidence" Then
    MinReserves = MinReserves + ([ULDD.X139]-1)*2
    Eligibility = Eligibility & "Minimum Reserves increased by 2 months for each additional financed property." & CHR(13)
End If
[CX.MUS.MINRESERVES] = MinReserves
If [#1548] < MinReserves Then
    Ineligible = Ineligible & "Ineligible Credit: # Months Reserves below Min Reserve Months." & CHR(13)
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
    Ineligible = Ineligible & "Ineligible Credit: Cash Out and Consolidation Payoffs exceed Max Cash Out." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Require Mortgage lates to be entered when unverified housing expenses = N
If [CX.MUS.UNVERIF.HOUSING] <> "Y" And (isempty([2558]) Or isempty([2559]) Or isempty([2560]) Or isempty([2561]))
    Ineligible = Ineligible & "Ineligible Other: Please complete # of Mortgage/rental lates. If no lates, enter 0" & CHR(13)
    IneligibleOther = IneligibleOther + 1
End If

'Min Residual Income if $1500 plus $150 per dependent
If [1811] = "Investor" Then
    'No requirements for investment
Else
    MinResidual = 1500 + [#53]*150
    [CX.MUS.MINRESIDUAL] = MinResidual
    If [#1325] < MinResidual And [1811] <> "Investor" Then
        Ineligible = Ineligible & "Ineligible Credit: Residual Income below minimum required." & CHR(13)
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
    Ineligible = Ineligible & "Ineligible Credit: Gift Funds exceed maximum gift funds.  Borrower contribution must be increased." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Vesting ITIN Eligibility 
If [CX.VESTING.LLC] = "X" And [1811] <> "Investor" Then 
Ineligible = Ineligible & "Ineligible: Vesting under LLC is available only for Non-Agency Investment Properties." & vbcRLF
End If

'If [CX.VESTING.LLC] = "X" And Any Account Type from the VOL screen Is Not “Mortgage”, “HELOC”, “Taxes”, “Tax Lien” Or “Collections Judgments And Liens” And To be Paid Off Is “Y” Then  
'Ineligible = Ineligible & "Ineligible: Only property-related liens may be paid off when vesting under LLC, verify payoff Account Types on VOL." & vbcRLF
'End If

If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfCash" Or [URLARGG0218] = "GiftOfPropertyEquity") Then 
Eligibility = Eligibility & "Eligible: LTV Is reduced by 5% For ITIN borrowers With a gift Of equity.?See guidelines For additional requirements." & vbcRLF
End If

If [CX.ITININDICATOR] <> “Y” And ([URLARGG0118] = "GiftOfCash" Or [URLARGG0218] = "GiftOfPropertyEquity") Then 
Eligibility = Eligibility & "Eligible: Borrowers With a gift Of equity are limited To Cash Out LTVs.?See guidelines For additional requirements." & vbcRLF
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

'Rural Area Max LTV MLD-9739 ML
If [3314] = "Y" Then
    If MaxLTV > 75 And [19] = "Purchase" Or [19] = "NoCash-Out Refinance" Then
        MaxLTV = 75
    Else If MaxLTV > 75 And [19] = "Cash-Out Refinance" Then
        MaxLTV = 70
    End If
End If


'Other Ineligibility Rules
'Investment/2nd home properties not eligible
'Second Homes Eligible updated 2/10/2021 TyRodriguez
If [1811] = "Investor" Then
    Ineligible = Ineligible & "Ineligible:  Investment Properties not eligible." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Exclude Alternative Product test for auto-cascade loans
If [CX.ALT.PASS] <> "Y" And [VEND.X309] <> "Cascade" Then
    Ineligible = Ineligible & "Ineligible Other: Non-Prime product required to Pass the Alt Product Evaluation. Evaluation must have at least one reason for why the borrower does not qualify for a Conforming loan." & CHR(13)
    IneligibleOther = IneligibleOther + 1
End If

'Impound Waiver Ineligibility
'If [2294] <> "Taxes and Insurance" Then
'    Ineligible = Ineligible & "Ineligible Other: Escrow waivers are not permitted on Non-Prime products" & CHR(13)
'    IneligibleOther = IneligibleOther + 1
'End If

'Impound Waiver Ineligibility
If [2294] = "No Impounds" And [3135] = "does" Then
    Ineligible = Ineligible & "Ineligible Other: This is an HPML Loan therefore escrows cannot be waived and no Escrow Exception is allowed" & CHR(13)
    IneligibleOther = IneligibleOther + 1
Else If [2294] = "No Impounds" And State = "DC" And [#353] <= 80 Then
    Eligibility = Eligibility & "Eligible: Loan Qualifies For Near-Prime Escrow Waiver" & CHR(13)    
Else If [2294] = "No Impounds" Then
    Ineligible = Ineligible & "Ineligible Other: Escrow waivers are not permitted on Non-Prime products except for loans in DC with an LTV of 80 or lower" & CHR(13)
    IneligibleOther = IneligibleOther + 1
End If

'Interest Only must have 620 FICO and Grade A
If [#1177] > 0 And (newqualscore < 620 Or [2343] <> "A") Then
    Ineligible = Ineligible & "Ineligible Credit: Interest Only product must have minimum 620 FICO and must be Grade A to qualify." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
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


If State = "MA" And [2626] <> "Correspondent" Then
    Ineligible = Ineligible & "Ineligible Collateral: Non-Prime product not allowed in MA." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If

'No Int Only in WV and TX
If [#1177] > 0 And (State = "WV" Or State = "TX" Or [1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y")
    Ineligible = Ineligible & "Ineligible Collateral: Interest Only product not allowed in TX and WV." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If
If [1811] = "SecondHome" And [#16] > 1 Then
    Ineligible = Ineligible & "Ineligible Collateral: Second homes limited to 1-unit properties." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If

'No Coop, Manuf, or Unwarrantable Condos
If [1553] = "Cooperative" Or [1041] = "Cooperative" Or [1553].contains("Manuf") Or [1041].contains("Manuf") Or [3316] = "Y"  Then
    Ineligible = Ineligible & "Ineligible Collateral: Property type not allowed." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If

'Tennessee 2nd Lien
If [2626] <> "Banked - Retail" And State = "TN" And [420] = "SecondLien" Then
    Ineligible = Ineligible & "Ineligible Other: 2nd Lien Products not allowed in the state of TN" & vbcrLF
    IneligibleOther = IneligibleOther + 1
End If

'Old Rural Property Determination Code - retired 3/27/24 by MLD-8000
'If [3314] = "Y" Or [#CX.MUS.RURALTIER] = 3 Then
'    Ineligible = Ineligible & "Ineligible Collateral: Rural and Tier 3 Rural properties not eligible." & CHR(13)
'    IneligibleCollateral = IneligibleCollateral + 1
'End If

'For First Time Investor ineligible
If [CX.MUS.1STINVEST] = "Y" Then
    Ineligible = Ineligible & "Ineligible Other: First time investor not eligible." & CHR(13)
    IneligibleOther = IneligibleOther + 1
End If

'Product Code mismatch to credit grade by matching last character of product with last character of credit grade
'UPDATED: PJA/MLD-7551 - New OB Product Code structure does not include Income Types or Credit Grades, therefore only checking for TX/TXCONVERT
'If Right([1401],1) <> Right([2343],1) And [2343] <> "FAIL" Then
'    Eligibility = Eligibility & "WARNING: Product code doesn't match credit grade.  Update product code and refresh evaluation." & CHR(13)
'Else If [CX.MUS.INCTYPE].contains("24") And Not [1401].contains("BANK24") Then
'    Eligibility = Eligibility & "WARNING: Self-employed use of 24 month bank statements selected and product code doesn't match relevant 24 Bank Statement product code.  Update product code and refresh evaluation." & CHR(13)
'Else If [CX.MUS.INCTYPE].contains("12") And Not [1401].contains("BANK12") Then
'    Eligibility = Eligibility & "WARNING: Self-employed use of 12 month bank statements selected and product code doesn't match relevant 12 Bank Statement product code.  Update product code and refresh evaluation." & CHR(13)
'Else If [CX.MUS.INCTYPE].contains("Alt") And Not [1401].contains("ALT") Then
'    Eligibility = Eligibility & "WARNING: Use of 1-year Alternative Documents and product code doesn't match relevant 1-Year Alternative product code.  Update product code and refresh evaluation." & CHR(13)
'Else If isempty([CX.MUS.INCTYPE]) And ([1401].contains("BANK") Or [1401].contains("ALT")) Then
'    Eligibility = Eligibility & "WARNING: Standard Full Doc selected and product code indicates Bank Statement product code.  Update product code and refresh evaluation." & CHR(13)
If State = "TX" And [1811] <> "PrimaryResidence" And ([1401].contains("TX") Or [1401].contains("CONVERT") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") Then
    Eligibility = Eligibility & "WARNING: 2nd Home and Investment Properties do not qualify for Texas Home Equity or Texas Conversion product codes.  Update product code and refresh evaluation." & CHR(13)
End If

'Seller Concessions exceed 6% for primary/2nd home or 2% for investment -- use lower of appraised value or purchase price
'PJA // Deprecated Seller Concessions Alerts per MLD-8646
' If Purpose = "Purchase" And [#136] < [#356] And [#356] > 0 Then
'     Value = [#136]
' Else If Purpose = "Purchase" And [#356] < [#136] And [#356] > 0 Then
'     Value = [#356]
' End If
' If Value > 0 And Purpose = "Purchase" Then
'     If [1811] <> "Investor" And [#CX.CREDITS.SELLER.TOTAL]/Value*100 > 6 Then
'         Ineligible = Ineligible & "Ineligible Other: Max seller concessions limited to 6% of loan amount." & CHR(13)
'         IneligibleOther = IneligibleOther + 1
'     Else If [1811] = "Investor" And [#CX.CREDITS.SELLER.TOTAL]/Value*100 > 2 Then
'         Ineligible = Ineligible & "Ineligible Other: Max seller concessions limited to 2% of loan amount on Investment property." & CHR(13)
'         IneligibleOther = IneligibleOther + 1
'     End If
' End If

'Asset Conversion not eligible
If [#CX.AD.INCOMEUSED] > 0 Then
    Ineligible = Ineligible & "Ineligible Other: Asset Conversion Income not eligible." & CHR(13)
    IneligibleOther = IneligibleOther + 1
End If

'Unverifiable housing history must have min 10% borrower contribution
If [CX.MUS.UNVERIF.HOUSING] = "Y" And (100 - [#353] - [#CX.MUS.GIFTPERC] < 10) Then
    Ineligible = Ineligible & "Ineligible Credit: Unverifiable housing history requires minimum 10% borrower contribution. See guidelines." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Unverifiable housing history cannot use Alt Doc - JeMarcelo: added rule exclusion if Rent-Free
If [CX.MUS.UNVERIF.HOUSING] = "Y" And [CX.RENTFREE]<>"Y" And [CX.RENTFREE] <> "Yes-w/Spouse" And [CX.RENTFREE] <> "Yes-w/Other" And Not IsEmpty([CX.MUS.INCTYPE]) Then
    Ineligible = Ineligible & "Ineligible Credit: Unverifiable housing history not permitted for Alt Doc Types (1-year Alt Doc or Bank Statements). See guidelines." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Rent Free eligibility
If ([CX.RENTFREE] = "Y" Or [CX.RENTFREE] = "Yes-w/Spouse" Or [CX.RENTFREE] = "Yes-w/Other") Then
    If Not (([1811] = "PrimaryResidence" Or [1811] = "SecondHome") And [#1548]>=6 And IsEmpty([CX.MUS.INCTYPE]))
        Ineligible = Ineligible & "Ineligible Credit: Living Rent-Free is only eligible for Full Doc, Primary & Second Homes with a minimum of 6 months reserves." & CHR(13)
        IneligibleCredit = IneligibleCredit + 1
    End If
End If

'No Non-Resident Alien for self-employed borrower using Bank Statements
'If [CX.MUS.INCTYPE].contains("Month") And (([965] = "N" And [466] = "N" And [FE0115] = "Y") Or ([965#2] = "N" And [466#2] = "N" And [FE0115#2] = "Y") Or ([985] = "N" And [467] = "N" And [FE0215] = "Y") Or ([985#2] = "N" And [467#2] = "N" And [FE0215#2] = "Y")) Then
'Ineligible = Ineligible & "Ineligible Credit: Self-employed borrower or co-borrower indicated as non-resident alien -- not eligible for bank statement loan.  See guidelines." & CHR(13)
'IneligibleCredit = IneligibleCredit + 1
'End If

'Bank Statements require self-employment from at least one borrower
If [CX.MUS.INCTYPE].contains("Month") And Not([FE0115] = "Y" Or [FE0115#2] = "Y" Or [FE0215] = "Y" Or [FE0215#2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Credit: Bank Statement documentation requires at least one borrower to be self-employed.  Please correct employment on loan application or change doc. type." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Messages/Conditions
If isempty([CX.ALT.CERTDATE]) Then
    Message = Message & "Message: Underwriter must certify that the Alt. Product Evaluation has been completed with at least one reason why the loan did not qualify for a Conforming product" & CHR(13)
End If
If isempty([Document.DateReceived.CMS - Tangible Net Benefit Form]) And Purpose <> "Purchase" And [14] <> "OH" Then
    Message = Message & "Condition: Refinance must have CMS - Tangible Net Benefit form completed and in the eFolder prior to Approval." & CHR(13)
End If
If isempty([CX.NTB.CERTDATE]) And Purpose <> "Purchase" Then
    Message = Message & "Condition: Underwriter must certify Net Tangible Benefit before Clear to Close.  Go to Net Tangible Benefit form and complete Underwriter Cert." & CHR(13)
End If
If [934] = "Y" Then
    Message = Message & "Condition: First time homebuyer requires verification of 12 month's rent and reserves from borrower's own funds." & CHR(13)
End If
If [#2564] < 10 Then
    Message = Message & "Message: Review tradelines to confirm they meet Tradeline requirements per guidelines.  3 reporting for 12+ months with activity in last 12 months; or 2 reporting for 24+ months with activity in last 12 months; 0x60 last 12 months.  Exclude credit lines without obligation to pay." & CHR(13)
End If
If State = "NY" And [3331] <> "Jumbo" And [1811] = "Investor" Then
    Message = Message & "Condition: NY conforming balance investment loan requires Business Purpose Affidavit signed with closing docs" & CHR(13)
End If

'Unverifiable housing history requires VOR/VOM for all months available
If [CX.MUS.UNVERIF.HOUSING] = "Y" Then
    Message = Message & "Message: Unverifiable housing history requires VOR/VOM to be obtained for all months available reflecting paid as agreed." & CHR(13)
End If

'Set M-AUS Result -- and exception override if authorized based on exception categories
'If exception needs re-approval, add to exception messages
If Not isempty([CX.UWX.CHANGES]) Then
    Exception = Exception & "IMPORTANT: " & [CX.UWX.CHANGES]
End If

'Message if "no primary housing expense" = Y and "unverifiable housing history" = N
If [FR0115] = "NoPrimaryHousingExpense" And [CX.MUS.UNVERIF.HOUSING] <> "Y" Or [FR0215] = "NoPrimaryHousingExpense" And [CX.MUS.UNVERIF.HOUSING] <> "Y" Then
    Message = Message & "Message: Borrower(s) have indicated No Primary Housing Expense, please confirm that the loan has some verifiable housing history or check the Unverifiable Housing History indicator." & CHR(13)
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
If Ineligible > "" Then
    Ineligible = Ineligible & "Ineligibility Summary -- LTV/CLTV Errors: " & IneligibleLTV & " ; DTI Errors: " & IneligibleDTI & " ; Credit Errors: " & IneligibleCredit & " ; Collateral Errors: " & IneligibleCollateral & " ; Other Errors: " & IneligibleOther & CHR(13)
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
History = "Updated on: " & [CX.MUS.UPDATED] & "  Updated by: " & [CX.MUS.UPDATEDBY] & "   Program Type: " & [CX.MUS.PROGRAMTYPE] & "   Eligibility: " & [CX.MUS.ELIGIBILITY] & "   Credit Grade: "& [2343] & "   Mtg Lates (30, 60, 90, 120): " & [#2558] & "," & [#2559] & "," & [#2560] & "," & [#2561] & "    Seasoning (BK, FC, ShortSale/Mod, DIL): " & [#CX.MUS.BKMONTHS] & "," & [#CX.MUS.FCMONTHS] & "," & [#CX.MUS.SSMONTHS] & "," & [#CX.MUS.DILMONTHS] & "   LTV: " & [#353] & "   DTI: " & [#742] & "   Reserve Months: " & [#1548] & "   Residual Income: " & [#1325] & CHR(13) & CHR(13)
[CX.MUS.HISTORY] = History & [CX.MUS.HISTORY]
'End Code

