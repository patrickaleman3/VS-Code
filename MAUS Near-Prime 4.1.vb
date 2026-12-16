'Near-Prime M-AUS logic for all occupancy types version 4.1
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
[CX.MATRIX.VERSION] = "9.9"
[CX.GUIDELINE.VERSION] = "8.8"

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

'Asset Coversion Ineligibility Message
If [CX.MUS.INCTYPE] = "Asset Conversion" And [#CX.AD.INCOMEUSED] = 0 Then
    Ineligible = Ineligible & "Ineligible Credit: Asset Conversion documentation type, but no Asset Conversion has been input.  Please update loan application or change documentation type." & vbcrLF
    IneligibleCredit = IneligibleCredit + 1
End If

If [#CX.AD.INCOMEUSED] > 0 And [CX.MUS.INCTYPE] = "" Then
    Ineligible = Ineligible & "Asset Conversion Income is not allowed on Standard Documentation, please clear Asset Conversion income from the Verification of Other Income screen or change the Doc Type to one that allows Asset Conversion." & vbcrLF
    IneligibleOther = IneligibleOther + 1
End If

'Calc BK Eligibility
If Not isempty([2568]) And [2568] <> "None" And isempty([2569]) Then
    Ineligible = Ineligible & "Ineligible: Bankruptcy indicated with no Finalized date." & CHR(13)
Else If [#CX.MUS.BKMONTHS] < 36 And Not isempty([2569]) Then
    Ineligible = Ineligible & "Ineligible Credit: Bankruptcy discharged/dismissed within 36 months." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc FC Eligibility
If [2339]="Y" And isempty([2571]) Then
    Ineligible = Ineligible & "Ineligible Credit: Foreclosure indicated with no Satisfied date." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If [#CX.MUS.FCMONTHS] < 36 And Not isempty([2571]) Then
    Ineligible = Ineligible & "Ineligible Credit: Foreclosure satisfied within 36 months." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc SS/Mod Eligibility
If [#CX.MUS.SSMONTHS] < 36 And Not isempty([CX.UW.SHORTSALE]) Then
    Ineligible = Ineligible & "Ineligible Credit: Short Sale/Mod completed within 36 months." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc DIL Eligibility
If [#CX.MUS.DILMONTHS] < 36 And Not isempty([CX.UW.DEEDINLIEU]) Then
    Ineligible = Ineligible & "Ineligible Credit: Short Sale/Mod completed within 36 months." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Mortgage Late Eligibility
If [#2558] > 1 Or [#2559]+[#2560]+[#2561]>0 Then
    Ineligible = Ineligible & "Ineligible Credit: Mortgage lates exceed program requirements." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Calc FICO Eligibility
If [#VASUMM.X23] < 620 Then
    Ineligible = Ineligible & "Ineligible Credit: FICO below minimum 620." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'1/16/2025 MLD-8855: Borrowers must have at least one FICO above 620
If ([CX.UWEXCEPTCREDIT1] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Or ([CX.UWEXCEPTCREDIT2] <> "FICO" And [CX.UWEXCEPTCREDITDECISION] <> "Approved") Then
    If (Not isempty([4004#1]) And Max([#60#1], [#1452#1], [#1415#1]) < 620) Or (Not isempty([4000#2]) And Max([#67#2], [#1450#2], [#1414#2]) < 620) Or (Not isempty([4004#2]) And Max([#60#2], [#1452#2], [#1415#2]) < 620) Or (Not isempty([4000#3]) And Max([#67#3], [#1450#3], [#1414#3]) < 620) Or (Not isempty([4004#3]) And Max([#60#3], [#1452#3], [#1415#3]) < 620) Or (Not isempty([4000#4]) And Max([#67#4], [#1450#4], [#1414#4]) < 620) Or (Not isempty([4004#4]) And Max([#60#4], [#1452#4], [#1415#4]) < 620) Or (Not isempty([4000#5]) And Max([#67#5], [#1450#5], [#1414#5]) < 620) Or (Not isempty([4004#5]) And Max([#60#5], [#1452#5], [#1415#5]) < 620) Or (Not isempty([4000#6]) And Max([#67#6], [#1450#6], [#1414#6]) < 620) Or (Not isempty([4004#6]) And Max([#60#6], [#1452#6], [#1415#6]) < 620) Then
        Ineligible = Ineligible & "Ineligible Credit: All Co-Borrowers must meet the minimum FICO Requirements (CFA 500, CFA+ 620, CPA 660)" & CHR(13)
        IneligibleCredit = IneligibleCredit + 1
    End If
End If

‘No Credit Grade
[2343] = "N/A"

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
MaxLoan = 2000000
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
'MLD-8489 PJA - Updates to Minimum FICO and LTV Limits/MLD-9118 ML Updates to include Gift of Property 
If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] <> "GiftOfPropertyEquity" Or [URLARGG0218] <> "GiftOfPropertyEquity") And Purpose <> "Cash-Out Refinance" Then
    If [#2] <= 1000000 Then
        If [1811] <> "Investor" Then
            If [CX.MUS.INCTYPE] = "" Then
                If [#vasumm.x23] >= 700 Then
                    MaxLTV = 75 
                Else If [#vasumm.x23] >= 660 Then
                    MaxLTV = 75 
                Else If [#vasumm.x23] >= 640 Then
                    MaxLTV = 70
                End If
            Else If [CX.MUS.INCTYPE] <> "" Then
                If [#vasumm.x23] >= 700 Then
                    MaxLTV = 75 
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 75 
                Else If [#vasumm.x23] >= 660 Then
                    MaxLTV = 70 
                Else If [#vasumm.x23] >= 640 Then
                    MaxLTV = 65
                End If
            End If
        End If
        If [1811] = "Investor" Then
            If [CX.MUS.INCTYPE] = "" Then
                If [#vasumm.x23] >= 700 Then
                    MaxLTV = 60
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 55
                End If
            Else If [CX.MUS.INCTYPE] <> "" Then
                If [#vasumm.x23] >= 760 Then
                    MaxLTV = 60
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 55
                End If
            End If
        End If
    Else If [#2] <= 2000000 Then
        If [1811] <> "Investor" Then
            If [CX.MUS.INCTYPE] = "" Then
                If [#vasumm.x23] >= 760 Then
                    MaxLTV = 70
                Else If [#vasumm.x23] >= 700 Then
                    MaxLTV = 65
                Else If [#vasumm.x23] >= 660 Then
                    MaxLTV = 60
                End If
            Else If [CX.MUS.INCTYPE] <> "" Then
                If [#vasumm.x23] >= 760 Then
                    MaxLTV = 70
                Else If [#vasumm.x23] >= 720 Then
                    MaxLTV = 65
                Else If [#vasumm.x23] >= 700 Then
                    MaxLTV = 60
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 55
                End If
            End If
        End If
        If [1811] = "Investor" Then
            If [CX.MUS.INCTYPE] = "" Then
                If [#vasumm.x23] >= 760 Then
                    MaxLTV = 60
                Else If [#vasumm.x23] >= 700 Then
                    MaxLTV = 55
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 50
                End If
            Else If [CX.MUS.INCTYPE] <> "" Then
                If [#vasumm.x23] >= 760 Then
                    MaxLTV = 55
                Else If [#vasumm.x23] >= 700 Then
                    MaxLTV = 50
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 45
                End If
            End If
        End If
    End If
End If

'ITIN Max LTV with Gift of Equity
If [CX.ITININDICATOR] = "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity") And Purpose <> "Cash-Out Refinance" Then
    If [#2] <= 1000000 Then
        If [1811] <> "Investor" Then
            If [CX.MUS.INCTYPE] = "" Then
                If [#vasumm.x23] >= 700 Then
                    MaxLTV = 70 
                Else If [#vasumm.x23] >= 660 Then
                    MaxLTV = 70 
                Else If [#vasumm.x23] >= 640 Then
                    MaxLTV = 65 
                End If
            Else If [CX.MUS.INCTYPE] <> "" Then
                If [#vasumm.x23] >= 700 Then
                    MaxLTV = 70 
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 70 
                Else If [#vasumm.x23] >= 660 Then
                    MaxLTV = 65 
                Else If [#vasumm.x23] >= 640 Then
                    MaxLTV = 60 
                End If
            End If
        End If
        If [1811] = "Investor" Then
            If [CX.MUS.INCTYPE] = "" Then
                If [#vasumm.x23] >= 700 Then
                    MaxLTV = 55 
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 50 
                End If
            Else If [CX.MUS.INCTYPE] <> "" Then
                If [#vasumm.x23] >= 760 Then
                    MaxLTV = 55 
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 50 
                End If
            End If
        End If
    Else If [#2] <= 2000000 Then
        If [1811] <> "Investor" Then
            If [CX.MUS.INCTYPE] = "" Then
                If [#vasumm.x23] >= 760 Then
                    MaxLTV = 65 
                Else If [#vasumm.x23] >= 700 Then
                    MaxLTV = 60 
                Else If [#vasumm.x23] >= 660 Then
                    MaxLTV = 55 
                End If
            Else If [CX.MUS.INCTYPE] <> "" Then
                If [#vasumm.x23] >= 760 Then
                    MaxLTV = 65 
                Else If [#vasumm.x23] >= 720 Then
                    MaxLTV = 60 
                Else If [#vasumm.x23] >= 700 Then
                    MaxLTV = 55 
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 50 
                End If
            End If
        End If
        If [1811] = "Investor" Then
            If [CX.MUS.INCTYPE] = "" Then
                If [#vasumm.x23] >= 760 Then
                    MaxLTV = 55
                Else If [#vasumm.x23] >= 700 Then
                    MaxLTV = 50
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 45
                End If
            Else If [CX.MUS.INCTYPE] <> "" Then
                If [#vasumm.x23] >= 760 Then
                    MaxLTV = 50
                Else If [#vasumm.x23] >= 700 Then
                    MaxLTV = 45
                Else If [#vasumm.x23] >= 680 Then
                    MaxLTV = 40
                End If
            End If
        End If
    End If
    
    'MaxLTV is based on Loan Size, FICO, Purpose, Doc Type and Prop Type and Occupancy
Else If [1811] <> "Investor" Then
    
    'Max LTV logic for Primary Residence and Second Home <= $1.0M
    If [#2] <= 1000000
        'Start loan size
        If isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity")))  Then
            If [#vasumm.x23] >= 680 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 620 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        Else If Not isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [#vasumm.x23] >= 680 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 640 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 620 Then
                MaxLTV = 65
            Else
                MaxLTV = 0
            End If
        Else If isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [#vasumm.x23] >= 660 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 620 Then
                MaxLTV = 75
            Else
                MaxLTV = 0
            End If
        Else If Not isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [#vasumm.x23] >= 660 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 640 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 620 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        End If
        'Start LTV Max for Loan Size > $1.0M - CX.MUS.INCTYPE empty is FullDoc and with value is AltDoc
    Else If [#2] <= 2000000
        If isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 620 Then
                MaxLTV = 65
            Else
                MaxLTV = 0
            End If
        Else If Not isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [#vasumm.x23] >= 680 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 640 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        Else If isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 620 Then
                MaxLTV = 70
            Else
                MaxLTV = 0
            End If
        Else If Not isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 80
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 75
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 640 Then
                MaxLTV = 65
            Else
                MaxLTV = 0
            End If
        End If
    End If
    'End Loan Size > $1.5M
    
    'Max LTV logic for Investment Occupancy
Else If [1811] = "Investor" Then
    
    'Start loan size <= $1.0M
    If [#2] <= 1000000 Then
        
        If isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [#vasumm.x23] >= 660 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 640 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        Else If Not isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 60
            Else If [#vasumm.x23] >= 640 Then
                MaxLTV = 55
            Else
                MaxLTV = 0
            End If
        Else If isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [#vasumm.x23] >= 660 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 640 Then
                MaxLTV = 65
            Else
                MaxLTV = 0
            End If
            
        Else If Not isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 640 Then
                MaxLTV = 65
            Else
                MaxLTV = 0
            End If
        End If
        
        'Start loan size > $1.0M
    Else If [#2] <= 2000000 Then
        'CX.MUS.INCTYPE empty is Full Doc, with value is AltDoc
        If isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity")))Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        Else If Not isempty([CX.MUS.INCTYPE]) And (Purpose = "Cash-Out Refinance" Or ([CX.ITININDICATOR] <> "Y" And ([URLARGG0118] = "GiftOfPropertyEquity" Or [URLARGG0218] = "GiftOfPropertyEquity"))) Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 60
            Else If [#vasumm.x23] >= 680 Then
                MaxLTV = 55
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 50
            Else
                MaxLTV = 0
            End If
        Else If isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 70
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 640 Then
                MaxLTV = 60
            Else
                MaxLTV = 0
            End If
        Else If Not isempty([CX.MUS.INCTYPE]) And Purpose <> "Cash-Out Refinance" And [CX.ITININDICATOR] <> "Y" Then
            If [#vasumm.x23] >= 720 Then
                MaxLTV = 65
            Else If [#vasumm.x23] >= 660 Then
                MaxLTV = 60
            Else If [#vasumm.x23] >= 640 Then
                MaxLTV = 55
            Else
                MaxLTV = 0
            End If
        End If
        'End Loan Size > $1.5M
    End If
    'End Investment
End If

'Prop Type caps  -- Second Home, 2-4 Units max 70% LTV
If MaxLTV > 70 And ([#16] > 1 Or [1811] = "SecondHome") Then
    MaxLTV = 70
    Eligibility = Eligibility & "Max LTV capped at 70% for 2-4 Units and Second Homes." & CHR(13)
End If

'MLD-8489 PJA - Permit 1st time investors / 80% MaxLTV for 700+ FICO, 75% MaxLTV for 680-699 FICO, 65% MaxLTV below 680 FICO
If [1811] = "Investor" And [CX.MUS.1STINVEST] = "Y" Then
    If [#VASUMM.X23] >= 700 And MaxLTV > 80 Then
        MaxLTV = 80
    Else If [#VASUMM.X23] >= 680 And [#VASUMM.X23] < 700 And MaxLTV > 75 Then
        MaxLTV = 75
    Else If [#VASUMM.X23] < 680 And MaxLTV > 65 Then
        MaxLTV = 65
    End If
End If

'Max CLTV -- 90% standard except on TX Home Equity
If [CX.TXHOMEEQUITY] = "Y" Then
    MaxCLTV = 80
Else
    MaxCLTV = 90
End If

'----------Start Max LTV/CLTV adjustments-----------
'For Refi Cashout Listed in last 6 months, reduce Max LTV by 10%
If [CX.MUS.LISTED1] = "Y" And Purpose = "Cash-Out Refinance" And ([2964] = "None" Or [2964] = "1 Year") Then
    MaxLTV = MaxLTV - 10
    Eligibility = Eligibility & "Max LTV reduced by 10% due to Cashout Refi listed in last 6 months with prepay penalty listed less than 2 years." & CHR(13)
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
    


'Investment properties cannot have subordinate financing to Max LTV and CLTV are same
If [1811] = "Investor" Then
    MaxCLTV = MaxLTV
    Eligibility = Eligibility & "Max CLTV reduced to Max LTV for Investment Property as no subordinate financing is allowed." & CHR(13)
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

'Max Total Ratio is 50%
MaxTRatio = 50
[1791] = MaxTRatio
[1790] = MaxHRatio
If [#742] > MaxTRatio Then
    Ineligible = Ineligible & "Ineligible DTI: Total Debt Ratio exceeds maximum." & CHR(13)
    IneligibleDTI = IneligibleDTI + 1
End If

'Min Reserves based on loan size and 1st time home buyer
If [#2] > 1000000 Then
    MinReserves = 12
Else
    MinReserves = 6
End If

'Reserves reduced to 3 months if primary res, LTV <= 10% below MaxLTV and DTI <= 43%
If [1811] = "PrimaryResidence" And [#742] <= 43 And MaxLTV - [#353] >= 10 Then
    MinReserves = 3
    Eligibility = Eligibility & "Min Reserves reduced to 3 months based on LTV below Max LTV by 10% or more and DTI <= 43%." & CHR(13)
End If

'Unverifiable housing history requires 6 months reserves
If [CX.MUS.UNVERIF.HOUSING] = "Y" Then
    MinReserves = 6
    Eligibility = Eligibility & "Min Reserves increase to 6 months for Unverifiable Housing History." & CHR(13)
End If

'Add 2 months for each financed property for second home and investment (not Primary Res)
If [#ULDD.X139] > 1 And [1811] <> "PrimaryResidence" Then
    MinReserves = MinReserves + ([ULDD.X139]-1)*2
    Eligibility = Eligibility & "Minimum Reserves increased by 2 months for each additional financed property." & CHR(13)
End If
[CX.MUS.MINRESERVES] = MinReserves
If [#1548] < MinReserves Then
    Ineligible = Ineligible & "Ineligible Credit: # Months Reserves below Min Reserve Months." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Max Cashout is $500k for Cash Out OR lower of 2% or $2k for no cashout refi
If Purpose = "Cash-Out Refinance" Then
    MaxCash = 500000
Else If Purpose = "NoCash-Out Refinance" Then
    MaxCash = Min(.02*[#2],2000)
End If
[CX.MUS.MAXCASH] = MaxCash
If [#ULDD.RefinanceCashOutAmount] > MaxCash Then
    Ineligible = Ineligible & "Ineligible Other: Cash Out and Consolidation Payoffs exceed Max Cash Out." & CHR(13)
    IneligibleOther = IneligibleOther + 1
End If

'Require Mortgage lates to be entered when unverified housing expenses = N
If [CX.MUS.UNVERIF.HOUSING] <> "Y" And (isempty([2558]) Or isempty([2559]) Or isempty([2560]) Or isempty([2561]))
    Ineligible = Ineligible & "Ineligible Other: Please complete # of Mortgage/rental lates. If no lates, enter 0" & CHR(13)
    IneligibleOther = IneligibleOther + 1
End If

'Min Residual Income if $2500 plus $150 per dependent for Primary & 2nd Home Only
If [1811] <> "Investor" Then
    MinResidual = 2500 + [#53]*150
End If
[CX.MUS.MINRESIDUAL] = MinResidual
If [#1325] < MinResidual And [1811] <> "Investor" Then
    Ineligible = Ineligible & "Ineligible Credit: Residual Income below minimum required residual income." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Max Gift Funds = 100% minus LTV minus Required Borr Funds
'MLD-8489 PJA - Gift funds now permitted - commenting code out below
'MaxGift = 0
'If Purpose = "Purchase" Then
'    If [1811] = "Investor" Then
'        MaxGift = 0
'        'Second Home, Loan > Conforming Base Limit and Unverified housing require 10% borrower funds
'    Else If [1811] = "SecondHome" Or [#2] > 453100 Or [CX.MUS.UNVERIF.HOUSING] = "Y" Then
'        MaxGift = 100 - [#353] - 10
'        'If 5% below Max LTV or extra 3 month reserves excluding the gift funds then no borrower contribution required
'    Else If [#1548] - [#CX.MUS.MINRESERVES] >= 3 Or [#PREQUAL.X209] - [#353] >= 5 Then
'        MaxGift = 100 - [#353]
'        'Otherwise 5% borrower funds required
'    Else
'        MaxGift =  100 - [#353] - 5
'    End If
'End If
'[CX.MUS.MAXGIFT] = MaxGift
'If [#CX.MUS.GIFTPERC] > MaxGift Then
'    Ineligible = Ineligible & "Ineligible Credit: Gift Funds exceed maximum gift funds.  Borrower contribution must be increased." & CHR(13)
'    IneligibleCredit = IneligibleCredit + 1
'End If

'Other Ineligibility Rules
'Exclude Alternative Product test for auto-cascade loans
If [CX.ALT.PASS] <> "Y" And [VEND.X309] <> "Cascade" Then
    Ineligible = Ineligible & "Ineligible Other: Near-Prime product required to Pass the Alternate Product Evaluation.  Evaluation must have at least one reason noted for why the borrower does not qualify for a Conforming loan." & CHR(13)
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
    Ineligible = Ineligible & "Ineligible Other: Loan Doesn't Meet the Near-Prime Escrow Waiver Requirements" & CHR(13)
    IneligibleOther = IneligibleOther + 1
Else If [2294] = "No Impounds" And [#353] > 80 And State = "DC" Then
    Ineligible = Ineligible & "Ineligible Other: Loan Doesn't Meet the Near-Prime Escrow Waiver Requirements" & CHR(13)
    IneligibleOther = IneligibleOther + 1
Else If [2294] = "No Impounds" Then
    Eligibility = Eligibility & "Eligible: Loan Qualifies For Near-Prime Escrow Waiver" & CHR(13)
End If

'Rural Area Max LTV MLD-9739 ML
If [3314] = "Y" Then
    If MaxLTV > 75 And [19] = "Purchase" Or [19] = "NoCash-Out Refinance" Then
        MaxLTV = 75
    Else If MaxLTV > 75 And [19] = "Cash-Out Refinance" Then
        MaxLTV = 70
    End If
End If

'MLD-8489 PJA - 1st Time investors permitted based on FICO with MaxLTV restrictions - commenting out code below
'If [CX.MUS.1STINVEST] = "Y" Then
'    Ineligible = Ineligible & "Ineligible Other: First Time Investor not permitted." & CHR(13)
'    IneligibleOther = IneligibleOther + 1
'End If

'Tradelines -- Min 2 required
If [#2564] < 2 Then
    Ineligible = Ineligible & "Ineligible Credit: Near-Prime loans do not qualify for Limited Tradelines and require minimum of 2 tradelines.  See guidelines for details." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
Else If [#2564] = 2 Then
    Eligibility = Eligibility & "Eligible: Loan has only 2 tradelines -- they must be reporting for 24+ months with activity in the last 12 months and 0x60 payments in last 12 months for both tradelines.  See guidelines for details." & CHR(13)
End If

'State Restrictions
If State = "MA" And [2626] <> "Correspondent" Then
    Ineligible = Ineligible & "Ineligible Collateral: Near-Prime product not allowed in MA." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If

'No Int Only in WV and TX50a6
If [#1177] > 0 And (State = "WV" Or [1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") Then
    Ineligible = Ineligible & "Ineligible Collateral: Interest Only product not allowed on TX50a6 and WV." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If

If [1811] = "SecondHome" And [#16] > 1 Then
    Ineligible = Ineligible & "Ineligible Collateral: Second homes limited to 1-unit properties." & CHR(13)
    IneligibleCollateral = IneligibleCollateral + 1
End If

'No Coop, Manuf, or non-warrantable condos
If [1553] = "Cooperative" Or [1041] = "Cooperative" Or [1553].contains("Manuf") Or [1041].contains("Manuf") Or [3316] = "Y" Then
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

'Product Code mismatch rules
'UPDATED: PJA/MLD-7551 - New OB Product Code structure does not include Income Types, therefore only checking for NE
If Left([1401],2) <> "NE" Then
    Eligibility = Eligibility & "WARNING: Product code doesn't match Near-Prime product codes which start with NE.  Update product code and refresh evaluation." & CHR(13)
    'Else If [CX.MUS.INCTYPE].contains("24") And Not ([1401].contains("BANK24") And ) Then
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
End If

'Seller Concessions exceed 9%/6% for primary/2nd home or 2% for investment -- use lower of appraised value or purchase price
'MLD-8489 PJA - Increase Max Seller Concessions to 4% (from 2%) for investment
'PJA // Deprecated Seller Concessions Alerts per MLD-8646
' If Purpose = "Purchase" And [#136] <= [#356] And [#356] > 0 Then
'     Value = [#136]
' Else If Purpose = "Purchase" And [#356] < [#136] And [#356] > 0 Then
'     Value = [#356]
' End If
' If Value > 0 And Purpose = "Purchase" Then
'     If [1811] <> "Investor" And [#CX.CREDITS.SELLER.TOTAL]/Value*100 > 6 And [976] > 75 Then
'         Ineligible = Ineligible & "Ineligible Other: Max seller concessions limited to 6% of loan amount for Primary Residence or Second homes and LTV > 75%." & CHR(13)
'         IneligibleOther = IneligibleOther + 1
'     Else If [1811] <> "Investor" And [#CX.CREDITS.SELLER.TOTAL]/Value*100 > 9 And [976] <= 75 Then
'         Ineligible = Ineligible & "Ineligible Other: Max seller concessions limited to 9% of loan amount for Primary Residence or Second homes and LTV < = 75%." & CHR(13)
'         IneligibleOther = IneligibleOther + 1
'     Else If [1811] = "Investor" And [#CX.CREDITS.SELLER.TOTAL]/Value*100 > 4 Then
'         Ineligible = Ineligible & "Ineligible Other: Max seller concessions limited to 4% of loan amount on Investment property." & CHR(13)
'         IneligibleOther = IneligibleOther + 1
'     End If
' End If

'Investment must have housing history
If [1811] = "Investor" And [CX.MUS.UNVERIF.HOUSING] = "Y" Then
    Ineligible = Ineligible & "Ineligible Credit: Investment properties cannot have unverifiable housing history." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Unverifiable housing history must have min 10% borrower contribution
If [CX.MUS.UNVERIF.HOUSING] = "Y" And (100 - [#353] - [#CX.MUS.GIFTPERC] < 10) Then
    Ineligible = Ineligible & "Ineligible Credit: Unverifiable housing history requires minimum 10% borrower contribution.  See guidelines for details." & CHR(13)
    IneligibleCredit = IneligibleCredit + 1
End If

'Unverifiable housing history cannot use Alt Doc - JeMarcelo: added rule exclusion if Rent-Free
If [CX.MUS.UNVERIF.HOUSING] = "Y" And [CX.RENTFREE]<>"Y" And [CX.RENTFREE] <> "Yes-w/Spouse" And [CX.RENTFREE] <> "Yes-w/Other" And Not IsEmpty([CX.MUS.INCTYPE]) Then
    Ineligible = Ineligible & "Ineligible Credit: Unverifiable housing history not permitted for Alternative Doc Types (1-year Alt Doc or Bank Statements).  See guidelines for details." & CHR(13)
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
'Ineligible = Ineligible & "Ineligible Credit: Self-employed borrower or co-borrower indicated as non-resident alien -- not eligible for bank statement loan.  See guidelines for details." & CHR(13)
'IneligibleCredit = IneligibleCredit + 1
'End If
'No Non-Resident Alien for self-employed borrower using 1099
'If [CX.MUS.INCTYPE].contains("1099") And (([965] = "N" And [466] = "N" And [FE0115] = "Y") Or ([965#2] = "N" And [466#2] = "N" And [FE0115#2] = "Y") Or ([985] = "N" And [467] = "N" And [FE0215] = "Y") Or ([985#2] = "N" And [467#2] = "N" And [FE0215#2] = "Y")) Then
'Ineligible = Ineligible & "Ineligible Credit: Self-employed borrower or co-borrower indicated as non-resident alien -- not eligible for 1099 loan.  See guidelines for details." & CHR(13)
'IneligibleCredit = IneligibleCredit + 1
'End If
'No Non-Resident Alien for self-employed borrower using Profit & Loss
'If [CX.MUS.INCTYPE].contains("Profit") And (([965] = "N" And [466] = "N" And [FE0115] = "Y") Or ([965#2] = "N" And [466#2] = "N" And [FE0115#2] = "Y") Or ([985] = "N" And [467] = "N" And [FE0215] = "Y") Or ([985#2] = "N" And [467#2] = "N" And [FE0215#2] = "Y")) Then
'Ineligible = Ineligible & "Ineligible Credit: Self-employed borrower or co-borrower indicated as non-resident alien -- not eligible for Profit and Loss loan.  See guidelines for details." & CHR(13)
'IneligibleCredit = IneligibleCredit + 1
'End If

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
If State = "NY" And [3331] <> "Jumbo" And [1811] = "Investor" Then
    Message = Message & "Condition: NY conforming balance investment loan requires Business Purpose Affidavit signed with closing docs" & CHR(13)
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
If Ineligible > "" Then
    Ineligible = Ineligible & "Ineligibility Summary -- LTV/CLTV Errors: " & IneligibleLTV & " ; DTI Errors: " & IneligibleDTI & " ; Credit Errors: " & IneligibleCredit & " ; Collateral Errors: " & IneligibleCollateral & " ; Other Errors: " & IneligibleOther & CHR(13)
    [CX.MUS.CASCADE.2] = "Manual Ineligible"
Else
    [CX.MUS.CASCADE.2] = "Manual Eligible"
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

