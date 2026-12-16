Dim FailMsg = ""

Dim isRetail = [2626].Contains("Retail")
Dim isCorr = [2626].Contains("Corr")
Dim isBrok = [2626].Contains("Broke")
Dim isWhole = [2626].Contains("Whole")
Dim noChan = [2626] = ""
Dim isFHA = [1172].Contains("FHA")
Dim isFarm = [1172].Contains("Farmer")
Dim isVA = [1172].Contains("VA")
Dim isConv = [1172].Contains("Conv")
Dim isRefi = [19].Contains("Refinance")
Dim isPurch = [19].Contains("Purchase")
Dim isCashout = [19] = "Cash-Out Refinance"
Dim isNoCashout = [19] = "NoCash-Out Refinance"
Dim isCondo = [1553].Contains("Condo")
Dim isPrimaryRes = [1811].Contains("Primary")
Dim isAdj = [608].Contains("Adjustable")
Dim isFixed = [608] = "Fixed"

Dim prog = [1401]
If noChan Or isRetail Or isWhole Or isBrok Then
    If isempty([LOG.MS.DATE.Decision]) Then
        
        'Old rule: 35. Decision -- General
        If [1393] <> "" Then
            FailMsg &= "- " & "Loan Status - field 1393 - must be set to Active Loan in order for this milestone to be completed." & vbCRLF
        End If
    End If
    If [1172] = "FHA" And [1881] <> "C.Sec184" Then
        
        'Old rule: FHA ADP Codes
        '203H condo/non-condo --- added with MLD-9527
        If [1401].Contains("203H") Then
            If [1553].Contains("Condo") And Not [1040].Contains("-734") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For 203h loans on Condominiums, the Case Number should end in -734. Please correct in order to proceed." & vbCRLF
            Else If Not [1553].Contains("Condo") And Not [1041].Contains("-703") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code. For 203h loans that are not Condominiums, the Case Number should end in -703. Please correct in order to proceed." & vbCRLF
            End If
            '203k and buydowns on condo/non-condo
        Else If [1401].Contains("203K") Or [425] = "Y" Then
            If [1401].Contains("203K") And Not [1040].Contains("-702") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For 203k loans, the Case Number should end in -702.  Please correct in order to proceed." & vbCRLF
            Else If [425] = "Y" And Not [1553].Contains("Condo") And Not [1040].Contains("-796") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For Buydown loans that are not Condominiums, the Case Number should end in -796.  Please correct in order to proceed." & vbCRLF
            Else If [425] = "Y" And [1553].Contains("Condo") And Not [1040].Contains("-797") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For Buydown loans on Condominiums, the Case Number should end in -797.  Please correct in order to proceed." & vbCRLF
            End If
            'Fix and ARM Condos and non-condos
        Else
            If [608] <> "AdjustableRate" And [1553].Contains("Condo") And Not [1040].Contains("-734") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For Fixed Rate Condominiums, the Case Number should end in -734.  Please correct in order to proceed." & vbCRLF
            Else If [608] <> "AdjustableRate" And Not [1553].Contains("Condo") And Not [1040].Contains("-703") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For Fixed Rate properties that are not Condominiums, the Case Number should end in -703.  Please correct in order to proceed." & vbCRLF
            Else If [608] = "AdjustableRate" And [1553].Contains("Condo") And Not [1040].Contains("-731") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For ARM Rate Condominiums, the Case Number should end in -731.  Please correct in order to proceed." & vbCRLF
            Else If [608] = "AdjustableRate" And Not [1553].Contains("Condo") And Not [1040].Contains("-729") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For ARM Rate properties that are not Condominiums, the Case Number should end in -729.  Please correct in order to proceed." & vbCRLF
            End If
        End If
        
    End If
    If Not IsEmpty([Log.MS.Date.Disclose Ready]) And ([14] = "NY") And Not ([19] = "NoCash-Out Refinance" Or [19] = "Cash-Out Refinance") Then
        
        'Old rule: St: NY: CEMA for Refi Only (BP070314)
        If [CUST100FV] = "Y" Then
            FailMsg &= "- " & "All CEMA loans in New York must be a Refinance not Purchase. Please correct." & vbCRLF
        End If
    End If
    If 20 Then
        
        'Old rule: St: KS Max Note Rate Validation (JM080714)
        If [#3]>14.99 Then
            FailMsg &= "- " & "Note Rate cannot exceed 14.99%" & vbCRLF
        End If
    End If
    
    'Old rule: NMLS Format Validation (JM051615)
    Dim str As String
    str = [3238]
    
    If Not IsEmpty(str) And (str.Length()<4 Or  Not IsNumeric(str)) Then
        
        FailMsg &= "- " & "Invalid NMLS number. The correct format must be at least 4 characters and should only contain numbers.  Please enter the correct NMLS number." & vbCRLF
        
    End If
    If [4000] = "" Then
        
        'Old rule: Missing Borrower Name Rule (PR12916)
        FailMsg &= "- " & "Borrower's Name has been deleted, please add the missng borrower(s) back on the loan" & vbCRLF
    End If
    If [14] = "TX" And ([19] = "NoCash-Out Refinance" Or [19] = "Cash-Out Refinance") And [1811] = "PrimaryResidence" And [1172] = "Conventional" And IsEmpty([Log.MS.Date.Ready for Docs]) And [CX.TXHE.ELIGIBLE]<>"YES" Then
        
        'Old rule: St: TX HE Not Eligible (JM122717)
        If ([1401].Contains("TXCONVERT") Or [CX.TX50F2] = "Y") Then
            FailMsg &= "- " & "This TX50a(6) loan is not eligible as a Conversion product to Rate and Term Refinance. You must review the Eligibility." & vbCRLF
        End If
    End If
    If [1172] = "VA" And [19].Contains("Refinance") And [CX.NTB.TESTRESULT] <> "Yes" And [MORNET.X67] = "FullDocumentation" Then
        
        'Old rule: VA Full Doc Refinance NTB Test must Pass (JM100319)
        FailMsg &= "- " & "The Net Tangible Benefit test for a VA Refinance did not pass. Go to the Net Tangible Benefit form to update information and confirm that loan passes the Net Tangible Benefit test in order to proceed" & vbCRLF
    End If
    If [14] = "IL" And [19] = "Purchase" And [#353] > 80.000 And [CX.BROKERDISCPATH] <> "broker self-disclosed" Then
        
        'Old rule: IL Election of Escrow Account Validation
        If [1550]="N" Or [2293]="Waived" Or [2294]="No Impounds" Or [MORNET.X15]="Y" Then
            FailMsg &= "- " & "All Illinois purchase loans with LTV > 80% must be Escrowed. Please correct Escrows in field 1550 or in the Underwriting Summary Field: 2294. " & vbCRLF
        End If
    End If
End If
If isWhole Then
    If isempty([LOG.MS.DATE.Decision]) Then
        
        'Old rule: 35. Decision -- Wholesale
        If [CX.UWSTATUS] = "UW Suspended" And isempty([CX.SUSPENSESENT]) Then
            FailMsg &= "- " & "In order to complete Decision milestone for Suspended loan, the Suspense has to be completed and emailed to the broker before proceeding.  Go to the Underwriting Suspense/Denial screen to complete." & vbCRLF
        End If
        
        If [CX.UWSTATUS] = "UW Denied" And isempty([CX.DENIALSENT]) Then
            FailMsg &= "- " & "In order to complete Decision milestone for Denied loan, the Denial has to be completed and emailed to the broker before proceeding. Go to the Underwriting Suspense/Denial screen to complete." & vbCRLF
        End If
        
    End If
    If isempty([LOG.MS.DATE.Decision]) Then
        
        'Old rule: 35. Decision -- Wholesale
        'Prevent sub milestone if there are any outstanding documents in Broker Conditions that are unfiled
        If Not isempty([Document.DateReceived.Broker Conditions]) Then
            FailMsg &= "- " & "There are still some attachments in the Broker Conditions eFolder document that must be reviewed and placed into appropriate document folders or into the Unassigned documents.  Please clear all attachments from the Broker Conditions eFolder document in order to proceed." & vbCRLF
        End If
    End If
    If ([LCP.X1]="Lender Paid" And [NEWHUD.X1718]="N") Or ([LCP.X1]="Borrower Paid" And [NEWHUD.X1718]="Y") Then
        
        'Old rule: LO Compensation Validation (JM101716)
        FailMsg &= "- " & "Broker Compensation is not properly entered in the 2015 Itemization. Loan Set up must correct and disclose." & vbCRLF
    End If
    If [14] = "IL" And [19] = "Purchase" And [#353] > 80.000 And [CX.BROKERDISCPATH] = "broker self-disclosed" Then
        
        'Old rule: IL Election of Escrow Account Validation (Broker Disc)
        If [1550]="N" Or [2293]="Waived" Or [2294]="No Impounds" Or [MORNET.X15]="Y" Then
            FailMsg &= "- " & "All Illinois purchase loans with LTV > 80% must be Escrowed. Please correct Escrows in field 1550 or in the Underwriting Summary Field: 2294. " & vbCRLF
        End If
    End If
    If [14]="LA" And [CX.BROKERDISCPATH] = "broker self-disclosed" Then
        
        'Old rule: LA Broker AUS Fee Max Amt (Broker Disc)
        If [#349]>25 Then
            FailMsg &= "- " & "Broker AUS Fee maximum amount is $25.00. Please correct entry on Itemization line 815 and try again." & vbCRLF
        End If
    End If
    If [14]="LA" And [CX.BROKERDISCPATH] <> "broker self-disclosed" Then
        
        'Old rule: LA Broker AUS Fee Max Amt (Wholesale)
        If [#349]>25 Then
            FailMsg &= "- " & "Broker AUS Fee maximum amount is $25.00. Please correct entry on Itemization line 815 and try again." & vbCRLF
        End If
    End If
    If [14]="MD" And [19].Contains("Refinance") And IsEmpty([Log.MS.Date.Funding Review]) And [364] <> "1810567586" And [CX.BROKERDISCPATH] = "broker self-disclosed" Then
        
        'Old rule: MD Broker Comp Finders Fee (Broker Disc)
        If [#CX.PRIORLOAN.TOTBRCOMP] > ([#TOTPCC]+[#TOTPOC])*0.08 Then
            FailMsg &= "- " & "Total broker comp amount plus the original broker comp amount is greater than 8% of all the fees charged on this MD loan. In order to pass, you must either lower the Borrower Paid Comp or switch from Lender Paid Comp to Borrower Paid. To review the calc, please navigate to the Account Management or Submission to Underwriting form." & vbCRLF
        End If
        
    End If
    If [14]="MD" And [19].Contains("Refinance") And IsEmpty([Log.MS.Date.Funding Review]) And [364] <> "1810567586" And [CX.BROKERDISCPATH] <> "broker self-disclosed" Then
        
        'Old rule: MD Broker Comp Finders Fee (Wholesale)
        If [#CX.PRIORLOAN.TOTBRCOMP] > ([#TOTPCC]+[#TOTPOC])*0.08 Then
            FailMsg &= "- " & "Total broker comp amount plus the original broker comp amount is greater than 8% of all the fees charged on this MD loan. In order to pass, you must either lower the Borrower Paid Comp or switch from Lender Paid Comp to Borrower Paid. To review the calc, please navigate to the Account Management or Submission to Underwriting form." & vbCRLF
        End If
        
    End If
End If
If isRetail Then
    If ([CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") And ([#353] > 80 Or [#976] > 80) Then
        
        'Old rule: St: TX - Home Equity NoCashOut LTV/CLTV Check (JM100214)
        FailMsg &= "- " & "Max LTV / LTV for a No Cash Out TX Home Equity loan is 80%.  Please correct to Finish the current Milestone." & vbCRLF
    End If
    If [14] = "TX" And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") And [1172] = "Conventional" And ([19] = "NoCash-Out Refinance" Or [19] = "Cash-Out Refinance") And [1811] <> "PrimaryResidence" Then
        
        'Old rule: St: TX - Home Equity Occupancy Check (BP082614)
        If [1811] <> "PrimaryResidence" Then
            FailMsg &= "- " & "Occupancy for Texas Home Equity Loan Program MUST be Primary Only. Please correct Occupancy Type to continue." & vbCRLF
        End If
    End If
    If IsEmpty([Log.MS.Date.Ready for Docs]) And [CX.CR.AUTH.3]<>"Y" Then
        
        'Old rule: Credit Authorization Consent completion required (JM042419)
        FailMsg &= "- " & "Credit Authorization Consent completion required for all individual borrowers. Please obtain consent to pull credit for each individual borrower and complete consent checkboxes in Credit Authorization screen." & vbCRLF
    End If
    If [14] = "TN" And [420] = "SecondLien" Then
        
        'Old rule: TN - Second Lien Paid to Lender Fees
        If [CX.CALC.SEC800.PAIDTO.LENDER] = "Y" Then
            FailMsg &= "- " & "800 Section Lender fees are prohibited on TN Second Lien loans." & vbCRLF
        End If
    End If
End If
If noChan Or isRetail Or isWhole Or isBrok Or isCorr Then
    If [@Log.MS.Date.Disclose Ready] > #12/14/2016# And [1765] <> "Y" And [990] <> "Y" Then
        
        'Old rule: MI Verification (JB121416)
        'MI Verification checkbox - VA
        If [1172] = "VA" And [CX.MIVERIF.VACERT] = "" Then
            FailMsg &= "- " & "Prior to completing the milestone you must certify that you have verified the VA Funding Fee.  Please go to the MI Details Screen and complete the MI Verification section." & vbCRLF
        End If
        
        'MI Verification cert - FHA
        If [1172] = "FHA" And [CX.MIVERIF.FHACERT] = "" Then
            FailMsg &= "- " & "Prior to completing the milestone you must certify that you have verified the MI premium.  Please go to the MI Details Screen and complete the MI Verification section." & vbCRLF
        End If
    End If
    If [1172] = "Conventional" And [1543] = "DU" And ([1553] = "Condominium" Or [1553] = "Cooperative") Then
        
        'Old rule: FNMA Project Design Type (MM031517)
        If isempty([ULDD.X182]) Then
            FailMsg &= "- " & "Subject Property Project Classification on the ULDD Screen must be completed before completing this milestone." & vbCRLF
        End If
        
    End If
    If [14] = "TX" And ([19] = "NoCash-Out Refinance" Or [19] = "Cash-Out Refinance") And [1811] = "PrimaryResidence" And [1172] = "Conventional" And IsEmpty([Log.MS.Date.Decision]) And Not [1401].StartsWith("J") Then
        
        'Old rule: St: TX HE Eligibility Requirement (JM122717)
        If [CX.TXHE.QUESTION1]="" Or [CX.TXHE.QUESTION2]="" Or [CX.TXHE.QUESTION3]="" Or [CX.TXHE.QUESTION4]="" Or [CX.TXHE.QUESTION5]="" Or [CX.TXHE.QUESTION6]="" Then
            FailMsg &= "- " & "This is a Texas Primary Refinance,which requires the TX Eligibility questions to be answered." & vbCRLF
        End If
    End If
    If [CX.COMP.BORRSFAIL] = "Y" And IsEmpty([FV.X358]) = False And [@MS.START] >= #6/12/2019# Then
        
        'Old rule: Borrower Added New Disclosures Required (TW4.25.19)
        If [CX.COMP.BORRSFAIL] = "Y" And IsEmpty([FV.X358]) = False Then
            FailMsg &= "- " & "A borrower cannot be added to the loan after the CD has been disclosed.  All borrowers are required to receive an LE prior to the CD.  Please remove the added borrower(s) to proceed or cancel and re-submit the loan with all borrowers added" & vbCRLF
        End If
    End If
    If [CX.LO.ADV.1]<>"" Then
        
        'Old rule: Adverse Loans MS Stop (JM042920)
        FailMsg &= "- " & "Adverse loans cannot be moved to the next milestone" & vbCRLF
    End If
    If IsEmpty([Log.MS.Date.Decision]) Then
        
        'Old rule: Suspense/Denial Review Date Requirement (TR072120)
        'Retail
        'Do not allow Decison MS to be completed if UW Suspended Status and Suspense Review is incomplete
        If [2626]="Banked - Retail" Then
            If [CX.UWSTATUS].Contains("Suspend") And IsEmpty([CX.SUSPENDDENIEDREVDATE]) Then
                FailMsg &= "- " & "The UW Status is UW Suspended, but the Suspense/Denial Review Date is empty. The Suspense review must be completed in order to proceed" & vbCRLF
            End If
        End If
        
        'Wholesale/Correspondent
        'Only allow Decision MS to be completed on Wholesale/Correspondent without Suspense Review Date if UW Auth is greater 1
        If [2626]<>"Banked - Retail" Then
            If [CX.UWSTATUS].Contains("Suspend")And IsEmpty([CX.SUSPENDDENIEDREVDATE]) Then
                Select Case [1172]
                Case "Conventional"
                    If Left([1401],1)="N" And [#CX.UWAUTHJUMBO]<=1 Then
                        FailMsg &= "- " & "UW Status is UW Suspended and the Suspense Review Date is blank. UW Auth level is <1 so a suspense review date is required to proceed." & vbCRLF
                    Else If Not Left([1401],1)="N" And [#CX.UWAUTHCONV]<=1 Then
                        FailMsg &= "- " & "UW Status is UW Suspended and the Suspense Review Date is blank. UW Auth level is <1 so a suspense review date is required to proceed." & vbCRLF
                    End If
                Case "FHA"
                    If [#CX.UWAUTHFHA]<=1 Then
                        FailMsg &= "- " & "UW Status is UW Suspended and the Suspense Review Date is blank. UW Auth level is <1 so a suspense review date is required to proceed." & vbCRLF
                    End If
                Case "VA"
                    If [#CX.UWAUTHVA]<=1 Then
                        FailMsg &= "- " & "UW Status is UW Suspended and the Suspense Review Date is blank. UW Auth level is <1 so a suspense review date is required to proceed." & vbCRLF
                    End If
                Case "FarmersHomeAdministration"
                    If [#CX.UWAUTHUSDA]<=1 Then
                        FailMsg &= "- " & "UW Status is UW Suspended and the Suspense Review Date is blank. UW Auth level is <1 so a suspense review date is required to proceed." & vbCRLF
                    End If
                Case Else
                End Select
            End If
        End If
    End If
    If [1401].StartsWith("C") And ([1401].Contains("RN") Or [1401].Contains("RP")) And ([2626].Contains("Retail") Or ([2626].Contains("Wholesale") And [@CX.DATE.SUBMISSION.ACCEPT] >= #7/7/2021#) Or ([2626]="Correspondent" And [TPO.X88]<>"Y" And [@CX.DATE.SUBMISSION.ACCEPT] >= #7/7/2021#)) And IsEmpty([Log.MS.Date.Funding]) Then
        
        'Old rule: RefiNow RefiPossible Req JM060221)
        Dim msg1 As String = ""
        
        'Retail @ Decision
        If [2626].Contains("Retail") And IsEmpty([Log.MS.Date.Decision]) Then
            If [#NTB.X7]>0 And [#3]>0 And [#NTB.X7]-[#3] < 0.500 Then
                msg1 = msg1 & "- Loan Program selected " & [1401] & ", is not eligible. RefiNow / RefiPossible loans must have a 50 bps reduction in rate." & vbCRLF
            End If
            If [#NTB.X22]>0 And [#NEWHUD.X217]>0 And [#NTB.X22]-[#NEWHUD.X217] < 50 Then
                msg1 = msg1 & "- Loan Program selected " & [1401] & ", is not eligible. RefiNow / RefiPossible loans must have a $50 reduction in monthly payment of principal, interest and insurance." & vbCRLF
            End If
            If Not IsEmpty([NTB.X1]) And Not IsEmpty([763]) And DateDiff("d",[@NTB.X1],[@763])<366 Then
                msg1 = msg1 & "- Loan Program selected " & [1401] & ", is not eligible. RefiNow / RefiPossible loans must be seasoned more than 12 months." & vbCRLF
            End If
            If Not IsEmpty([NTB.X1]) And Not IsEmpty([763]) And DateDiff("d",[@NTB.X1],[@763])>3660 Then
                msg1 = msg1 & "- Loan Program selected " & [1401] & ", is not eligible. RefiNow / RefiPossible loans must be seasoned for less than 120 months." & vbCRLF
            End If
            
            'Prior Loan Investor
            If [1401].Contains("RN") Then
                If [991]<>"FNM" Then
                    msg1 = msg1 & "- Loan Program selected " & [1401] & ", is not eligible based on the Prior Loan Investor. Please confirm and update the Prior Loan Investor or select another Loan Program" & vbCRLF
                End If
                If [1543]<>"DU" Then
                    msg1 = msg1 & "- Loan Program selected " & [1401] & ", is not eligible based on the Current AUS Type. Please confirm and update the Current AUS Type or select another Loan Program" & vbCRLF
                End If
            ElseIf [1401].Contains("RP") Then
                If [991]<>"FRE" Then
                    msg1 = msg1 & "- Loan Program selected " & [1401] & ", is not eligible based on the Prior Loan Investor. Please confirm and update the Prior Loan Investor or select another Loan Program" & vbCRLF
                End If
                If [1543]<>"LP" Then
                    msg1 = msg1 & "- Loan Program selected " & [1401] & ", is not eligible based on the Current AUS Type. Please confirm and update the Current AUS Type or select another Loan Program" & vbCRLF
                End If
            End If
            
            'Determine Conforming Limits based on State and Units
            Dim limit As Decimal
            'Limits effective by Estimated Closing Date (763): 2026 limits through 12/31/2026, 2027 limits from 1/1/2027 (PJA // MLD-10593)
            Dim nonContiguous As Boolean = ([14]="HI" Or [14]="AK" Or [14]="GU" Or [14]="VI")
            If Not IsEmpty([763]) And [@763] >= #1/1/2027# Then
                If nonContiguous Then
                    limit = Pick([#16]-1, 1283100, 1642875, 1985850, 2468025)
                Else
                    limit = Pick([#16]-1, 855400, 1095250, 1323900, 1645350)
                End If
            Else
                If nonContiguous Then
                    limit = Pick([#16]-1, 822375, 1053000, 1272750, 1581750)
                Else
                    limit = Pick([#16]-1, 548250, 702000, 848500, 1054500)
                End If
            End If
            If [3331]<>"Conforming" Or [#1109]>limit Then
                msg1 = msg1 & "- Conforming Loan must be indicated and/or Loan Amount cannot exceed the conforming loan limit of $" & limit & vbCRLF
            End If
            
        End If
        
        'Display Fail messages:
        If msg1 > "" Then
            FailMsg &= " - Milestone cannot be finished due to the following:" & vbCRLF & msg1
        End If
        
    End If
    
    'Old rule: Negative Income Validation (JM070621)
    Dim msg2 As String = ""
    
    If [1825]="2020" Then
        If [#FE0112]<0 Then
            msg2 = msg2 & "- Borr Current Total Mo Income (" & [FE0112] & ")" & vbCRLF
        End If
        
        If [#FE0312]<0 Then
            msg2 = msg2 & "- Borr Addtl Total Mo Income (" & [FE0312] & ")" & vbCRLF
        End If
        
        If [#URLA.X245]<0 Then
            msg2 = msg2 & "- Borr Previous Gross Mo Income (" & [URLA.X245] & ")" & vbCRLF
        End If
        
        If [#FE0212]<0 Then
            msg2 = msg2 & "- CoBorr Current Total Mo Income (" & [FE0212] & ")" & vbCRLF
        End If
        
        If [#FE0412]<0 Then
            msg2 = msg2 & "- CoBorr Addtl Total Mo Income (" & [FE0412] & ")" & vbCRLF
        End If
        
        If [#URLA.X246]<0 Then
            msg2 = msg2 & "- CoBorr Previous Gross Mo Income (" & [URLA.X246] & ")" & vbCRLF
        End If
        
    Else
        
        If [#910]<0 Then
            msg2 = msg2 & "- Borr Total Income (" & [910] & ")" & vbCRLF
        End If
        
        If [#911]<0 Then
            msg2 = msg2 & "- CoBorr Total Income (" & [911] & ")" & vbCRLF
        End If
        
        If [#736]<0 Then
            msg2 = msg2 & "- Total Mo Income (" & [736] & ")" & vbCRLF
        End If
        
    End If
    
    If msg2 > "" Then
        FailMsg &= "Total Income for Borrower(s) may not be negative. Please update the following income entries:" & vbCRLF & msg2
    End If
    If [14]="IL" And Match(LCase([13]),"cook","kane","peoria","will")>=0 And [1811]="PrimaryResidence" And ([2626].Contains("Retail") Or ([2626].Contains("Wholesale") And [@CX.DATE.SUBMISSION.ACCEPT] >= #8/13/2021#)) And IsEmpty([Log.MS.Date.Ready for Docs]) And [CX.ILANTIPRED.EXEMPT]<>"Y" Then
        
        'Old rule: IL Anti-Predatory Req (JM062121)
        Dim msg3 As String = ""
        
        'Certification required
        If [CX.ILAPLD.CERTIFIED]<>"Y" Then
            msg3 = msg3 & "- Certification that the Broker/Loan Officer has correctly submitted/resubmitted the current loan data to the APLD, is required. Go to the IL Anti-Predatory Requirements screen to review." & vbCRLF & vbCRLF
        End If
        
        'Validation of Input Alerts
        If [CX.ILAPLD.INPUTALERTS]<>"" Then
            msg3 = msg3 & [CX.ILAPLD.INPUTALERTS] & vbCRLF
        End If
        
        If msg3 > "" Then
            FailMsg &= "- " & msg3 & vbCRLF
        End If
    End If
End If
If isRetail Or isWhole Then
    If [14] = "TX" And [1172] = "Conventional" And [19].Contains("Refinance") And IsEmpty([Log.MS.Date.Funding]) Then
        
        'Old rule: St: TX Home Equity Loan Program Validation (JM061318)
        If [CX.TXCASHOUTHOMEEQUITY]="No" And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") Then
            FailMsg &= "- " & "This is not identified as a Texas Home Equity loan but a Texas Home Equity loan program was selected. Please select the correct loan program or change your answer to the Texas Home Equity question." & vbCRLF
        End If
        
        If [CX.TXCASHOUTHOMEEQUITY]="Yes" And Not [1401].Contains("TX") And [CX.TXHOMEEQUITY] <> "Y" And [CX.TX50F2] <> "Y"  Then
            FailMsg &= "- " & "This is a Texas Home Equity loan but the loan program selected is not a Texas Home Equity loan program. Please select the correct loan program or change your answer to the Texas Home Equity question." & vbCRLF
        End If
    End If
    If IsEmpty([Log.MS.Date.Funding]) And [CX.OVRIDEPYOFFCALCVAL]<>"Y" And [CX.CMSPAIDOFFLN]<>"" Then
        
        'Old rule: Payoff Amount and Calculated Payoff Total Validation (JM072120)
        If [#CX.PAYOFF.TOTAL]<>[#CX.PAYOFF.SUMOFCHRGSCREDS] Then
            FailMsg &= "- " & "Payoff Amount does not equal calculated total. Go to Payoff Request form and select Get Payoff Data" & vbCRLF
        End If
    End If
End If
If isWhole Or isCorr Then
    If [1401].Contains("100D") Then
        
        'Old rule: 100 Down Program Validation (JM041520)
        'MS Validation from Submittal to Funding (acceptable score is blank or >=580)
        If IsEmpty([Log.MS.Date.Decision]) And ([#VASUMM.X23]>0 And [#VASUMM.X23]<580) Then
            FailMsg &= "- " & "The $100 down program must not be used for FICOs of 579 and below" & vbCRLF
        End If
    End If
End If
If isRetail Or isWhole Or isCorr Then
    If [1401].Contains("TXCONVERT") Or [CX.TX50F2] = "Y" Then
        
        'Old rule: Cash Back Not Permitted on TX Conversion Refinance
        If [#142] < 0 Then
            FailMsg &= "- " & "TX Conversion Loans do not allow Cash-Out loans. Please update the Cash to Borrower before finishing the milestone." & vbCRLF
        End If
    End If
End If
If FailMsg <> "" Then
    Dim msgHead = "Please correct the following items before finishing this milestone:" & vbCRLF
    Fail(msgHead & FailMsg)
End If
