Dim FailMsg = ""
Dim count As Integer = 0

Dim appDt As Date = [@3142]
Dim drEmpty As Boolean = [@Log.MS.Date.Disclose Ready] = DateTime.MinValue
Dim fciEmpty As Boolean = [@Log.MS.Date.Final Conds In] = DateTime.MinValue
Dim fundEmpty As Boolean = [@Log.MS.Date.Funding] = DateTime.MinValue
Dim rfdEmpty As Boolean = [@Log.MS.Date.Ready for Docs] = DateTime.MinValue
Dim doEmpty As Boolean = [@Log.MS.Date.Docs Out] = DateTime.MinValue
Dim loanAmt As Decimal = [#1109]
Dim prog = [1401]
Dim state = [14]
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
Dim txHE = [CX.TXHOMEEQUITY] = "Y"
Dim tx50f2 = [CX.TX50F2] = "Y"
Dim PCnextdue As DateTime = DateTime.MinValue
Dim PCcurrMonth As Integer = DateTime.Today.Month
Dim PCcurrYear As Integer = DateTime.Today.Year
DateTime.TryParse([CX.PC.DEL.NEXT.DUE], PCnextdue)
Dim PCDueMo As Integer = PCnextdue.Month
Dim PCDueYr As Integer = PCnextdue.Year
Dim isSameMoYr = PCcurrMonth = PCDueMo And PCcurrYear = PCDueYr


If noChan Or isRetail Or isWhole Or isBrok Or isCorr Then
    If [2400] = "Y" Then
        'Old rule: Lock Monitoring
        'Failure Message for all channels except Correspondent
        If [CX.LOCKMONITOR] > " " And Not isCorr Then
            count = count + 1
            FailMsg &= count & ". The following Lock Monitoring Failures must be corrected:" & vbCRLF & [CX.LOCKMONITOR] & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If fciEmpty And [LOCKRATE.RATESTATUS]<>"Locked" And [CX.ASSUMPTION] <> "Y" Then
        'Old rule: 45. Final Conds In -- Lock Validation Prior to CD (JM080715)
        'Unlocked Loans Fail Msg - Updated 10/30/2020 TRodriguez
        count = count + 1
        If isCorr Then
            FailMsg &= count & ". Loan must be locked in order to complete the Final Conds In milestone." & vbCRLF & " " & vbCRLF
        Else
            FailMsg &= count & ". Loan must be locked in order to complete the Final Conds In milestone. This allows the lock information to be disclosed prior to issuing the CD at CTC." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If isFHA And [@3042] < #1/1/2017# Then
        'Old rule: FHA HB Limit Prior to 1-1-17 (JM122816)
        If ([#16]=1 And loanAmt>625500) Or ([#16]=2 And loanAmt>800775) Or ([#16]=3 And loanAmt>967950) Or ([#16]=4 And loanAmt>1202925) Then
            count = count + 1
            FailMsg &= count & ". This government loan with a case assigned date prior to January 1, 2017 cannot be higher than the previously set High Balance limit." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If isConv And [1543] = "DU" And ([1553] = "Condominium" Or [1553] = "Cooperative") Then
        'Old rule: FNMA Project Design Type (MM031517)
        If IsEmpty([ULDD.X182]) Then
            count = count + 1
            FailMsg &= count & ". Subject Property Project Classification on the ULDD Screen must be completed before completing this milestone." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If IsEmpty([Log.MS.Date.Clear to Close]) Then
        'Old rule: TQL Fraud Requirements (JG031018)
        'If TQL Report Status is empty, prevent milestone -- JGillis 3/10/18
        If IsEmpty([TQL.X81]) Then
            count = count + 1
            FailMsg &= count & ". TQL Fraud Report has not been run in system -- missing TQL Fraud Status.  Please re-run TQL Fraud Service Report on the TQL Services Tool in order to proceed.  Scores that are 700 or greater may be eligible for automated Quality Control Pass." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If isVA And isCashout And [364] <> "2204998351" Then
        'Old rule: VA Full Doc Refinance (JG21319)
        'For Type 1 VA-to-VA, must have 36 months recoup -- note using field 299 to identify these loans as Cashout Limited
        If [299] = "CashOutLimited" And [CX.NTB.EXISTINGLOAN.LOANTYPE] = "VA" And [#VASUMM.X27] >= 36 Then
            count = count + 1
            FailMsg &= count & ". Type 1 VA-to-VA refinances must have 36 months recoupment benefit.  Update recoupment benefit (lower rate, payment, etc.) in order to proceed." & vbCRLF & " " & vbCRLF
        End If
        'Old rule: VA Full Doc Refinance (JG21319)
        'Max 100% LTV Required
        If [#CX.NTB.NEWLOAN.LTV] > 100 Then
            count = count + 1
            FailMsg &= count & ". VA Full Document Refinance limited to 100% Total Loan to Value.  Correct TLTV in order to proceed." & vbCRLF & " " & vbCRLF
        End If
        'Old rule: VA Full Doc Refinance (JG21319)
        'Max 90% LTV when FICO <641 and 30-year term
        If [#353] > 90 And [#VASUMM.X23]<641 And [#4] = 360 And prog.StartsWith("V") Then
            count = count + 1
            FailMsg &= count & ". VA Cashout Refinance limited to 90%LTV when FICO is below 641 for standard balance 30-year term.  Correct LTV in order to proceed." & vbCRLF     & vbCRLF
            'Max 90% LTV if not 30-year term
        Else If [#353] > 90 And ([#4] < 360 Or prog.StartsWith("H")) Then
            count = count + 1
            FailMsg &= count & ". VA Cashout Refinance limited to 90% LTV if less than 30-year term or high balance product.  Correct LTV in order to proceed." & vbCRLF & " " & vbCRLF
            'Max 100% LTV  when FICO >640
        Else If [#353] > 100 Then
            count = count + 1
            FailMsg &= count & ". VA Cashout Refinance limited to 100%LTV when FICO is higher than 640.  Correct LTV in order to proceed." & vbCRLF & " " & vbCRLF
        End If
        'Old rule: VA Full Doc Refinance (JG21319)
        'Mortgage Payment History required if refinanced within 1 year
        If [#CX.NTB.DAYSSINCEREFI] < 366 And IsEmpty([Document.DateReceived.Credit - Verification of Mortgage/Rent]) Then
            count = count + 1
            FailMsg &= count & ". For loans being refinanced within 1 year from the date of closing of prior loan, a Mortgage Payment History is required. The Credit - Verification of Mortgage/Rent document is not present in the eFolder.  Please obtain the required document in order to proceed." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If [CX.COMP.BORRSFAIL] = "Y" And IsEmpty([FV.X358]) = False And [@MS.START] >= #6/12/2019# Then
        'Old rule: Borrower Added New Disclosures Required (TW4.25.19)
        count = count + 1
        FailMsg &= count & ". A borrower cannot be added to the loan after the CD has been disclosed.  All borrowers are required to receive an LE prior to the CD.  Please remove the added borrower(s) to proceed or cancel and re-submit the loan with all borrowers added" & vbCRLF & " " & vbCRLF
    End If
    
    If isVA And [MORNET.X67].Contains("Streamline") Then
        'Old rule: VA IRRRL Violations
        'IRRRL Warning Message
        Dim minratereduction As Decimal
        Dim msg1 As String =""
        Dim msg As String =""
        Dim maxLTV As Decimal
        Dim discpts As Decimal = [#CX.VAIRRRL.DISCPTSCALC]
        'Recoup and Rate Reduction Requirements
        If [VASUMM.X20]="Fixed" And [608]="Fixed" Then
            minratereduction = 0.5
            msg1 = "- VA IRRRL Net Tangible Benefit - Interest Rate Violation: " & vbCRLF & "If Fixed to Fixed, the min Interest Rate reduction is 0.5%"
        Else If [VASUMM.X20]="Fixed" And [608]="AdjustableRate" Then
            minratereduction = 2
            msg1 = "- VA IRRRL Net Tangible Benefit - Interest Rate Violation: " & vbCRLF & "If Fixed to ARM, the min Interest Rate reduction is 2.0%"
            'ARM to ARM and ARM to Fixed do no require rate reduction
        End If
        If minratereduction > 0 And minratereduction > ([#VASUMM.X16]-[#3]) Then
            msg = msg1 & vbCRLF
        End If
        'Max LTV Violation only applies for Fixed to ARM Loans
        If discpts <= 1 Then
            maxLTV = 100
        ElseIf discpts > 1 Then
            maxLTV = 90
        End If
        If [#353] > maxLTV And discpts > 0 And [608] = "AdjustableRate" And [VASUMM.X20]="Fixed" Then
            msg = msg & "- VA IRRRL Max LTV Violation on ARM Loans: " & vbCRLF & "Discount Points is " & discpts & ". Max LTV allowed is " & maxLTV & "%" & vbCRLF
        End If
        '36-mo max recoupment violation
        If [#VASUMM.X27] > 36 And [#VASUMM.X25] > 0 Then
            msg = msg & "- VA IRRRL 36-month maximum recoupment violation: Go to the VA IRRRL Comparison screen for details." & vbCRLF
        End If
        
        If msg > "" Then
            count = count + 1
            FailMsg &= count & ". VA IRRRL Violation/s found:" & vbCRLF & msg & vbCRLF 'msg,0,"VA IRRRL Violations"
        End If
    End If
    
    If state="IA" And [CX.IA.ORIGPASSFAIL]="Fail" And IsEmpty([Log.MS.Date.Funding Review]) And ([#16]=1 Or [#16]=2) And isPrimaryRes Then
        'Old rule: St: IA Origination Charges Exceeded (JM092419)
        count = count + 1
        FailMsg &= count & ". Origination charges have exceeded 1% of the Unpaid Principal Balance on a CMS to CMS Refinance or 2% of the Total Loan Amount on a Non-CMS to CMS Refinance." & vbCRLF & " " & vbCRLF
    End If
    
    If state="TX" And ((prog.Contains("TX") And Not prog.Contains("TXCONVERT")) Or (txHE And Not tx50f2)) And rfdEmpty Then
        'Old rule: St: TX AMC Fee Required (NT012720)
        'Do not allow fees over 2% TX HE Limit  TRodriguez 2.19.20
        If [#CX.TXHE2PCT.FEESOVER2PCTLIM]>0 Then
            count = count + 1
            FailMsg &= count & ". The TX Home Equity 2% fees limit is exceeded. Please review the fees on the TX Home Equity 2% Fees Limit worksheet screen." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If fciEmpty Then
        'Old rule: *COVID19 Closing
        'Prevent closings if Signer is Unavailable, Borrower/Seller Unavailable, or County Recorder is Ineligible
        Dim Msg As String = ""
        If [CX.CLOSING.AGENTSTATUS].contains("Unavailable") Then
            Msg = Msg & "- Closing Agent or Notary is not available to conduct signing.  See Closing Confirmation form for details" & vbCRLF
        End If
        If [CX.CLOSING.BORRSELLERSTATUS].contains("Unavailable") Then
            Msg = Msg & "- Borrower or Seller is not available to conduct signing.  See Closing Confirmation form for details" & vbCRLF
        End If
        If [CX.CLOSING.COUNTYSTATUS].contains("Ineligible") Then
            Msg = Msg & "- County Recorder office is closed and loan is not eligible to close.  See Closing Confirmation form for details" & vbCRLF
        End If
        If Msg <> "" Then
            count = count + 1
            FailMsg &= count & ". There is a Closing Confirmation Error:  " & vbCRLF & msg & vbCRLF
        End If
    End If
    
    If [CX.LO.ADV.1]<>"" Then
        'Old rule: Adverse Loans MS Stop (JM042920)
        count = count + 1
        FailMsg &= count & ". Adverse loans cannot be moved to the next milestone" & vbCRLF & " " & vbCRLF
    End If
    
    If prog.StartsWith("C") And (prog.Contains("RN") Or prog.Contains("RP")) And ((isRetail And appDt >= #6/17/2021#) Or (isWhole And [@CX.DATE.SUBMISSION.ACCEPT] >= #7/7/2021#) Or (isCorr And [TPO.X88]<>"Y" And [@CX.DATE.SUBMISSION.ACCEPT] >= #7/7/2021#)) And fundEmpty Then
        'Old rule: RefiNow RefiPossible Req JM060221)
        Dim msg As String = ""
        'Retail @ FCI
        If isRetail And fciEmpty Then
            If [#NTB.X7]>0 And [#3]>0 And [#NTB.X7]-[#3] < 0.500 Then
                msg = msg & "- Loan Program selected " & prog & ", is not eligible. RefiNow / RefiPossible loans must have a 50 bps reduction in rate." & vbCRLF
            End If
            If [#NTB.X22]>0 And [#NEWHUD.X217]>0 And [#NTB.X22]-[#NEWHUD.X217] < 50 Then
                msg = msg & "- Loan Program selected " & prog & ", is not eligible. RefiNow / RefiPossible loans must have a $50 reduction in monthly payment of principal, interest and insurance." & vbCRLF
            End If
            If Not IsEmpty([NTB.X1]) And Not IsEmpty([763]) And DateDiff("d",[@NTB.X1],[@763])<366 Then
                msg = msg & "- Loan Program selected " & prog & ", is not eligible. RefiNow / RefiPossible loans must be seasoned more than 12 months." & vbCRLF
            End If
            If Not IsEmpty([NTB.X1]) And Not IsEmpty([763]) And DateDiff("d",[@NTB.X1],[@763])>3660 Then
                msg = msg & "- Loan Program selected " & prog & ", is not eligible. RefiNow / RefiPossible loans must be seasoned for less than 120 months." & vbCRLF
            End If
            'Prior Loan Investor
            If prog.Contains("RN") Then
                If [991]<>"FNM" Then
                    msg = msg & "- Loan Program selected " & prog & ", is not eligible based on the Prior Loan Investor. Please confirm and update the Prior Loan Investor or select another Loan Program" & vbCRLF
                End If
                If [1543]<>"DU" Then
                    msg = msg & "- Loan Program selected " & prog & ", is not eligible based on the Current AUS Type. Please confirm and update the Current AUS Type or select another Loan Program" & vbCRLF
                End If
            ElseIf prog.Contains("RP") Then
                If [991]<>"FRE" Then
                    msg = msg & "- Loan Program selected " & prog & ", is not eligible based on the Prior Loan Investor. Please confirm and update the Prior Loan Investor or select another Loan Program" & vbCRLF
                End If
                If [1543]<>"LP" Then
                    msg = msg & "- Loan Program selected " & prog & ", is not eligible based on the Current AUS Type. Please confirm and update the Current AUS Type or select another Loan Program" & vbCRLF
                End If
            End If
            'Determine Conforming Limits based on State and Units
            Dim limit As Decimal
            'Limits effective by Estimated Closing Date (763): 2026 limits through 12/31/2026, 2027 limits from 1/1/2027 (PJA // MLD-10593)
            Dim nonContiguous As Boolean = (state="HI" Or state="AK" Or state="GU" Or state="VI")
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
            If [3331]<>"Conforming" Or loanAmt>limit Then
                msg = msg & "- Conforming Loan must be indicated and/or Loan Amount cannot exceed the conforming loan limit of $" & limit & vbCRLF
            End If
        End If
        'Display Fail messages:
        If msg > "" Then
            count = count + 1
            FailMsg &= count & ". Milestone cannot be finished due to the following:" & vbCRLF & msg & vbCRLF
        End If
    End If
    
    If [QM.X383]="Y" Then
        'Old rule: General QM Violation - APR Exceeds Threshold (TR062921)
        'Calculate APR threshold based on Loan Amount
        Dim threshold As Decimal
        
        If Not IsEmpty([3134])Then
            Select Case [#2]
            Case <=66155
                threshold=[#3134]+6.50
            Case 66156 To 110259
                threshold=[#3134]+3.50
                Case>=110260
                threshold=[#3134]+2.50
            Case Else
                threshold=0
            End Select
        End If
        If [1553].Contains("Manu") Or [1041].Contains("Manu") And [#2]<110260 Then
            threshold=[#3134]+6.5
        End If
        
        'Compare APR and APR threshold
        If [#QM.X381]>threshold Then
            count = count + 1
            FailMsg &= count & ". Current APR (" & [#QM.X381] & "%) exceeds the APR Threshold (" & threshold & "%) under new General QM for Conventional loans." & vbCRLF & " " & vbCRLF & "Loans with app date prior to 7/1/21 must fund by 7/31/21. Update the estimated closing date prior to 7/31/21 to proceed with current APR." & vbCRLF & " " & vbCRLF & "For all other loans you must reduce the Rate/Finance Charges to get lower APR under the threshold - New General QM Violation" & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If fciEmpty Then
        'Old rule: Negative Income Validation (JM070621)
        Dim msg As String = ""
        If [1825]="2020" Then
            If [#FE0112]<0 Then
                msg = msg & "- Borr Current Total Mo Income (" & [FE0112] & ")" & vbCRLF
            End If
            If [#FE0312]<0 Then
                msg = msg & "- Borr Addtl Total Mo Income (" & [FE0312] & ")" & vbCRLF
            End If
            If [#URLA.X245]<0 Then
                msg = msg & "- Borr Previous Gross Mo Income (" & [URLA.X245] & ")" & vbCRLF
            End If
            If [#FE0212]<0 Then
                msg = msg & "- CoBorr Current Total Mo Income (" & [FE0212] & ")" & vbCRLF
            End If
            If [#FE0412]<0 Then
                msg = msg & "- CoBorr Addtl Total Mo Income (" & [FE0412] & ")" & vbCRLF
            End If
            If [#URLA.X246]<0 Then
                msg = msg & "- CoBorr Previous Gross Mo Income (" & [URLA.X246] & ")" & vbCRLF
            End If
        Else
            If [#910]<0 Then
                msg = msg & "- Borr Total Income (" & [910] & ")" & vbCRLF
            End If
            If [#911]<0 Then
                msg = msg & "- CoBorr Total Income (" & [911] & ")" & vbCRLF
            End If
            If [#736]<0 Then
                msg = msg & "- Total Mo Income (" & [736] & ")" & vbCRLF
            End If
        End If
        
        If msg > "" Then
            count = count + 1
            FailMsg &= count & ". Total Income for Borrower(s) may not be negative. Please update the following income entries:" & vbCRLF & msg & vbCRLF
        End If
    End If
    
    If state="IL" And Match(LCase([13]),"cook","kane","peoria","will")>=0 And isPrimaryRes And ((isRetail And appDt >= #8/13/2021#) Or (isWhole And [@CX.DATE.SUBMISSION.ACCEPT] >= #8/13/2021#)) And rfdEmpty And [CX.ILANTIPRED.EXEMPT]<>"Y" Then
        'Old rule: IL Anti-Predatory Req (JM062121)
        Dim msg As String = ""
        'Certification required
        If [CX.ILAPLD.CERTIFIED]<>"Y" Then
            msg = msg & "- Certification that the Broker/Loan Officer has correctly submitted/resubmitted the current loan data to the APLD, is required. Go to the IL Anti-Predatory Requirements screen to review." & vbCRLF & " " & vbCRLF
        End If
        'Validation of Input Alerts
        If [CX.ILAPLD.INPUTALERTS]<>"" Then
            msg = msg & "- " & [CX.ILAPLD.INPUTALERTS] & vbCRLF & " " & vbCRLF
        End If
        If msg>"" Then
            count = count + 1
            FailMsg &= count & ". Please update the following IL Anti-Predatory Requirements in order to proceed:" & vbCRLF & msg & vbCRLF
        End If
    End If
End If

If noChan Or isRetail Or isWhole Or isBrok Then
    If isFHA And [1881] <> "C.Sec184" Then
        'Old rule: FHA ADP Codes
        '203H condo/non-condo --- added with MLD-9527
        If prog.Contains("203H") Then
            If isCondo And Not [1040].Contains("-734") Then
                count = count + 1
                FailMsg &= count & ". FHA Case Number does not have correct ADP Code.  For 203h loans on Condominiums, the Case Number should end in -734. Please correct in order to proceed." & vbCRLF & " " & vbCRLF
            Else If Not isCondo And Not [1041].Contains("-703") Then
                count = count + 1
                FailMsg &= count & ". FHA Case Number does not have correct ADP Code. For 203h loans that are not Condominiums, the Case Number should end in -703. Please correct in order to proceed." & vbCRLF & " " & vbCRLF
            End If
            '203k and buydowns on condo/non-condo
        Else If prog.Contains("203") Or [425] = "Y" Then
            If prog.Contains("203") And Not [1040].Contains("-702") Then
                count = count + 1
                FailMsg &= count & ". FHA Case Number does not have correct ADP Code.  For 203k loans, the Case Number should end in -702.  Please correct in order to proceed." & vbCRLF & " " & vbCRLF
            Else If [425] = "Y" And Not isCondo And Not [1040].Contains("-796") Then
                count = count + 1
                FailMsg &= count & ". FHA Case Number does not have correct ADP Code.  For Buydown loans that are not Condominiums, the Case Number should end in -796.  Please correct in order to proceed." & vbCRLF & " " & vbCRLF
            Else If [425] = "Y" And isCondo And Not [1040].Contains("-797") Then
                count = count + 1
                FailMsg &= count & ". FHA Case Number does not have correct ADP Code.  For Buydown loans on Condominiums, the Case Number should end in -797.  Please correct in order to proceed." & vbCRLF & " " & vbCRLF
            End If
            'Fix and ARM Condos and non-condos
        Else
            If [608] <> "AdjustableRate" And isCondo And Not [1040].Contains("-734") Then
                count = count + 1
                FailMsg &= count & ". FHA Case Number does not have correct ADP Code.  For Fixed Rate Condominiums, the Case Number should end in -734.  Please correct in order to proceed." & vbCRLF & " " & vbCRLF
            Else If [608] <> "AdjustableRate" And Not isCondo And Not [1040].Contains("-703") Then
                count = count + 1
                FailMsg &= count & ". FHA Case Number does not have correct ADP Code.  For Fixed Rate properties that are not Condominiums, the Case Number should end in -703.  Please correct in order to proceed." & vbCRLF & " " & vbCRLF
            Else If [608] = "AdjustableRate" And isCondo And Not [1040].Contains("-731") Then
                count = count + 1
                FailMsg &= count & ". FHA Case Number does not have correct ADP Code.  For ARM Rate Condominiums, the Case Number should end in -731.  Please correct in order to proceed." & vbCRLF & " " & vbCRLF
            Else If [608] = "AdjustableRate" And Not isCondo And Not [1040].Contains("-729") Then
                count = count + 1
                FailMsg &= count & ". FHA Case Number does not have correct ADP Code.  For ARM Rate properties that are not Condominiums, the Case Number should end in -729.  Please correct in order to proceed." & vbCRLF & " " & vbCRLF
            End If
        End If
    End If
    
    If Not prog.StartsWith("N") And (isFHA And Not ([1041] = "ManufacturedHousing" Or [1041] = "ManufacturedHomeCondoPUDCoOp" Or [1041] = "MHSelect") And Not ([1553] = "Manufactured Housing Single Wide" Or [1553] = "Manufactured Housing Multiwide")) Then
        'Old rule: QM Validations - 3% Points and Fee Test
        If [QM.X124] = "does" Then
            count = count + 1
            FailMsg &= count & ". QM 3% Fees Test has failed. Please review Qualification tab in the ATR/QM Management Screen" & vbCRLF & " " & vbCRLF
        End If
    End If
    
    'Commenting Out per MLD-9550: No longer needed
    'If fciEmpty And [CX.APPRAISALREQD]="Y" Then
    '    'Old rule: 45. Final Conds In -- Appraisal (BP 050114)
    '    If isRetail And IsEmpty([CX.AA.LPBY]) Then
    '        count = count + 1
    '        FailMsg &= count & ". Loan Processor must complete the Loan Processor Appraisal Analysis form before proceeding." & vbCRLF & " " & vbCRLF
    '    End If
    'End If
    
    If fciEmpty And [420] = "FirstLien" And (isNoCashout Or isCashout) Then
        'Old rule: Final Conds In - Refinance
        'Payment Seasoning Restrictions for Gov't Refinances
        'VA applies to all Refinances and FHA/USDA applies only to Streamline and Cashout Refis
        If isVA And Not isPurch And [CX.PROPERTY.FREECLEAR] <> "Y" And ([#CX.REFI.PAYMENTCOUNT] < 6 Or [#CX.REFISEASONEDDAYSCOUNT] < 210) Then
            count = count + 1
            FailMsg &= count & ". VA Refinance transactions require at least 6 payments made and at least 210 seasoned days in order to qualify. Please check the Payment Seasoning screen for more information." & vbCRLF & " " & vbCRLF
        ElseIf Not isConv And ([mornet.x67].contains("Streamline") Or isCashout) And [CX.PROPERTY.FREECLEAR] <> "Y" And ([#CX.REFI.PAYMENTCOUNT] < 6 Or [#CX.REFISEASONEDDAYSCOUNT] < 210) Then
            count = count + 1
            FailMsg &= count & ". FHA/USDA Streamline or Cashout Refinance transactions require at least 6 payments made and at least 210 seasoned days in order to qualify.  Please check the Payment Seasoning screen for more information." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If Not drEmpty And (state = "NY") And Not (isNoCashout Or isCashout) Then
        'Old rule: St: NY: CEMA for Refi Only (BP070314)
        If [CUST100FV] = "Y" Then
            count = count + 1
            FailMsg &= count & ". All CEMA loans in New York must be a Refinance not Purchase. Please correct." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If state="KS" Then
        'Old rule: St: KS Max Note Rate Validation (JM080714)
        If [#3]>14.99 Then
            count = count + 1
            FailMsg &= count & ". Note Rate cannot exceed 14.99%" & vbCRLF & " " & vbCRLF
        End If
    End If
    
    'Old rule: St: KS Max Loan-To-Value Validation (JM080714) - Eliminated per Jeff G
    
    If fciEmpty Then
        'Old rule: NMLS Format Validation (JM051615)
        Dim str As String
        str = [3238]
        
        If Not IsEmpty(str) And (str.Length()<4 Or  Not IsNumeric(str)) Then
            count = count + 1
            FailMsg &= count & ". Invalid NMLS number. The correct format must be at least 4 characters and should only contain numbers.  Please enter the correct NMLS number." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If isPurch And [CX.NOPRORATEDTAXES] <> "Y" And appDt >= #10/3/2015# And fciEmpty Then
        'Old rule: Seller Prorated Taxes Entry Requirement (JM121615)
        If [#L158]=0 And [#L164]=0 And [#L170]=0 And [#L175]=0 And [#L179]=0 And [#L183]=0 Then
            count = count + 1
            FailMsg &= count & ". At least one of the amounts in the Seller Prorated Taxes is required or the No Prorated Items checkbox must be checked in the Closing Credits_Optimized. form." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If appDt >= #10/3/2015# And [CX.TITLEONLYBORROWERS]="Yes" And fciEmpty And (isNoCashout Or isCashout) And isPrimaryRes Then
        'Old rule: Title Only Record Requirement at FCI (JM121015)
        If Not [TR0104].Contains("Title") And Not [TR0204].Contains ("Title") And Not [TR0304].Contains("Title") And Not [TR0404].Contains("Title") And Not [TR0504].Contains("Title") And Not [TR0604].Contains("Title") Then
            count = count + 1
            FailMsg &= count & ". At least one Title only record is required in the Borrower Information - Vesting screen" & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If [4000] = "" Then
        'Old rule: Missing Borrower Name Rule (PR12916)
        count = count + 1
        FailMsg &= count & ". Borrower's Name has been deleted, please add the missng borrower(s) back on the loan" & vbCRLF & " " & vbCRLF
    End If
    
    If (isNoCashout Or isCashout) And [CX.CMSPAIDOFFYESNO] = "Y" And [CX.CMSPAIDOFFLN] = "" Then
        'Old rule: CMS Paid Off Loan # Field (PR2316)
        count = count + 1
        FailMsg &= count & ". This is marked as a CMS (serviced) loan please enter the current CMS servicing loan number to be paid off found on the Pay Off statement." & vbCRLF & " " & vbCRLF
    End If
    
    If fciEmpty And isPurch Then
        'Old rule: 45. Final Conds In -- Purchase (JB040616)
        If [@CX.PROJECTEDCLOSING3] < TODAY Then
            count = count + 1
            FailMsg &= count & ". The estimated closing date is set to a past date.  Please update the date prior to completing the Final Conds In milestone." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If isFHA And [1881] <> "C.Sec184" And [#4] > 131 And Not prog.Contains("203") And (([#1198] < 133 And [#353] > 90) Or ([#1198] <> 132 And [#353] < 90.001)) Then
        'Old rule: FHA MI Cancellation Date Error
        count = count + 1
        FailMsg &= count & ". FHA Loan with LTV > 90% should have MI Cancellation Term equal to the Loan Term OR LTV <= 90% should have MI Cancellation Term equal to 11 years (132 months).  Update the MI calcaulation using GET MI button to correct in order to proceed." & vbCRLF & " " & vbCRLF
    End If
    
    If ([541].StartsWith("A") Or [541].StartsWith("V") Or [541] = "Yes") And [CX.FLOODIMPOUNDWAIVED]<>"Y" And fundEmpty Then
        'Old rule: Flood Insurance Impound Validation (JM111716)
        If (IsEmpty([1388]) Or IsEmpty([235]) Or IsEmpty([HUD0144])) And [1825]<>"2020" Then
            count = count + 1
            FailMsg &= count & ". Property is in Flood Zone and Flood Insurance has not been impounded. Return to 2015 Itemization and input Flood Insurance in 1006. Flood Ins. Reserve." & vbCRLF & " " & vbCRLF
        ElseIf (IsEmpty([341]) Or IsEmpty([254]) Or IsEmpty([HUD0148])) And [1825]="2020" Then
            count = count + 1
            FailMsg &= count & ". Property is in Flood Zone and Flood Insurance has not been impounded. Return to 2015 Itemization and input Flood Insurance in 1009." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If (isVA Or isFHA) And [CX.PACE] = "Y" And fundEmpty Then
        'Old rule: PACE Hardstop (JM122616)
        If ([1628]="PACE" And [1631]=Nothing) Or ([660]="PACE" And [658]=Nothing) Or ([661]="PACE" And [659]=Nothing) Then
            count = count + 1
            FailMsg &= count & ". This loan has a PACE obligation which requires an Impound. Please go to Itemization and input the required number of months and amount." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If fciEmpty And [CX.FHATOFHA]="Y" And isFHA And (isNoCashout Or isCashout) Then
        'Old rule: Refinance Authorization No MIP Refund Validation FCI (JM020217)
        If [#L145]=0 And [CX.NOMIPREFUNDREMAINING]<>"Y" Then
            count = count + 1
            FailMsg &= count & ". Please validate the Refinance Authorization Screen information to ensure the MIP Refund is properly calculated prior to submitting to Underwriting for Clear to Close." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If [CX.FHATOFHA]="Y" And IsEmpty([Log.MS.Date.Clear to Close]) And [CX.NOMIPREFUNDREMAINING]<>"Y" And isFHA And (isNoCashout Or isCashout) Then
        'Old rule: Refinance Auth 1st and 2nd UnEarned UFMIP to CTC (JM020317)
        If IsEmpty([CX.1STMIPREFUNDAMT]) Or IsEmpty([CX.2NDMIPREFUNDAMT]) Then
            count = count + 1
            FailMsg &= count & ". 1st and 2nd Unearned UFMIP amounts required. Please enter the amounts on the Refinance Authorization screen" & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If state="TN" And (isNoCashout Or isCashout) And fciEmpty Then
        'Old rule: St: TN Recording Info Reqd Fields at FCI (JM060617)
        If ([DISCLOSURE.X1135]="" And [DISCLOSURE.X1136]="") Or ([DISCLOSURE.X1137]="" Or [DISCLOSURE.X1138]="" Or [DISCLOSURE.X1139]="" Or [DISCLOSURE.X1140]="") Then
            count = count + 1
            FailMsg &= count & ". TN Original Recording Information is required. Go to Account Management, Closing Summary, or Loan Processing Summary Title Information section to complete the required fields." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If [#390] <> [#2402] + [#2403] + [#2404] - [#587] Then
        'Old rule: Recording Fee Validation (JG61717)
        count = count + 1
        FailMsg &= count & ". Total of Borrower and Seller Amount of Recording Fee must match the amount itemized in the Recording Fee Itemization window.  Update the entries for Deed, Mortgage, and Releases to match the Total Borrower and Seller amounts in order to proceed." & vbCRLF & " " & vbCRLF
    End If
    
    If fciEmpty Then
        'Old rule: 45. Final Conds In -- 900 Section Requirements (JB62717)
        Dim msg As String = ""
        
        If [#L251]=0 And [#642]>0 Then
            msg = msg & "- 903. Homeowner's Insurance" & vbCRLF
        End If
        
        If [#NEWHUD2.X4397]=0 And [#NEWHUD.X591]<>0 Then
            msg = msg & "- 904. Property Taxes" & vbCRLF
        End If
        
        If [#NEWHUD2.X4399]=0 And [#643]<>0 Then
            msg = msg & "- 906. Flood Insurance" & vbCRLF
        End If
        
        If [#NEWHUD2.X4401]=0 And [#L260]<>0 Then
            msg = msg & "- 907. " & [L259] & vbCRLF
        End If
        
        If [#NEWHUD2.X4403]=0 And [#1667]<>0 Then
            msg = msg & "- 908. " & [1666] & vbCRLF
        End If
        
        If [#NEWHUD2.X4405]=0 And [#NEWHUD.X592]<>0 Then
            msg = msg & "- 909. " & [NEWHUD.X583] & vbCRLF
        End If
        
        If [#NEWHUD2.X4407]=0 And [#NEWHUD.X593]<>0 Then
            msg = msg & "- 910. " & [NEWHUD.X584] & vbCRLF
        End If
        
        If [#NEWHUD2.X4409]=0 And [#NEWHUD.X1588]<>0 Then
            msg = msg & "- 911. " & [NEWHUD.X1586] & vbCRLF
        End If
        
        If [#NEWHUD2.X4411]=0 And [#NEWHUD.X1596]<>0 Then
            msg = msg & "- 912. " & [NEWHUD.X1594] & vbCRLF
        End If
        
        If msg > "" Then
            count = count + 1
            FailMsg &= count & ". Missing no. of months entry in the following fee/s:" & vbCRLF & msg & vbCRLF
        End If
    End If
    
    If fciEmpty Then
        'Old rule: Final Conds In
        'UFMIP cannot be paid by seller
        If [#562] > 0.00 Then
            count = count + 1
            FailMsg &= count & ". The UFMIP cannot be paid by the seller.  Line 902 of the Itemization shows all or part of the UFMIP as being paid by the seller.  Please correct this prior to completing the milestone." & vbCRLF & " " & vbCRLF
        End If
        'UFMIP cannot be marked as paid by "Other"
        If [SYS.X305] = "Other" Then
            count = count + 1
            FailMsg &= count & ". The UFMIP cannot be set as paid by Other. Line 902 of the Itemization currently shows the fee as being paid by Other.  Please correct this prior to completing the milestone." & vbCRLF & " " & vbCRLF
        End If
        
        'Old rule: Final Conds In
        Dim msg As String = ""
        
        'Missing Primary Appraisal-Initial info
        'Added SecondLien logic (MLD-9683)
        If [420] = "FirstLien" Or ([420] = "SecondLien" And  [CX.PROPERTYPIWELIGIBLE] = "N")
            If Not IsEmpty([Document.DateReceived.Appraisal]) Then
                If IsEmpty([3624]) Then
                    msg = msg & "- Appraisal-Initial Sent to Borrower Date" & vbCRLF
                End If
                If IsEmpty([CX.APPRAISALDISCMETHOD]) Then
                    msg = msg & "- Appraisal-Initial Delivery Method" & vbCRLF
                End If
            End If
        End If
        
        'Missing 2nd Appraisal Sent Date And Method
        If Not IsEmpty([CX.APPRAISAL2NDRECEIVED]) Then
            If IsEmpty([3857]) Then
                msg = msg & "- 2nd Appraisal Sent to Borrower Date" & vbCRLF
            End If
            If IsEmpty([CX.APPRAISAL2NDDISCMETHOD]) Then
                msg = msg & "- 2nd Appraisal Delivery Method" & vbCRLF
            End If
        End If
        
        'Missing Appraisal Review Sent and Method
        If [420] = "FirstLien" And Not IsEmpty([Document.DateReceived.Appraisal - Review Report]) Then
            If IsEmpty([CX.APPRREVIEWSENT])
                msg = msg & "- Appraisal Review Report Sent to Borrower Date" & vbCRLF
            End If
            If IsEmpty([CX.APPRAISALREVDISCMETHOD]) Then
                msg = msg & "- Appraisal Review Report Delivery Method" & vbCRLF
            End If
        End If
        
        'Missing AVM info
        If Not IsEmpty([Document.DateReceived.AVM]) Then
            If IsEmpty([3858]) Then
                msg = msg & "- AVM Sent to Borrower Date" & vbCRLF
            End If
            If IsEmpty([CX.AVMDISCMETHOD]) Then
                msg = msg & "- AVM Delivery Method" & vbCRLF
            End If
        End If
        
        If msg > "" Then
            count = count + 1
            FailMsg &= count & ". Please complete the following missing information in the Valuation Disclosure Tracking Form prior to completing the milestone:" & vbCRLF & msg & vbCRLF
        End If
    End If
    
    If [LE2.X28] <> "Y" And fundEmpty Then
        'Old rule: Payoff Cannot Be Empty (CT080117)
        If [#L85]>0 And ([L84]="" Or [L84].ToLower.contains("payoff")) Then
            count = count + 1
            FailMsg &= count & ". Payoff must contain a proper Payee Name. Go to CD Page 3 to process the Payoffs & Payment." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If state="AK" And (isNoCashout Or isCashout) And fundEmpty And Left(prog,1)<>"S" Then
        
        'Old rule: St: AK Borrower Benefit WS Req Fields (JM081517)
        If IsEmpty([NTB.X1]) Then
            count = count + 1
            FailMsg &= count & ". For Alaska Refinance, the existing loan note date is required. Go to Net Tangible Benefit to input the date." & vbCRLF & " " & vbCRLF
        End If
        
        If Abs(DateDiff("m", [NTB.X1], [748]))<=12 And Abs(DateDiff("m", [NTB.X1], [748]))<>0 Then
            If [#NTB.X2]=0 Or [#NTB.X3]=0 Or [NTB.X5]="" Or [#NTB.X7]=0 Or [#NTB.X22]=0 Then
                count = count + 1
                FailMsg &= count & ". For Alaska Refinance, net tangible benefit must be completed if refinancing within 12 months." & vbCRLF & " " & vbCRLF
            End If
        End If
    End If
    
    If (prog.StartsWith("J") Or prog.StartsWith("N")Or prog.StartsWith("S")) And [CX.OVERRIDE.COMPLIANCE.RULES]<>"Y" Then
        'Old rule: Compliance Failure Hard Stop Non Agency (JG12192017)
        Dim msg As String = ""
        
        'Allow QM Fail for all Non-Prime and I/O for Jumbo Updated 2/2/18 JGillis
        'Updated logic, added messaging JMarcelo 4-24-19
        If Left(prog,1) = "N" Or (Left(prog,1) = "J" And [#1177] > 0) Then
            If [COMPLIANCEREVIEW.X5] = "FAIL" Then
                msg = msg & "- Enterprise Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X6] = "FAIL" Then
                msg = msg & "- GSE Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X7] = "FAIL" Then
                msg = msg & "- High Cost Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X8] = "FAIL" Then
                msg = msg & "- HMDA Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X9] = "FAIL" And [CX.OVERRIDE.LICENSE]<>"Y" Then
                msg = msg & "- License Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X10] = "FAIL" Then
                msg = msg & "- OFAC Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X11] = "FAIL" Then
                msg = msg & "- Other Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X12] = "FAIL" And [CX.OVERRIDE.LICENSE]<>"Y" Then
                msg = msg & "- State Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X13] = "FAIL" Then
                msg = msg & "- TILA ROR Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X14] = "FAIL" Then
                msg = msg & "- TILA Tolerance Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X16] = "FAIL" Then
                msg = msg & "- HPML Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X17] = "FAIL" And [CX.OVERRIDE.NMLS]<>"Y" Then
                msg = msg & "- NMLS Result" & vbCRLF
            End If
            
            If Left(prog,1) = "N" Then
                If [COMPLIANCEREVIEW.X18] = "FAIL" Then
                    'do nothing
                End If
            Else
                If [COMPLIANCEREVIEW.X18] = "FAIL" Then
                    msg = msg & "- ATR/QM Result" & vbCRLF
                End If
            End If
        Else
            'No FAILS if not a Non-QM Eligible Loan
            If [COMPLIANCEREVIEW.X1] = "FAIL" Then
                count = count + 1
                FailMsg &= count & ". Milestone cannot be completed with a compliance failure. Correct Compliance Review FAIL in order to proceed." & vbCRLF & " " & vbCRLF
            End If
        End If
        
        If msg>"" Then
            count = count + 1
            FailMsg &= count & ". For Non-QM loans, a milestone cannot be completed with a compliance failure other than ATR/QM FAIL. Correct Compliance Review FAIL in order to proceed:" & vbCRLF & msg & vbCRLF
        End If
    End If
    
    If Not prog.StartsWith("J") And Not prog.StartsWith("N") And Not prog.StartsWith("S") And [CX.OVERRIDE.COMPLIANCE.RULES]<>"Y" Then
        'Old rule: Compliance Failure Hard Stop (JB120314)
        
        'Compliance Review Milestone Tests Update 2/20/18 JGillis to handle various exceptions
        'Updated logic, added messaging JMarcelo 4-24-19
        Dim msg As String
        
        'Require compliance pass on all tests for FHA, USDA, and Conv
        If Not isVA Then
            If [COMPLIANCEREVIEW.X4] = "FAIL" Then
                msg = msg & "- CRAx Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X5] = "FAIL" Then
                msg = msg & "- Enterprise Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X6] = "FAIL" Then
                msg = msg & "- GSE Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X7] = "FAIL" Then
                msg = msg & "- High Cost Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X8] = "FAIL" Then
                msg = msg & "- HMDA Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X9] = "FAIL" And [CX.OVERRIDE.LICENSE]<>"Y" Then
                msg = msg & "- License Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X10] = "FAIL" Then
                msg = msg & "- OFAC Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X11] = "FAIL" Then
                msg = msg & "- Other Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X12] = "FAIL" And [CX.OVERRIDE.LICENSE]<>"Y" Then
                msg = msg & "- State Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X13] = "FAIL" Then
                msg = msg & "- TILA ROR Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X14] = "FAIL" Then
                msg = msg & "- TILA Tolerance Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X16] = "FAIL" Then
                msg = msg & "- HPML Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X17] = "FAIL" And [CX.OVERRIDE.NMLS]<>"Y" Then
                msg = msg & "- NMLS Result" & vbCRLF
            End If
            If isFHA And ([1553].Contains("Manufactured") Or [1041].Contains("Manufactured") Or [1041]="MHSelect") Then
                If [COMPLIANCEREVIEW.X18] = "FAIL" Then
                    'do nothing
                End If
            Else
                If [COMPLIANCEREVIEW.X18] = "FAIL" Then
                    msg = msg & "- ATR/QM Result" & vbCRLF
                End If
            End If
            'Require compliance pass on all tests for VA
        ElseIf isVA Then
            If [COMPLIANCEREVIEW.X4] = "FAIL" Then
                msg = msg & "- CRAx Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X5] = "FAIL" Then
                msg = msg & "- Enterprise Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X6] = "FAIL" Then
                msg = msg & "- GSE Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X7] = "FAIL" Then
                msg = msg & "- High Cost Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X8] = "FAIL" Then
                msg = msg & "- HMDA Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X9] = "FAIL" And [CX.OVERRIDE.LICENSE]<>"Y" Then
                msg = msg & "- License Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X10] = "FAIL" Then
                msg = msg & "- OFAC Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X11] = "FAIL" Then
                msg = msg & "- Other Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X12] = "FAIL" And [CX.OVERRIDE.LICENSE]<>"Y" Then
                msg = msg & "- State Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X13] = "FAIL" Then
                msg = msg & "- TILA ROR Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X14] = "FAIL" Then
                msg = msg & "- TILA Tolerance Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X16] = "FAIL" Then
                msg = msg & "- HPML Result" & vbCRLF
            End If
            If [COMPLIANCEREVIEW.X17] = "FAIL" And [CX.OVERRIDE.NMLS]<>"Y" Then
                msg = msg & "- NMLS Result" & vbCRLF
            End If
            If [MORNET.X67].Contains("Full") Then
                If [COMPLIANCEREVIEW.X18] = "FAIL" Then
                    'do nothing
                End If
            Else
                If [COMPLIANCEREVIEW.X18] = "FAIL" Then
                    msg = msg & "- ATR/QM Result" & vbCRLF
                End If
            End If
        End If
        
        If msg>"" Then
            count = count + 1
            FailMsg &= count & ". Milestone cannot be completed with a compliance failure:" & vbCRLF & msg & vbCRLF
        End If
    End If
    
    If prog.StartsWith("J") And [CX.PRINCIPALREDUCTIONEXCEPT]<>"Y" And fundEmpty Then
        'Old rule: Jumbo Chase - Principal Reduction Limit (JM051618)
        If [CX.ALTCDPYMTREDOVER2500]="Y" Or  [#L89]>2500 Then
            count = count + 1
            FailMsg &= count & ". Principal Reduction is limited to $2500.00 on Jumbo loans." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If rfdEmpty And isPurch And [CX.NOSELLERAGENT]<>"Y" And appDt >= #10/3/2015# Then
        'Old rule: Real Estate Seller Agent Contact FCI Req (JM070219)
        If ([CX.NOBUYERAGENT] = "Y" Or [CX.NOSELLERAGENT] = "Y") And [CX.NOBUYERSELLERAGENT]="" Then
            count = count + 1
            FailMsg &= count & ". No Buyer Agent or No Seller Agent flag requires a reason. Please go to the Real Estate Brokers Information screen and select a reason from the dropdown." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If rfdEmpty And isPurch And [CX.NOBUYERAGENT]<>"Y" And appDt >= #10/3/2015# Then
        'Old rule: Real Estate Buyers Agent Contact FCI Req (JM070219)
        If ([CX.NOBUYERAGENT] = "Y" Or [CX.NOSELLERAGENT] = "Y") And [CX.NOBUYERSELLERAGENT]="" Then
            count = count + 1
            FailMsg &= count & ". No Buyer Agent or No Seller Agent flag requires a reason. Please go to the Real Estate Brokers Information screen and select a reason from the dropdown." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If isVA And isRefi And [CX.NTB.TESTRESULT] <> "Yes" And [MORNET.X67] = "FullDocumentation" Then
        'Old rule: VA Full Doc Refinance NTB Test must Pass (JM100319)
        count = count + 1
        FailMsg &= count & ". The Net Tangible Benefit test for a VA Refinance did not pass. Go to the Net Tangible Benefit form to update information and confirm that loan passes the Net Tangible Benefit test in order to proceed" & vbCRLF & " " & vbCRLF
    End If
    
    If isPrimaryRes And [S32DISC.X51] = "does" Then
        'Old rule: Section 32 Failure Hard Stop (JB011215)
        'hard stop for section 32 failure
        count = count + 1
        FailMsg &= count & ". This loan exceeds the APR or Fees threshold for Section 32 HOEPA.  Please make the appropriate changes to the interest rate or loan fees in order to proceed." & vbCRLF & " " & vbCRLF
    End If
End If

If noChan Or isWhole Then
    'Updated to exclude DSCR per MLD-9449
    If [LCP.X1] = "Lender Paid" And fciEmpty And [CX.MUS.INCTYPE] <> "Investor - DSCR"  Then
        'Old rule: 45. Final Conds In -- AntiSteering (KS071217)
        If [CX.ANTISTEERSTATUS] <> "PASS" Then
            count = count + 1
            FailMsg &= count & ". The Anti-Steering form must be completed with a Pass result. Please complete the Anti-Steering form and ensure that there is a valid Anti-Steering Disclosure in file." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If ([541].StartsWith("A") Or [541].StartsWith("V")) And [NEWHUD.X338] <> "Y"And [NEWHUD.X342] <> "Y" And [CX.FLOODIMPOUNDWAIVED] <> "Y" Then
        'Old rule: Flood Insurance Escrow Required Wholesale (MM090116))
        count = count + 1
        FailMsg &= count & ". Flood Insurance in Zones A or V. This loan requires escrow/impound for Flood Insurance." & vbCRLF & " " & vbCRLF
    End If
End If

If isRetail Then
    If doEmpty And state="TX" And (prog.Contains("TX") Or txHE Or tx50f2) And isConv And (isNoCashout Or isCashout) And isPrimaryRes Then
        'Old rule: St: TX - Home Equity at Docs Out (BP082514)
        If [@748] < [@CUST99FV] Then
            count = count + 1
            FailMsg &= count & ". Loan Program is TX - Home Equity.  The Closing Date must be at least 12 days AFTER the Borrower has received the 'TX - Notice Concerning Extensions of Credit' document.  Please review Disclosure Tracking for the Borrower Received Date." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    'Old rule: St: TX - Home Equity Max Loan Amount (JM100214) - Eliminated per Jeff G
    
    If (txHE Or tx50f2) And ([#353] > 80 Or [#976] > 80) Then
        'Old rule: St: TX - Home Equity NoCashOut LTV/CLTV Check (JM100214) - updated Advanced Condition per Jeff G
        count = count + 1
        FailMsg &= count & ". Max LTV / LTV for a No Cash Out TX Home Equity loan is 80%.  Please correct to Finish the current Milestone." & vbCRLF & " " & vbCRLF
    End If
    
    If state="TX" And (prog.Contains("TX") Or txHE Or tx50f2) And isConv And (isNoCashout Or isCashout) And Not isPrimaryRes Then
        'Old rule: St: TX - Home Equity Occupancy Check (BP082614) - updated Advanced Condition per Jeff G
        If Not isPrimaryRes Then
            count = count + 1
            FailMsg &= count & ". Occupancy for Texas Home Equity Loan Program MUST be Primary Only. Please correct Occupancy Type to continue." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    'Old rule: St: TX - Home Equity CashOut ARM LTV/CLTV Check (JM100214) - Eliminated per Jeff G
    
    'Old rule: St: TX - Home Equity CashOut Fixed LTV/CLTV Check (JM100214) - Eliminated per Jeff G
    
    If state="NY" And (isNoCashout Or isCashout) And [CX.NY.CEMA] = "Yes" Then
        'Old rule: NY CEMA - Collateral Requested Date Requirement FCI (JM020417)
        If IsEmpty([CX.COLLATERALREQUESTEDDATE]) Then
            count = count + 1
            FailMsg &= count & ". CEMA loans require the original loan Collateral to be released from the original Lender. Contact the original Lender to request the Collateral and update the NY CEMA screen." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If prog.StartsWith("J") And (prog.Contains("51") Or prog.Contains("56") Or [#1177] > 0) And Not IsEmpty([761]) And [CX.HPMLFLAG] = "does" And (drEmpty Or [@Log.MS.Date.Disclose Ready]>=#5/21/2018#) Then
        'Old rule: Chase Investor cannot exceed the HPML threshold (JM052118)
        count = count + 1
        FailMsg &= count & ". Loans where Chase is the Investor cannot exceed the HPML threshold. Please review the HPML Details form and reduce the APR before finishing the milestone." & vbCRLF & " " & vbCRLF
    End If
    
    If rfdEmpty And [CX.CR.AUTH.3]<>"Y" Then
        'Old rule: Credit Authorization Consent completion required (JM042419)
        count = count + 1
        FailMsg &= count & ". Credit Authorization Consent completion required for all individual borrowers. Please obtain consent to pull credit for each individual borrower and complete consent checkboxes in Credit Authorization screen." & vbCRLF & " " & vbCRLF
    End If
    
    If [3659]="Non-Credit Qualifying" And fciEmpty Then
        'Old rule: Credit Reference and Report Non-Credit Qualifying Req (JM102519)
        If fciEmpty Then
            If [300]=Nothing And Not IsEmpty([Document.DateReceived.Credit Report]) Then
                count = count + 1
                FailMsg &= count & ". A Credit Report exists in the eFolder, please select 'Import Liabilities' to populate a Credit Reference Number." & vbCRLF & " " & vbCRLF
            End If
            If [300]<>Nothing And IsEmpty([Document.DateReceived.Credit Report]) Then
                count = count + 1
                FailMsg &= count & ". A Credit Reference Number exists, but there is no attachment to Credit Report document. Please attach the Credit Report in the eFolder." & vbCRLF & " " & vbCRLF
            End If
        End If
    End If
    
    If [CX.VVOE.DATACHECKMSG] <> "" Then
        'Old rule: Retail only VVOE Validation (JM090517)
        count = count + 1
        FailMsg &= count & ". VVOE validation has not been completed. Make sure all borrowers' employment information has been verified in the VVOE screen." & vbCRLF & " " & vbCRLF
    End If
    
    If state = "GA" And rfdEmpty And [@Log.MS.Date.Disclose Ready] > #6/18/2023# Then
        'Old rule: St: GA Notice of Right to Select Attorney Retail Only
        If [CX.SC.VALIDATION] <> "" And [CX.SC.OVERRIDECOMMENTS] = "" Then
            count = count + 1
            FailMsg &= count & ". Validation error messages are present in the GA Notice of Right to Select Attorney form. Please address before advancing the milestone." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If state = "TN" And [420] = "SecondLien" And (appDt = DateTime.MinValue Or appDt >= #11/7/2024#) Then
        'Old rule: TN - Second Lien Paid to Lender Fees
        If [CX.CALC.SEC800.PAIDTO.LENDER] = "Y" Then
            count = count + 1
            FailMsg &= count & ". 800 Section Lender fees are prohibited on TN Second Lien loans." & vbCRLF & " " & vbCRLF
        End If
    End If
    
End If

If isWhole Or isCorr Then
    If fciEmpty Then
        'Old rule: 45. Final Conds In -- Prefrd Broker Aprvl Rating Req'd (JM21815)
        If [TPO.X27]="2" Or [TPO.X27]="Restricted" Then
            count = count + 1
            FailMsg &= count & ". This Broker/Seller has been restricted from proceeding with any loans.  Loan cannot proceed with a Restricted Rating.  Contact Client Administration with any questions." & vbCRLF & " " & vbCRLF
        Else If [TPO.X27]="4" Or [TPO.X27]="Pending Recertification" Then
            count = count + 1
            FailMsg &= count & ". Contact the Account Executive immediately as the Broker/Seller must complete recertification prior to proceeding with this milestone." & vbCRLF & " " & vbCRLF
        Else If [TPO.X27]="3" Or [TPO.X27]="Early Access" Then
            count = count + 1
            FailMsg &= count & ". Contact the Account executive immediately as the Broker must complete their Broker/Seller approval requirements prior to proceeding with this milestone." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If prog.Contains("100D") Then
        'Old rule: 100 Down Program Validation (JM041520)
        'MS Validation from Submittal to Funding (acceptable score is blank or >=580)
        If fciEmpty And ([#VASUMM.X23]>0 And [#VASUMM.X23]<580) Then
            count = count + 1
            FailMsg &= count & ". The $100 down program must not be used for FICOs of 579 and below" & vbCRLF & " " & vbCRLF
        End If
    End If
End If

If isWhole Then
    If state="LA" Then
        'Old rules: LA Broker AUS Fee Max Amt (Broker Disc) / LA Broker AUS Fee Max Amt (Wholesale)
        If [#349]>25 Then
            count = count + 1
            FailMsg &= count & ". Broker AUS Fee maximum amount is $25.00. Please correct entry on Itemization line 815 and try again." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If ([LCP.X1]="Lender Paid" And [NEWHUD.X1718]="N") Or ([LCP.X1]="Borrower Paid" And [NEWHUD.X1718]="Y") Then
        'Old rule: LO Compensation Validation (JM101716)
        count = count + 1
        FailMsg &= count & ". Broker Compensation is not properly entered in the 2015 Itemization. Loan Set up must correct and disclose." & vbCRLF & " " & vbCRLF
    End If
    
    If fciEmpty And Not IsEmpty([CX.FRAUDAUDITRECEIVEDDATE]) Then
        'Old rule: Loan Participants WSL (PR62117)
        If [CX.LDPGSA.MISSEDCHECKBOXES]<>"" Then
            count = count + 1
            FailMsg &= count & ". The following unchecked Loan Participants must be addressed. Required names must be entered and then Fraud Report must be run in order to check the boxes:" & VbCrlf & [CX.LDPGSA.MISSEDCHECKBOXES] & vbCRLF & " " & vbCRLF
        Else
            'Do Nothing
        End If
    End If
    
    If fciEmpty Then
        'Old rule: 45. Final Conds In -- WSL (PR62117)
        If [1393] <> "" Then
            count = count + 1
            FailMsg &= count & ". Loan Status - field 1393 - must be set to Active Loan in order for this milestone to be completed." & vbCRLF & " " & vbCRLF
        End If
        
        'Fraud report required in eFolder using either Fraud or Fraud/Audit Services document name  JGillis 3/11/18
        If IsEmpty([Document.DateReceived.Fraud/Audit Services]) And IsEmpty([Document.DateReceived.Fraud]) Then
            count = count + 1
            FailMsg &= count & ". Fraud report has not been placed in eFolder and is required in order to proceed.  Please run TQL Fraud report and add to eFolder under the Fraud document label to proceed." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If state="NY" And (isNoCashout Or isCashout) And [CX.NY.CEMA] = "Yes" And [@Log.MS.Date.Disclose Ready] >= #8/1/2017# And [@MS.START] >= #9/21/2017# Then
        'Old rule: NY CEMA WSL- Collateral Requested Date Req FCI (JM080317)
        If IsEmpty([CX.COLLATERALREQUESTEDDATE]) Then
            count = count + 1
            FailMsg &= count & ". CEMA loans require the original loan Collateral to be released from the original Lender. Contact the original Lender to request the Collateral and update the NY CEMA screen." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If Not IsEmpty([761]) And [CX.ANTISTEERSTATUS] = "FAIL" And rfdEmpty Then
        'Old rule: Anti-Steering Validation Req (JM050118)
        count = count + 1
        FailMsg &= count & ". Anti-Steering Disclosure status must PASS. Please address any fail message(s) within the Anti-Steering Disclosure form prior to finishing this milestone" & vbCRLF & " " & vbCRLF
    End If
    
    If state="CA" And [CX.CFLVALIDATION] = "FAIL" And [ORGID]<>"70000" And (IsEmpty([CX.DATE.SUBMISSION.ACCEPT]) Or [@CX.DATE.SUBMISSION.ACCEPT]>=#5/17/2018#) Then
        'Old rule: CFL Validation (JM050618)
        count = count + 1
        FailMsg &= count & ". Please go to the LSU1 - Review and Acceptance screen and correct the following CA Licensing Data errors:" & vbCRLF & [CX.CFLFAILMSGS] & vbCRLF & " " & vbCRLF
    End If
    
    If state="MD" And isRefi And IsEmpty([Log.MS.Date.Funding Review]) And [364] <> "1810567586" Then
        'Old rules: MD Broker Comp Finders Fee (Broker Disc) / MD Broker Comp Finders Fee (Wholesale)
        If [#CX.PRIORLOAN.TOTBRCOMP] > ([#TOTPCC]+[#TOTPOC])*0.08 Then
            count = count + 1
            FailMsg &= count & ". Total broker comp amount plus the original broker comp amount is greater than 8% of all the fees charged on this MD loan. In order to pass, you must either lower the Borrower Paid Comp or switch from Lender Paid Comp to Borrower Paid. To review the calc, please navigate to the Account Management or Submission to Underwriting form." & vbCRLF & " " & vbCRLF
        End If
    End If
End If

If noChan Or isRetail Or isBrok Then
    If ([541].StartsWith("A") Or [541].StartsWith("V")) And [NEWHUD.X338] <> "Y" And [NEWHUD.X342] <> "Y" And [CX.FLOODIMPOUNDWAIVED] <> "Y" Then
        'Old rule: Flood Insurance Escrow Required (PR12312015)
        count = count + 1
        FailMsg &= count & ". Flood Insurance in Zones A or V. This loan requires escrow/impound for Flood Insurance." & vbCRLF & " " & vbCRLF
    End If
End If

If noChan Or isRetail Or isWhole Then
    If [@CX.PAYOFF3] <= #7/26/2017# And rfdEmpty And [CX.PAYOFFLETTERNUMBER].Contains("331") And [CX.PAYOFF1] = "Payoff - Internal E360" Then
        'Old rule: Payoff Request (PR82117)
        count = count + 1
        FailMsg &= count & ". Please go to Payoff Request screen and request payoff to refresh the payoff amount." & vbCRLF & " " & vbCRLF
    End If
    
    If IsEmpty([672]) Or IsEmpty([674]) Then
        'Old rule: Late Charge Information (JG042518)
        count = count + 1
        FailMsg &= count & ". Property State or Loan Type changed, so late fee percentage and days were reset to blank.  Go to any of these forms and click the Get Late Fee button to reset late fee information:  Borrower Summary - Origination, Loan Processing Summary, Account Management, RegZ LE, RegZ CD." & vbCRLF & " " & vbCRLF
    End If
    
    If Not IsEmpty([CX.SECONDAPPORD]) Then
        'Old rule: FCI* - 2nd Appraisal Not Empty Hardstop
        If IsEmpty([CX.SECONDAPPEXP]) Or ([CX.SECONDAPPEXP] < [748]) Then
            count = count + 1
            FailMsg &= count & ". 2nd Appraisal Expiration Date must be greater than the Closing Date" & vbCRLF & " " & vbCRLF
        End If
    End If
End If

If noChan Or isRetail Then
    If fciEmpty And Not IsEmpty([CX.FRAUDAUDITRECEIVEDDATE]) And ((isConv Or isVA Or isFarm) Or (isFHA And [MORNET.X67].Contains("Full")) Or (isFHA And [MORNET.X67].Contains("Stream") And [CX.CMSPAIDOFFYESNO] = "N")) Then
        'Old rule: Loan Participants  RTL non-CMS FHA Stream (PR62117)
        If [CX.LDPGSA.MISSEDCHECKBOXES]<>"" Then
            count = count + 1
            FailMsg &= count & ". The following unchecked Loan Participants must be addressed. Required names must be entered and then Fraud Report must be run in order to check the boxes:" & VbCrlf & [CX.LDPGSA.MISSEDCHECKBOXES] & vbCRLF & " " & vbCRLF
        Else
            'Do Nothing
        End If
    End If
    
    If fciEmpty Then
        'Old rule: 45. Final Conds In --  RTL (PR62117)
        If [1393] <> "" Then
            count = count + 1
            FailMsg &= count & ". Loan Status - field 1393 - must be set to Active Loan in order for this milestone to be completed." & vbCRLF & " " & vbCRLF
        End If
        'Fraud report required in eFolder using either Fraud or Fraud/Audit Services document name  JGillis 3/11/18
        If IsEmpty([Document.DateReceived.Fraud/Audit Services]) And IsEmpty([Document.DateReceived.Fraud]) Then
            count = count + 1
            FailMsg &= count & ". Fraud report has not been placed in eFolder and is required in order to proceed.  Please run TQL Fraud report and add to eFolder under the Fraud document label to proceed." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If fciEmpty And isRefi And [CX.BRANCHCHANNEL] <> "Retail Branch"  Then
        'Old rule: Vylla Title/Escrow Requirement (TR030320)
        'Require Vylla Title when licensed unless override completed.Require Vylla Escrow on CA files. 3/3/2020 TRodriguez
        If appDt<=#5/13/2020# And state <> "WA" And [CX.CTSLICENSED] = "YES"  And [CX.TITLECOOVERRIDEFLAG] <> "Y" And Not [411].StartsWith("Vylla") Then
            count = count + 1
            FailMsg &= count & ". Vylla Title is required. Go to the Loan Processing Summary screen to update the Title Contact information or have your manager override the requirement." & vbCRLF & " " & vbCRLF
        End If
        
        If appDt>#5/13/2020# And [CX.CTSLICENSED]= "YES"  And [CX.TITLECOOVERRIDEFLAG]<> "Y" And Not [411].StartsWith("Vylla") Then
            count = count + 1
            FailMsg &= count & ". Vylla Title is required. Go to the Loan Processing Summary screen to update the Title Contact information or have your manager override the requirement." & vbCRLF & " " & vbCRLF
        End If
    End If
End If

If isRetail Or isWhole Then
    If state="TX" And isConv And isRefi And fundEmpty Then
        'Old rule: St: TX Home Equity Loan Program Validation (JM061318)
        If [CX.TXCASHOUTHOMEEQUITY]="No" And (prog.Contains("TX") Or txHE Or tx50f2) Then
            count = count + 1
            FailMsg &= count & ". This is not identified as a Texas Home Equity loan but a Texas Home Equity loan program was selected. Please select the correct loan program or change your answer to the Texas Home Equity question." & vbCRLF & " " & vbCRLF
        End If
        
        If [CX.TXCASHOUTHOMEEQUITY]="Yes" And Not prog.Contains("TX") And Not txHE And Not tx50f2  Then
            count = count + 1
            FailMsg &= count & ". This is a Texas Home Equity loan but the loan program selected is not a Texas Home Equity loan program. Please select the correct loan program or change your answer to the Texas Home Equity question." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If state="SC" And rfdEmpty Then
        'Old rule: SC Attorney Pref used in specified documents (JM062019)
        'Fail if SC Validation Rule Failure without override on non-Investment Props
        If Not IsEmpty([CX.SC.VALIDATION]) And IsEmpty([CX.SC.VALIDATION.OVERRIDE]) And [1811] <> "Investor" Then
            count = count + 1
            FailMsg &= count & ". There is an outstanding validation error on the SC Attorney Preference Requirements form.  Go to that form to resolve in order to proceed." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If fundEmpty And [CX.OVRIDEPYOFFCALCVAL]<>"Y" And [CX.CMSPAIDOFFLN]<>"" Then
        'Old rule: Payoff Amount and Calculated Payoff Total Validation (JM072120)
        If [#CX.PAYOFF.TOTAL]<>[#CX.PAYOFF.SUMOFCHRGSCREDS] Then
            count = count + 1
            FailMsg &= count & ". Payoff Amount does not equal calculated total. Go to Payoff Request form and select Get Payoff Data" & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If ((fundEmpty And [CX.NONBORREXCPT] = "") And (([52] = "Married" And [4004] = "") Or ([52#2] = "Married" And [4004#2] = ""))) And _
        ((isPurch And isPrimaryRes And _
        (state = "AK" Or state = "AZ" Or state = "AR" Or state = "CA" Or state = "DC" Or state = "FL" Or state = "ID" Or state = "IL" Or state = "KS" Or state = "KY" Or state = "LA" Or state = "MA" Or state = "NV" Or _
        state = "NM" Or state = "NC" Or state = "ND" Or state = "OH" Or state = "OK" Or state = "SD" Or state = "TN" Or state = "TX" Or state = "WA" Or state = "WY" Or state = "WV")) Or _
        (isPurch And Not isPrimaryRes And _
        (state = "AK" Or state = "AZ" Or state = "AR" Or state = "CA" Or state = "FL" Or state = "ID" Or state = "KS" Or state = "KY" Or state = "LA" Or state = "MA" Or state = "NV" Or state = "NM" Or state = "NC" Or _
        state = "ND" Or state = "OH" Or state = "TX" Or state = "WA")) Or _
        (isRefi And isPrimaryRes And _
        (state = "AL" Or state = "AK" Or state = "AZ" Or state = "AR" Or state = "CA" Or state = "DC" Or state = "FL" Or state = "ID" Or state = "IL" Or state = "IA" Or state = "KS" Or state = "KY" Or state = "LA" Or _
        state = "MA" Or state = "MI" Or state = "MN" Or state = "MS" Or state = "MO" Or state = "MT" Or state = "NE" Or state = "NV" Or state = "NH" Or state = "NJ" Or state = "NM" Or state = "NC" Or state = "ND" Or _
        state = "OH" Or state = "OK" Or state = "SD" Or state = "TN" Or state = "TX" Or state = "UT" Or state = "VT" Or state = "WA" Or state = "WI" Or state = "WY" Or state = "WV")) Or _
        (isRefi And Not isPrimaryRes And _
        (state = "AK" Or state = "AZ" Or state = "AR" Or state = "CA" Or state = "FL" Or state = "ID" Or state = "KS" Or state = "KY" Or state = "LA" Or state = "MA" Or state = "MO" Or state = "NV" Or state = "NM" Or _
        state = "NC" Or state = "OH" Or state = "TX" Or state = "WA"))) Then
        'Old rule: Non-Borrowing Spouse State Rules
        If [TR0104] <> "Title only" And [TR0104] <> "Non Title Spouse" Then
            count = count + 1
            FailMsg &= count & ". Non-Borrowing Spouse must be added with a Vesting Type of ""Title Only"" or ""Non Title Spouse"" on the Borrower Information - Vesting form, or a Manager Override can be applied." & vbCRLF & " " & vbCRLF
        End If
        
        If IsEmpty([NBOC0101]) Then
            count = count + 1
            FailMsg &= count & ". Non-Borrowing Spouse must be added to File Contacts, or a Manager Override can be applied." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    'If ((fundEmpty And [CX.NONBORREXCPT] = "") And (([52] = "Married" And [4004] = "") Or ([52#2] = "Married" And [4004#2] = "")) And Not isPurch And isPrimaryRes) Then
    ''Old rule: Non-Borrowing Spouse Federal Rule
    '    'Ensure NBS is added to file contacts hardstop MLD-9271 ML
    '    If IsEmpty([NBOC0101]) Then
    '        count = count + 1
    '        FailMsg &= count & ". Non-Borrowing Spouse must be added to File Contacts, or a Manager Override can be applied." & vbCRLF & " " & vbCRLF
    '    End If
    'End If
    
    If fundEmpty And [@Log.MS.Date.Approval] >= #8/7/2025# And Not (isFHA And [MORNET.X67]="StreamlineRefinance") Then
        'Old rule: Insurance Insufficient Coverage Hard Stop
        If [CX.HOI.COV.RESULTS]<>"" Or [CX.FLOOD.COV.RESULTS]<>"" Or [CX.WIND.COV.RESULTS]<>"" Then
            count = count + 1
            FailMsg &= count & ". Insufficient Hazard, Flood and/or Wind Insurance coverage. Please review the Coverage details within the Insurance Details. form" & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If doEmpty And [CX.LOCKEXPIRESBEFORECLOR] <> "Y" And [CX.LOCKEXPIRESBEFORECLOSING] = "Y" Then
        'Old rule: Retail/Wholesale - Lock Expires Before Closing
        count = count + 1
        FailMsg &= count & ". The Lock Expiration Date is set to expire before the Closing Date. Please ensure lock is good through funding." & vbCRLF & " " & vbCRLF
    End If
End If

If isRetail Or isWhole Or isCorr Then
    If prog.Contains("TXCONVERT") Or tx50f2 Then
        'Old rule: Cash Back Not Permitted on TX Conversion Refinance
        If [#142] < 0 Then
            count = count + 1
            FailMsg &= count & ". TX Conversion Loans do not allow Cash-Out loans. Please update the Cash to Borrower before finishing the milestone." & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If prog.StartsWith("N") And [1811] = "Investor" And [CX.HIGHRISKAREA] = "Y" And [CX.HIGHRISKAREA.OVR] <> "Y" Then
        count = count + 1
        FailMsg &= count & ". This loan is in a High-Risk Area. Please escalate to Compliance for Review." & vbCRLF & " " & vbCRLF
    End If
End If

If isRetail Or isWhole Or isBrok Or isCorr Then
    'Old rule: Final Conds In- SecondHome and Investment property fields
    If Not isPrimaryRes And [#119] <= 0 And [#120] <= 0 And ([CX.RENTFREE] = "" Or [CX.RENTFREE] = "N") Then
        count = count + 1
        FailMsg &= count & ". SecondHome and Investment properties must have one of the following fields provided: Present Rent: Field 119 must be greater than $0, or Present P&I Field 120 must be greater than $0, or Borrower(s) Living Rent Free? Field CX.RENTFREE must be Yes" & vbCRLF & " " & vbCRLF
    End If
    
    If Not ([MORNET.X67].contains("Stream") And fciEmpty) Then
        'Old rule: Final Conditions In - First Mortgage P&I
        If IsEmpty([228]) Then
            count = count + 1
            FailMsg &= count & ". First Mortgage P&I Required" & vbCRLF & " " & vbCRLF
        End If
    End If
End If


'MLD-9485 Assumption Seller Contact Hard Stops
If isRetail Then
    If [CX.ASSUMPTION] = "Y" And IsSameMoYr Then
        If IsEmpty([CX.SELLER.CALL.DATE]) And IsEmpty([CX.SELLER.CALL.OUTCOME])  Then
            count = count + 1
            FailMsg &= count & ". Next Payment Due Date is in the current month. Seller Contact Call Date and Seller Contact Call Outcome required."  & vbCRLF & " " & vbCRLF
        End If
    End If
    
    If [CX.ASSUMPTION] = "Y" And IsSameMoYr Then
        If [CX.SELLER.PAYDUE.OVERRIDE] <> "X" And ([CX.SELLER.CALL.OUTCOME] <> "Account is current " Or [CX.SELLER.CALL.OUTCOME] <> "Spoke with Seller – Seller acknowledged awareness ") Then
            count = count + 1
            FailMsg &= count & ". Next Payment Due Date is in the current month. Acceptable Seller Contact or a Manager Override is required."  & vbCRLF & " " & vbCRLF
        End If
    End If
End If

If FailMsg <> "" Then
    Dim msgHead = "Please correct the following items before finishing this milestone:" & vbCRLF & " " & vbCRLF
    Fail(msgHead & FailMsg)
End If