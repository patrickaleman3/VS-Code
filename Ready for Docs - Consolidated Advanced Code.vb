Dim FailMsg = ""
Dim count As Integer = 0
Dim isRetail = [2626] = "Banked - Retail"
Dim isCorr = [2626] = "Correspondent"
Dim isBrok = [2626] = "Brokered"
Dim isWhole = [2626] = "Banked - Wholesale"
Dim noChan = [2626] = ""
Dim isFHA = [1172] = "FHA"
Dim isFarm = [1172] = "FarmersHomeAdministration"
Dim isVA = [1172] = "VA"
Dim isConv = [1172] = "Conventional"
Dim isRefi = [19].Contains("Refinance")
Dim isPurch = [19] = "Purchase"
Dim isCashout = [19] = "Cash-Out Refinance"
Dim isNoCashout = [19] = "NoCash-Out Refinance"
Dim isCondo = [1553].Contains("Condo")
Dim isPrimary = [1811] = "PrimaryResidence"
Dim isInvest = [1811] = "Investor"
Dim isAdj = [608] = "AdjustableRate"
Dim isFixed = [608] = "Fixed"
Dim state = [14]
Dim prog = [1401]

If noChan Or isRetail Or isWhole Or isBrok Or isCorr Then
    If [2294] = "No Impounds" And [#HUD23] > 0 Then
        FailMsg &= "- " & "Loan is marked as No Impounds, however it has an Escrow Starting Balance. Please go to Aggregate Setup from the 2015 Itemization and click the Clear All Impound Setting Button from the Escrow table to clear the Starting Balance." & vbCRLF
    End If
    
    'Old rule: Cash Back Not Permitted on TX Conversion Refinance
    If [1401].Contains("TXCONVERT") Or [CX.TX50F2] = "Y" Then
        If [#142] < 0 Then
            FailMsg &= "- " & "TX Conversion Loans do not allow Cash-Out loans. Please update the Cash to Borrower before finishing the milestone." & vbCRLF
        End If
    End If
    
    'Old rule: Lock Monitoring
    If 1 Then
        'Failure Message for all channels except Correspondent
        If [CX.LOCKMONITOR] > " " And (Not IsCorr)  Then
            FailMsg &= "- " & [CX.LOCKMONITOR] & vbCRLF
        End If
    End If
    
    'Old rule: Underwriting / AUS Tracking
    If Not isempty([CX.AUS.TRACKING]) Then
        FailMsg &= "- " & "Key UW/AUS Loan Information has changed since last approved or updated.  Underwriter must review the discrepancies on the UW Comparison form and acknowledge changes to clear this alert." & vbCRLF
    End If
    
    'Old rule: MI Verification (JB121416)
    If [@Log.MS.Date.Disclose Ready] > #12/14/2016# And [1765] <> "Y" And [990] <> "Y" Then
        'MI Verification checkbox - VA
        If isVA And [CX.MIVERIF.VACERT] = "" Then
            FailMsg &= "- " & "Prior to completing the milestone you must certify that you have verified the VA Funding Fee.  Please go to the MI Details Screen and complete the MI Verification section." & vbCRLF
        End If
        'MI Verification cert - FHA
        If isFHA And [CX.MIVERIF.FHACERT] = "" Then
            FailMsg &= "- " & "Prior to completing the milestone you must certify that you have verified the MI premium.  Please go to the MI Details Screen and complete the MI Verification section." & vbCRLF
        End If
    End If
    
    'Old rule: FNMA Project Design Type (MM031517)
    If isConv And [1543] = "DU" And ([1553] = "Condominium" Or [1553] = "Cooperative") Then
        If isempty([ULDD.X182]) Then
            FailMsg &= "- " & "Subject Property Project Classification on the ULDD Screen must be completed before completing this milestone." & vbCRLF
        End If
    End If
    
    'Old rule: VVOE Validation (JM090517)
    If [CX.VVOE.DATACHECKMSG] <> "" Then
        FailMsg &= "- " & "VVOE validation has not been completed. Make sure all borrowers' employment information has been verified in the VVOE screen." & vbCRLF
    End If
    
    'Old rule: Payoff Good Through Date RFD Validation
    If IsEmpty([Log.MS.Date.Ready for Docs]) And [420] = "FirstLien" And [19].Contains("Refinance") Then
        If Not IsEmpty([CX.PAYOFF8]) And [@CX.PAYOFF8]<[@2553] Then
            FailMsg &= "- " & "Payoff Good Through Date (CX.PAYOFF8) is prior to the Disbursement Date. Please check the information provided on the Payoff Request screen and try again." & vbCRLF
        End If
        If Not IsEmpty([CX.DOC.EXP.PAYOFF]) And [@CX.DOC.EXP.PAYOFF]<[@2553] Then
            FailMsg &= "- " & "Payoff Demand document expiration date (CX.DOC.EXP.PAYOFF) cannot be prior to the Disbursement date. Please check the information provided on the UW Document Dates screen and try again." & vbCRLF
        End If
    End If
    
    'Old rule: St: TX NOO/2nd Home Restriction on TX CashOut/Convert (PR91218)
    If state = "TX" And (Not isPrimary) And isCashout And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") Then
        FailMsg &= "- " & "TX Cash-Out or TX Conversion is not permitted on Investment or Second home transactions." & vbCRLF
    End If
    
    'Old rule: Borrower Added New Disclosures Required (TW4.25.19)
    If [CX.COMP.BORRSFAIL] = "Y" And IsEmpty([FV.X358]) = False And [@MS.START] >= #6/12/2019# Then
        If [CX.COMP.BORRSFAIL] = "Y" And IsEmpty([FV.X358]) = False Then
            FailMsg &= "- " & "A borrower cannot be added to the loan after the CD has been disclosed.  All borrowers are required to receive an LE prior to the CD.  Please remove the added borrower(s) to proceed or cancel and re-submit the loan with all borrowers added" & vbCRLF
        End If
    End If
    
    'Old rule: St: RI NTB Required Fields (JM112019)
    If state="RI" And [19].Contains("Refinance") And IsEmpty([Log.MS.Date.Funding]) And Left([1401],1)<> "S" Then
        Dim rintbmsg As String
        If [#NTB.X21]<=0 Then
            rintbmsg = rintbmsg & "- Existing Loan Info: Total Monthly Mortgage Obligation" & vbCRLF
        End If
        If [#NTB.X4]<=0 Then
            rintbmsg = rintbmsg & "- Existing Loan Info: Months Remaining" & vbCRLF
        End If
        If [#NTB.X7]<=0 Then
            rintbmsg = rintbmsg & "- Existing Loan Info: Interest Rate" & vbCRLF
        End If
        If [#912]<=0 Then
            rintbmsg = rintbmsg & "- New Loan Info: Total Monthly Mortgage Obligation" & vbCRLF
        End If
        If [#325]<=0 Then
            rintbmsg = rintbmsg & "- New Loan Info: Loan Term Due In" & vbCRLF
        End If
        If [#3]<=0 Then
            rintbmsg = rintbmsg & "- New Loan Info: Initial Interest Rate" & vbCRLF
        End If
        If [#NTB.X31]<=0 And isCashout Then
            rintbmsg = rintbmsg & "- New Loan Info: Cash out from Transaction" & vbCRLF
        End If
        If rintbmsg>"" Then
            FailMsg &= "- " & "Please fill out the following required fields in NTB" & vbCRLF & vbCRLF & rintbmsg & vbCRLF
        End If
    End If
    
    'Old rule: St: TX AMC Fee Required (NT012720)
    If state = "TX" And (([1401].Contains("TX") And Not [1401].Contains("TXCONVERT")) Or ([CX.TXHOMEEQUITY] = "Y" And [CX.TX50F2] <> "Y")) And IsEmpty([Log.MS.Date.Ready for Docs]) Then
        'Do not allow fees over 2% TX HE Limit  TRodriguez 2.19.20
        If [#CX.TXHE2PCT.FEESOVER2PCTLIM]>0 Then
            FailMsg &= "- " & "The TX Home Equity 2% fees limit is exceeded. Please review the fees on the TX Home Equity 2% Fees Limit worksheet screen." & vbCRLF
        Else
            'Do Nothing
        End If
    End If
    
    'Old rule: *COVID19 Closing
    'Prevent closings if Signer is Unavailable, Borrower/Seller Unavailable, or County Recorder is Ineligible
    Dim Msg As String = ""
    If [CX.CLOSING.AGENTSTATUS].contains("Unavailable") Then
        Msg = Msg & "Closing Agent or Notary is not available to conduct signing.  See Closing Confirmation form for details" & CHR(13)
    End If
    If [CX.CLOSING.BORRSELLERSTATUS].contains("Unavailable") Then
        Msg = Msg & "Borrower or Seller is not available to conduct signing.  See Closing Confirmation form for details" & CHR(13)
    End If
    If [CX.CLOSING.COUNTYSTATUS].contains("Ineligible") Then
        Msg = Msg & "County Recorder office is closed and loan is not eligible to close.  See Closing Confirmation form for details" & CHR(13)
    End If
    If Msg <> "" Then
        FailMsg &= "- " & "There is a Closing Confirmation Error:  " & CHR(13) & Msg & vbCRLF
    End If
    
    'Old rule: NTB Full Doc Validations (JM021020)
    If Not [MORNET.X67].Contains("Streamline")  And [19].Contains("Refinance") And Left([1401],1)<> "S" Then
        'NTB cert check at RFD applies to Non-Streamline
        If [CX.NTB.CERTBY]="" And IsEmpty([Log.MS.Date.Ready for Docs]) Then
            FailMsg &= "- " & "UW needs to certify NTB" & vbCRLF
        End If
    End If
    
    'Old rule: Appraiser Contact Names Validation (JM041520)
    If Not IsEmpty([618]) And Not IsEmpty([CX.APPRAISERNAME2ND]) Then
        If IsEmpty([Log.MS.Date.Ready for Docs]) And UCase([618])=UCase([CX.APPRAISERNAME2ND]) Then
            FailMsg &= "- " & "2nd Appraiser's Name cannot be the same as the 1st Appraiser Co Contact." & vbCRLF
        End If
    End If
    
    'Old rule: Adverse Loans MS Stop (JM042920)
    If [CX.LO.ADV.1]<>"" Then
        FailMsg &= "- " & "Adverse loans cannot be moved to the next milestone" & vbCRLF
    End If
    
    'Old rule: Prevent Doc Drawing on Borrower Rescinded Loan
    If IsEmpty ( [LOG.MS.DATE.Funding] ) And
        [19].Contains("Refi") And
        isPrimary Then
        If IsEmpty([CX.RESCINDED.DATE]) = False Then
            FailMsg &= "- " & "The Borrower has exercised their right to rescind this loan. The milestone cannot be completed until Senior Management reviews and approves" & vbCRLF
        End If
    End If
    
    'Old rule: Appraisal - Disaster Re-inspection (JM120220)
    If [CX.FEMA.REINSPECTIONREQUIRED]="Y" And  IsEmpty([Log.MS.Date.Purchased]) Then
        If IsEmpty([Document.DateReceived.Appraisal - Disaster Re-inspection]) Then
            FailMsg &= "- " & "Appraisal - Disaster Re-inspection required" & vbCRLF
        End If
    End If
    
    'Old rule: RefiNow RefiPossible Req JM060221)
    If [1401].StartsWith("C") And ([1401].Contains("RN") Or [1401].Contains("RP")) And ((isRetail And [@3142] >= #6/17/2021#) Or (isWhole And [@CX.DATE.SUBMISSION.ACCEPT] >= #7/7/2021#) Or (isCorr And [TPO.X88]<>"Y" And [@CX.DATE.SUBMISSION.ACCEPT] >= #7/7/2021#)) And IsEmpty([Log.MS.Date.Funding]) Then
        Dim refimsg As String = ""
        'All Channels @ RFD
        If IsEmpty([Log.MS.Date.Ready for Docs]) Then
            If [#NTB.X7]>0 And [#3]>0 And [#NTB.X7]-[#3] < 0.500 Then
                refimsg = refimsg & "- Loan Program selected " & [1401] & ", is not eligible. RefiNow / RefiPossible loans must have a 50 bps reduction in rate." & vbCRLF
            End If
            If [#NTB.X22]>0 And [#NEWHUD.X217]>0 And [#NTB.X22]-[#NEWHUD.X217] < 50 Then
                refimsg = refimsg & "- Loan Program selected " & [1401] & ", is not eligible. RefiNow / RefiPossible loans must have a $50 reduction in monthly payment of principal, interest and insurance." & vbCRLF
            End If
            If Not IsEmpty([NTB.X1]) And Not IsEmpty([763]) And DateDiff("d",[@NTB.X1],[@763])<366 Then
                refimsg = refimsg & "- Loan Program selected " & [1401] & ", is not eligible. RefiNow / RefiPossible loans must be seasoned more than 12 months." & vbCRLF
            End If
            If Not IsEmpty([NTB.X1]) And Not IsEmpty([763]) And DateDiff("d",[@NTB.X1],[@763])>3660 Then
                refimsg = refimsg & "- Loan Program selected " & [1401] & ", is not eligible. RefiNow / RefiPossible loans must be seasoned for less than 120 months." & vbCRLF
            End If
            'Prior Loan Investor
            If [1401].Contains("RN") Then
                If [991]<>"FNM" Then
                    refimsg = refimsg & "- Loan Program selected " & [1401] & ", is not eligible based on the Prior Loan Investor. Please confirm and update the Prior Loan Investor or select another Loan Program" & vbCRLF
                End If
                If [1543]<>"DU" Then
                    refimsg = refimsg & "- Loan Program selected " & [1401] & ", is not eligible based on the Current AUS Type. Please confirm and update the Current AUS Type or select another Loan Program" & vbCRLF
                End If
            ElseIf [1401].Contains("RP") Then
                If [991]<>"FRE" Then
                    refimsg = refimsg & "- Loan Program selected " & [1401] & ", is not eligible based on the Prior Loan Investor. Please confirm and update the Prior Loan Investor or select another Loan Program" & vbCRLF
                End If
                If [1543]<>"LP" Then
                    refimsg = refimsg & "- Loan Program selected " & [1401] & ", is not eligible based on the Current AUS Type. Please confirm and update the Current AUS Type or select another Loan Program" & vbCRLF
                End If
            End If
            'Determine Conforming Limits based on State and Units
            Dim limit As Decimal
            'Limits effective by Estimated Closing Date (763): 2027 limits from 1/1/2027 (PJA // MLD-10593)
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
            If [3331]<>"Conforming" Or [#1109]>limit Then
                refimsg = refimsg & "- Conforming Loan must be indicated and/or Loan Amount cannot exceed the conforming loan limit of $" & limit & vbCRLF
            End If
            'Financed closing cannot exceed $5k
            If [#NEWHUD.X1585]>5000 And IsEmpty([Log.MS.Date.Ready for Docs]) Then
                refimsg = refimsg & "- Financed closing costs exceed $5000. Please correct before proceeding with " & [1401] & " program." & vbCRLF
            End If
            'Cash back not to exceed $250
            If [#142]>250 And IsEmpty([Log.MS.Date.Ready for Docs]) Then
                refimsg = refimsg & "- Cash to borrower cannot exceed $250. Please correct before proceeding with " & [1401] & " program." & vbCRLF
            End If
        End If
        'Display Fail messages:
        If refimsg > "" Then
            FailMsg &= "- " & "Milestone cannot be finished due to the following:" & vbCRLF & vbCRLF & refimsg & vbCRLF
        End If
    End If
    
    'Old rule: General QM Violation - APR Exceeds Threshold (TR062921)
    If [QM.X383]="Y" Then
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
            FailMsg &= "- " & "Current APR (" & [#QM.X381] & "%) exceeds the APR Threshold (" & threshold & "%) under new General QM for Conventional loans." & vbCRLF & vbCRLF & "Loans with app date prior to 7/1/21 must fund by 7/31/21. Update the estimated closing date prior to 7/31/21 to proceed with current APR." & vbCRLF & vbCRLF & "For all other loans you must reduce the Rate/Finance Charges to get lower APR under the threshold" & vbCRLF
        End If
    End If
    
    'Old rule: Negative Income Validation (JM070621)
    Dim negmsg As String = ""
    If [1825]="2020" Then
        If [#FE0112]<0 Then
            negmsg = negmsg & "- Borr Current Total Mo Income (" & [FE0112] & ")" & vbCRLF
        End If
        If [#FE0312]<0 Then
            negmsg = negmsg & "- Borr Addtl Total Mo Income (" & [FE0312] & ")" & vbCRLF
        End If
        If [#URLA.X245]<0 Then
            negmsg = negmsg & "- Borr Previous Gross Mo Income (" & [URLA.X245] & ")" & vbCRLF
        End If
        If [#FE0212]<0 Then
            negmsg = negmsg & "- CoBorr Current Total Mo Income (" & [FE0212] & ")" & vbCRLF
        End If
        If [#FE0412]<0 Then
            negmsg = negmsg & "- CoBorr Addtl Total Mo Income (" & [FE0412] & ")" & vbCRLF
        End If
        If [#URLA.X246]<0 Then
            negmsg = negmsg & "- CoBorr Previous Gross Mo Income (" & [URLA.X246] & ")" & vbCRLF
        End If
    Else
        If [#910]<0 Then
            negmsg = negmsg & "- Borr Total Income (" & [910] & ")" & vbCRLF
        End If
        If [#911]<0 Then
            negmsg = negmsg & "- CoBorr Total Income (" & [911] & ")" & vbCRLF
        End If
        If [#736]<0 Then
            negmsg = negmsg & "- Total Mo Income (" & [736] & ")" & vbCRLF
        End If
    End If
    If negmsg > "" Then
        FailMsg &= "- " & "Total Income for Borrower(s) may not be negative. Please update the following income entries:" & vbCRLF & vbCRLF & negmsg & vbCRLF
    End If
    
    'Old rule: IL Anti-Predatory Req (JM062121)
    If state="IL" And Match(LCase([13]),"cook","kane","peoria","will")>=0 And isPrimary And ((isRetail And [@3142] >= #8/13/2021#) Or (isWhole And [@CX.DATE.SUBMISSION.ACCEPT] >= #8/13/2021#)) And IsEmpty([Log.MS.Date.Ready for Docs]) And [CX.ILANTIPRED.EXEMPT]<>"Y" Then
        Dim ilmsg As String = ""
        Dim ilmsg2 As String = ""
        'Counseling Certification required
        If [CX.ILAPLD.CERTIFIED]<>"Y" And [CX.ILANTIPRED.EXEMPT]<>"Y" Then
            ilmsg = ilmsg & "- Certification that the Broker/Loan Officer has correctly resubmitted the current loan data to the APLD, is required. Go to the IL Anti-Predatory Requirements screen to review." & vbCRLF & vbCRLF
        End If
        'Validation of Input Alerts
        If [CX.ILAPLD.INPUTALERTS]<>"" Then
            ilmsg = ilmsg & [CX.ILAPLD.INPUTALERTS] & vbCRLF & vbCRLF
        End If
        If ilmsg>"" Then
            FailMsg &= "- " & ilmsg & vbCRLF
        End If
        If isRetail Then
            'Validation of Snapshot Alerts
            If [CX.ILAPLD.ALERTS]<>"" Then
                'Data Integrity Certification required
                If [CX.ILAPLD.CERTIFIED2]<>"Y" Then
                    ilmsg2 = ilmsg2 & "- Certification that the Loan Officer has correctly resubmitted the current loan data to the APLD, is required. Go to the IL Anti-Predatory Requirements screen to review." & vbCRLF & vbCRLF & [CX.ILAPLD.ALERTS] & vbCRLF
                End If
            End If
            If ilmsg2>"" Then
                FailMsg &= "- " & ilmsg2 & vbCRLF
            End If
        End If
    End If
End If

If noChan Or isRetail Or isWhole Or isBrok Then
    'Old rule: 47. Ready for Docs -- General
    If isempty([Log.MS.Date.Ready for Docs]) Then
        If isWhole And [LCP.X1]="Borrower Paid" And [#CX.BOPAIDCOMPTOTAL]=0 And [CX.ZEROBOPAIDCONFIRMATION]<>"Y" Then
            FailMsg &= "- " & "Ops Manager must confirm that the $0 Borrower-Paid Compensation is correct and accurate in the Account Management or Submission Acceptance screen." & vbCRLF
        End If
    End If
    If isempty([Log.MS.Date.Ready for Docs]) Then
        If Not isempty([CX.UWCOPENPTA]) Then
            FailMsg &= "- " & "All Prior to Approval conditions must be cleared in order to proceed." & vbCRLF
        End If
    End If
    If isempty([Log.MS.Date.Ready for Docs]) Then
        'Don't Allow Users to Proceed to Docs If ReDisclosure is Required
        If [@3142] >= #12/13/2019# And [CX.COCDISCLOSUREREQD]="Y" Then
            FailMsg &= "- " & "COC Re-Disclosure Required indicator is checked. Please navigate to the COC Redisclosures screen to verify what has changed, then send out a revised CD." & vbCRLF
        Else If [@3142] < #12/13/2019# And [CX.CDREDISCLOSUREREQD]="Y" Then
            FailMsg &= "- " & "CD Re-Disclosure Required indicator is checked. Please navigate to the CD ReDisclosure screen to verify what has changed, then send out a revised CD." & vbCRLF
        Else
            'DoNothing
        End If
    End If
    If isempty([Log.MS.Date.Ready for Docs]) Then
        If IsEmpty([L245]) Then
            FailMsg &= "- " & "The Interest To date -- field L245 -- cannot be blank" & vbCRLF
        End If
    End If
    If isempty([Log.MS.Date.Ready for Docs]) Then
        Dim msg As String =""
        'bypass if override for sunday signing is yes TR1.25.19
        If [CX.OVERRIDE.SUNDAYSIGN] <> "Y" Then
            If (Not IsEmpty([L770]) And [@L770]<[@3147]) Or (Not IsEmpty([748]) And [@748]<[@3147]) Or (Not IsEmpty([1887]) And [@1887]<[@3147]) Then
                msg = msg & "- Document/Closing/Doc Signing Date must be on or after the Earliest Closing Date, based on the Disclosure Delivery Dates. Refer to the Appraisal Authorization and Delivery Dates found within the Loan Processing Summary/Account Management Forms." & vbCRLF
            End If
            If (Not IsEmpty([L770]) And [@L770]<[@CX.APPR.EARLIESTCLOSING]) Or (Not IsEmpty([748]) And [@748]<[@CX.APPR.EARLIESTCLOSING]) Or (Not IsEmpty([1887]) And [@1887]<[@CX.APPR.EARLIESTCLOSING]) Then
                msg = msg & "- Document/Closing/Doc Signing Date must be on or after the Earliest Closing Date, based on the Appraisal Delivery Dates. Refer to the Appraisal Authorization and Delivery Dates found within the Loan Processing Summary/Account Management Forms." & vbCRLF
            End If
            If msg > "" Then
                FailMsg &= "- " & "The following issues were found:" & vbCRLF & vbCRLF & msg & vbCRLF
            End If
        End If
    End If
    If isempty([Log.MS.Date.Ready for Docs]) Then
        'Wholesale PTD Conditions Outstanding
        If Not isempty([CX.UWCOPENPTD]) And isWhole Then
            FailMsg &= "- " & "All Prior to Document conditions must be cleared in order to proceed.  Return to Undewriter to clear outstanding conditions." & vbCRLF
        End If
    End If
    If isempty([Log.MS.Date.Ready for Docs]) Then
        'if [#CX.CREDITS.EXCESS]>500 then
        'FailMsg &= "- " & "Loan has excess credits which are not permitted (up to $500 allowed).  Go to the Closing Credits form to see options for resolving." & vbCRLF
        'end if
    End If
    If isempty([Log.MS.Date.Ready for Docs]) Then
        If [1393] <> "" Then
            FailMsg &= "- " & "Loan Status - field 1393 - must be set to Active Loan in order for this milestone to be completed." & vbCRLF
        End If
    End If
    If isempty([Log.MS.Date.Ready for Docs]) Then
        'Payment Seasoning Restrictions for Gov't Refinances
        'VA applies to all Refinances and FHA/USDA applies only to Streamline and Cashout Refis
        If isVA And (Not isPurch) And [CX.PROPERTY.FREECLEAR] <> "Y" And ([#CX.REFI.PAYMENTCOUNT] < 6 Or [#CX.REFISEASONEDDAYSCOUNT] < 210) Then
            FailMsg &= "- " & "VA Refinance transactions require at least 6 payments made and at least 210 seasoned days in order to qualify. Please check the Payment Seasoning screen for more information." & vbCRLF
        ElseIf (Not isConv) And ([mornet.x67].contains("Streamline") Or isCashout) And [CX.PROPERTY.FREECLEAR] <> "Y" And ([#CX.REFI.PAYMENTCOUNT] < 6 Or [#CX.REFISEASONEDDAYSCOUNT] < 210) Then
            FailMsg &= "- " & "FHA/USDA Streamline or Cashout Refinance transactions require at least 6 payments made and at least 210 seasoned days in order to qualify.  Please check the Payment Seasoning screen for more information." & vbCRLF
        End If
    End If
    If isempty([Log.MS.Date.Ready for Docs]) Then
        If [#UWC.ALLPTDCOUNT]<>0 Then
            FailMsg &= "- " & "All Prior to Docs conditions must be Cleared in order to proceed." & vbCRLF
        End If
    End If
    If isempty([Log.MS.Date.Ready for Docs]) Then
        'Confirm Closing Appointment
        If [CX.CONFIRMAPPOINTMENT.CHECK] <> "X" Then
            FailMsg &= "- " & "The closing appointment date and time must be confirmed by either the loan processor or the account manager prior to completing the milestone.  To confirm go to either the Loan Processing Summary or Account Management screens and confirm the appointment in the Key Dates section." & vbCRLF
        End If
    End If
    
    'Old rule: FHA ADP Codes
    If isFHA And [1881] <> "C.Sec184" Then
        '203k and buydowns on condo/non-condo
        If [1401].Contains("203") Or [425] = "Y" Then
            If [1401].Contains("203") And Not [1040].Contains("-702") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For 203k loans, the Case Number should end in -702.  Please correct in order to proceed." & vbCRLF
            Else If [425] = "Y" And Not [1553].Contains("Condo") And Not [1040].Contains("-796") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For Buydown loans that are not Condominiums, the Case Number should end in -796.  Please correct in order to proceed." & vbCRLF
            Else If [425] = "Y" And [1553].Contains("Condo") And Not [1040].Contains("-797") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For Buydown loans on Condominiums, the Case Number should end in -797.  Please correct in order to proceed." & vbCRLF
            End If
            'Fix and ARM Condos and non-condos
        Else
            If (Not isAdj) And [1553].Contains("Condo") And Not [1040].Contains("-734") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For Fixed Rate Condominiums, the Case Number should end in -734.  Please correct in order to proceed." & vbCRLF
            Else If (Not isAdj) And Not [1553].Contains("Condo") And Not [1040].Contains("-703") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For Fixed Rate properties that are not Condominiums, the Case Number should end in -703.  Please correct in order to proceed." & vbCRLF
            Else If isAdj And [1553].Contains("Condo") And Not [1040].Contains("-731") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For ARM Rate Condominiums, the Case Number should end in -731.  Please correct in order to proceed." & vbCRLF
            Else If isAdj And Not [1553].Contains("Condo") And Not [1040].Contains("-729") Then
                FailMsg &= "- " & "FHA Case Number does not have correct ADP Code.  For ARM Rate properties that are not Condominiums, the Case Number should end in -729.  Please correct in order to proceed." & vbCRLF
            End If
        End If
    End If
    
    'Old rule: QM Validations - 3% Points and Fee Test
    If Not [1401].StartsWith("N") And (isFHA And Not ([1041] = "ManufacturedHousing" Or [1041] = "ManufacturedHomeCondoPUDCoOp" Or [1041] = "MHSelect") And Not ([1553] = "Manufactured Housing Single Wide" Or [1553] = "Manufactured Housing Multiwide")) Then
        If [QM.X124] = "does" Then
            FailMsg &= "- " & "QM 3% Fees Test has failed. Please review Qualification tab in the ATR/QM Management Screen" & vbCRLF
        End If
    End If
    
    'Old rule: Ready for Docs - Valuation Disclosure Required
    If IsEmpty([Log.MS.Date.Ready for Docs]) Then
        Dim msg As String
        'Missing Primary Appraisal-Initial info
        If Not Isempty([Document.DateReceived.Appraisal]) Then
            If IsEmpty([3624]) Then
                msg = msg & "- Appraisal-Initial Sent to Borrower Date"
            End If
            If IsEmpty([CX.APPRAISALDISCMETHOD]) Then
                msg = msg & "- Appraisal-Initial Delivery Method"
            End If
        End If
        'Missing 2nd Appraisal Sent Date and Method
        If Not isempty([CX.APPRAISAL2NDRECEIVED]) Then
            If IsEmpty([3857]) Then
                msg = msg & "- 2nd Appraisal Sent to Borrower Date" & vbCRLF
            End If
            If IsEmpty([CX.APPRAISAL2NDDISCMETHOD]) Then
                msg = msg & "- 2nd Appraisal Delivery Method" & vbCRLF
            End If
        End If
        'Missing Appraisal Review Sent and Method
        If [420] = "FirstLien" And Not isempty([Document.DateReceived.Appraisal - Review Report]) Then
            If IsEmpty([CX.APPRREVIEWSENT])
                msg = msg & "- Appraisal Review Report Sent to Borrower Date" & vbCRLF
            End If
            If IsEmpty([CX.APPRAISALREVDISCMETHOD]) Then
                msg = msg & "- Appraisal Review Report Delivery Method" & vbCRLF
            End If
        End If
        'Missing AVM info
        If Not isEmpty([Document.DateReceived.AVM]) Then
            If IsEmpty([3858]) Then
                msg = msg & "- AVM Sent to Borrower Date" & vbCRLF
            End If
            If IsEmpty([CX.AVMDISCMETHOD]) Then
                msg = msg & "- AVM Delivery Method" & vbCRLF
            End If
        End If
        If msg > "" Then
            FailMsg &= "- " & "Please complete the following missing information in the Valuation Disclosure Tracking Form prior to completing the milestone:" & vbCRLF & vbCRLF & msg & vbCRLF
        End If
    End If
    
    'Old rule: St: NY: CEMA for Refi Only (BP070314)
    If Not IsEmpty([Log.MS.Date.Disclose Ready]) And (state = "NY") And Not (isNoCashout Or isCashout) Then
        If [CUST100FV] = "Y" Then
            FailMsg &= "- " & "All CEMA loans in New York must be a Refinance not Purchase. Please correct." & vbCRLF
        End If
    End If
    
    'Old rule: St: KS Max Note Rate Validation (JM080714)
    If 20 Then
        If [#3]>14.99 Then
            FailMsg &= "- " & "Note Rate cannot exceed 14.99%" & vbCRLF
        End If
    End If
    
    'Old rule: St: KS Max Loan-To-Value Validation (JM080714)
    If state = "KS" And (Not isFarm) And [364] = "1907647459" Then
        If [#353]>100 Then
            FailMsg &= "- " & "Maximum LTV is 100.00%" & vbCRLF
        End If
    End If
    
    'Old rule: St: IL Election of Escrow Account Validation (JM1715)
    If state = "IL" And isPurch And [#353] > 80.000 Then
        If [1550]="N" Or [2293]="Waived" Or [2294]="No Impounds" Or [MORNET.X15]="Y" Then
            FailMsg &= "- " & "All Illinois purchase loans with LTV > 80% must be Escrowed. Please correct Escrows in field 1550 or in the Underwriting Summary Field: 2294. " & vbCRLF
        End If
    End If
    
    'Old rule: St: RI NTB Sent to Borrower Date Validation (JM31115)
    If Not IsEmpty([CX.NTBSENTDATE]) And state = "RI" And [19].Contains("Refinance") And isPrimary And Not IsEmpty([748]) And Not IsEmpty([NTB.X1]) And DateDiff("d",[@NTB.X1],[@748])<=1826 And IsEmpty([Log.MS.Date.Ready for Docs]) And Left([1401],1)<> "S" Then
        If DateDiff("d",[CX.NTBSENTDATE],[748])<10 Or DateDiff("d",[CX.NTBSENTDATE],[763])<10 Then
            FailMsg &= "- " & "Estimated Closing Date and Closing Date must be 10 calendar days from the NTB Sent Date. Please check the dates and make the necessary corrections." & vbCRLF
        End If
    End If
    
    'Old rule: St: DC Loan Commitment Requirements (JM032415)
    If state = "DC" And IsEmpty([Log.MS.Date.Funding Review]) And [@MS.START]<#10/3/2019# Then
        If [#CX.DIFF.LOANCOMMCLOSINGDATE]<3 And Not IsEmpty([CX.DIFF.LOANCOMMCLOSINGDATE]) Then
            FailMsg &= "- " & "There should be a 3 calendar day gap between the DC Loan Commitment Commitment Signed Date and Closing Date" & vbCRLF
        End If
    End If
    
    'Old rule: NMLS Format Validation (JM051615)
    Dim str As String
    str = [3238]
    
    If Not IsEmpty(str) And (str.Length()<4 Or  Not IsNumeric(str)) Then
        FailMsg &= "- " & "Invalid NMLS number. The correct format must be at least 4 characters and should only contain numbers.  Please enter the correct NMLS number." & vbCRLF
    End If
    
    'Old rule: Missing Borrower Name Rule (PR12916)
    If [4000] = "" Then
        FailMsg &= "- " & "Borrower's Name has been deleted, please add the missng borrower(s) back on the loan" & vbCRLF
    End If
    
    'Old rule: CMS Paid Off Loan # Field (PR2316)
    If (isNoCashout Or isCashout) And [CX.CMSPAIDOFFYESNO] = "Y" And [CX.CMSPAIDOFFLN] = "" Then
        FailMsg &= "- " & "This is marked as a CMS (seviced) loan please enter the current CMS servicing loan number to be paid off found on the Pay Off statement." & vbCRLF
    End If
    
    'Old rule: 47. Ready for Docs -- Purchase (JB040616)
    If IsEmpty([Log.MS.Date.Ready for Docs]) And isPurch Then
        If [@CX.PROJECTEDCLOSING3] < TODAY Then
            FailMsg &= "- " & "The projected closing date is set to a past date.  Please update the date by completing a closing date extension on the Projected Closing Date Summary screen." & vbCRLF
        End If
    End If
    
    'Old rule: Concession Waiver Approvals (JB71316)
    If [#CX.WAIVER.59] > 50 Then
        FailMsg &= "- " & "There is an unapproved concession amount over $50.  Please review the unapproved concession amount on the Concession Request and Approval screen." & vbCRLF
    End If
    
    'Old rule: Rate/Price Comparsion (JB8316)
    'Net buy price < 100 w/o proper discount added
    If [#2203] < 100.000 And round([#CX.PRICEPLUSDISCOUNT],2) <> 100.000 Then
        FailMsg &= "- " & "The Net Buy Price on this loan file is less than 100.000 but the net adjusted price -- net buy price plus discount/origination points-- does not equal 100.000. Please correct this situation prior to completing the milestone." & vbCRLF
    End If
    'Net Buy Rate does not match Interest Rate
    If ([#3] > [#2160] Or [#3] < [#2160]) Then
        FailMsg &= "- " & "The Net Buy Rate -- field 2160 -- does not match the Interest Rate -- field 3.  Please correct this situation prior to completing the milestone." & vbCRLF
    End If
    'Net buy price > 100 w/o proper credit added
    If [#2203] > 100.000 And round([#CX.PRICEMINUSCREDIT],2) <> 100.000 Then
        FailMsg &= "- " & "The Net Buy Price on this loan file is greater than 100.000 but the net adjusted price -- net buy price minus origination credit -- does not equal 100.000.  Please correct this situation prior to completing the milestone." & vbCRLF
    End If
    
    'Old rule: Escrow Balance for Servicing Requirement (JB101916)
    If [MAX23K.X78] = "Y" Or [3000] = "Y" Then
        If [#CX.ESCROWBAL.INITIAL] < .01 Then
            FailMsg &= "- " & "The Escrow Bal for Servicing field is curerntly set to 0.00.  This loan requires an escrow balance for servicing.  This value needs to be updated by the underwriting department.  Pease communicate the proper value to the underwriter on this file and have them make the correction.  NOTE:  The Escrow Bal for Servicing field is located at the top-right of the 203(k) and 203(b) Max Mortgage Worksheets." & vbCRLF
        End If
    End If
    
    'Old rule: NTB Requirement for FHA Streamline Refi (JM111016)
    If [299] = "NoCashOutFHAStreamlinedRefinance" And isFHA And [CX.NTB.TESTRESULT.NEW] <> "Yes" And IsEmpty([Log.MS.Date.Funding]) Then
        FailMsg &= "- " & "For FHA Streamline Refinance, there must be a Net Tangible Benefit. Please review the FHA Net Tangible Benefit Form." & vbCRLF
    End If
    
    'Old rule: Flood Insurance Impound Validation (JM111716)
    If ([541].StartsWith("A") Or [541].StartsWith("V") Or [541] = "Yes") And [CX.FLOODIMPOUNDWAIVED]<>"Y" And IsEmpty([Log.MS.Date.Funding]) Then
        If (IsEmpty([1388]) Or IsEmpty([235]) Or IsEmpty([HUD0144])) And [1825]<>"2020" Then
            FailMsg &= "- " & "Property is in Flood Zone and Flood Insurance has not been impounded. Return to 2015 Itemization and input Flood Insurance in 1006. Flood Ins. Reserve." & vbCRLF
        ElseIf (IsEmpty([341]) Or IsEmpty([254]) Or IsEmpty([HUD0148])) And [1825]="2020" Then
            FailMsg &= "- " & "Property is in Flood Zone and Flood Insurance has not been impounded. Return to 2015 Itemization and input Flood Insurance in 1009." & vbCRLF
        End If
    End If
    
    'Old rule: PACE Hardstop (JM122616)
    If (isVA Or isFHA) And [CX.PACE] = "Y" And IsEmpty([Log.MS.Date.Funding]) Then
        If ([1628]="PACE" And [1631]=Nothing) Or ([660]="PACE" And [658]=Nothing) Or ([661]="PACE" And [659]=Nothing) Then
            FailMsg &= "- " & "This loan has a PACE obligation which requires an Impound. Please go to Itemization and input the required number of months and amount." & vbCRLF
        End If
    End If
    
    'Old rule: Refinance Auth No MIP Refund Validation to FundRev (JM020217)
    If IsEmpty([Log.MS.Date.Ready for Docs]) And [CX.FHATOFHA]="Y" And isFHA And (isNoCashout Or isCashout) Then
        If [#L145]=0 And [CX.NOMIPREFUNDREMAINING]<>"Y" Then
            FailMsg &= "- " & "Please validate the Refinance Authorization Screen information to ensure the MIP Refund is properly calculated" & vbCRLF
        End If
    End If
    
    'Old rule: Refinance Auth 25 calendar day Validation (JM020217)
    If [CX.NOMIPREFUNDREMAINING] <> "Y" And IsEmpty([Log.MS.Date.Ready for Docs]) And [@Log.MS.Date.Clear to Close] >= #2/2/2017# And [CX.FHATOFHA]="Y" And isFHA And (isNoCashout Or isCashout) Then
        If Not IsEmpty([CX.1STREFIAUTHEXPDATE]) And Not IsEmpty([CX.2NDREFIAUTHEXPDATE]) And DateDiff("d", Today, [@CX.1STREFIAUTHEXPDATE])<25 And DateDiff("d", Today, [@CX.2NDREFIAUTHEXPDATE])<25 Then
            FailMsg &= "- " & "Either the 1st Month End Date or 2nd Month End Date of the Refi Authorization must be least 25 calendar days ahead of the current date" & vbCRLF
        End If
    End If
    
    'Old rule: Refinance Auth 1st and 2nd UnEarned UFMIP to RfDocs (JM020317)
    If [CX.FHATOFHA]="Y" And IsEmpty([Log.MS.Date.Ready for Docs]) And [@Log.MS.Date.Ready for Docs] >= #2/2/2017# And [CX.NOMIPREFUNDREMAINING]<>"Y" And isFHA And (isNoCashout Or isCashout) Then
        If IsEmpty([CX.1STMIPREFUNDAMT]) Or IsEmpty([CX.2NDMIPREFUNDAMT]) Then
            FailMsg &= "- " & "1st and 2nd Unearned UFMIP amounts required. Please enter the amounts on the Refinance Authorization screen" & vbCRLF
        End If
    End If
    
    'Old rule: Title Only - Remove Borr at Ready for Docs to Funding (JM011817)
    If (isNoCashout Or isCashout) And isPrimary And ((Not IsEmpty([CX.PAIR1.COBORROWER.FULLNAME]) And ([CX.1876.1]="Title only" Or [CX.1876.1]="Non Title Spouse")) Or (Not IsEmpty([CX.PAIR2.BORROWER.FULLNAME]) And ([CX.1871.2]="Title only" Or [CX.1871.2]="Non Title Spouse")) Or (Not IsEmpty([CX.PAIR3.BORROWER.FULLNAME]) And ([CX.1871.3]="Title only" Or [CX.1871.3]="Non Title Spouse")) Or (Not IsEmpty([CX.PAIR4.BORROWER.FULLNAME]) And ([CX.1871.4]="Title only" Or [CX.1871.4]="Non Title Spouse"))) Then
        FailMsg &= "- " & "There is either Title Only and/or Non Title Spouse borrower(s) in the 1003. Please remove them prior to printing loan documents or funding." & vbCRLF
    End If
    
    'Old rule: Borrower Type Requirement (JM020217)
    If (isNoCashout Or isCashout) And isPrimary And ((Not IsEmpty([CX.PAIR1.BORROWER.FULLNAME]) And IsEmpty([CX.1871.1])) Or (Not IsEmpty([CX.PAIR1.COBORROWER.FULLNAME]) And IsEmpty([CX.1876.1])) Or (Not IsEmpty([CX.PAIR2.BORROWER.FULLNAME]) And IsEmpty([CX.1871.2])) Or (Not IsEmpty([CX.PAIR3.BORROWER.FULLNAME]) And IsEmpty([CX.1871.3])) Or (Not IsEmpty([CX.PAIR4.BORROWER.FULLNAME]) And IsEmpty([CX.1871.4]))) Then
        FailMsg &= "- " & "Borrower(s) must have a Type assigned. Go to Borrower Information - Vesting and select the appropriate Type." & vbCRLF
    End If
    
    'Old rule: FHA 15 Characters (MM022317)
    If isFHA Then
        If [1040].Length < 15
            FailMsg &= "- " & "FHA Agency Case Number Length should be 15, you have entered less than 15 Characters" & vbCRLF
        End If
    End If
    
    'Old rule: Escrow Company Approval Expiration Date (JM020517)
    If Not IsEmpty([610]) And [2001]="1" Then
        If Not IsEmpty([CX.ESCROW.CO.EXPIRE]) And ([@CX.ESCROW.CO.EXPIRE]<=[@748] Or  [@CX.ESCROW.CO.EXPIRE]<=[@763]) Then
            FailMsg &= "- " & "Estimated Closing Date or Closing Date is greater than the Escrow Approval Expiration Date. Please open a ticket with the Ask Desk to get the approval expiration updated." & vbCRLF
        End If
    End If
    
    'Old rule: Title Company Approval Expiration Date (JM020517)
    If Not IsEmpty([411]) And [2001]="2" Then
        If Not IsEmpty([CX.TITLE.CO.EXPIRE]) And ([@CX.TITLE.CO.EXPIRE]<=[@748] Or  [@CX.TITLE.CO.EXPIRE]<=[@763]) Then
            FailMsg &= "- " & "Estimated Closing Date or Closing Date is greater than the Title Approval Expiration Date. Please open a ticket With the Ask Desk To Get the approval expiration updated" & vbCRLF
        End If
    End If
    
    'Old rule: Escrow Company Approval Status (JM020517)
    If Not IsEmpty([610]) And [2001]="1" Then
        Dim cema As String = [CX.NY.CEMA]
        Dim status As String = [CX.ESCROW.CO.STATUS]
        If state="NY" And cema="Yes" Then
            If status<>"Approved NY - CEMA" And status<>"Temporary NY CEMA Approved" Then
                FailMsg &= "- " & "For NY CEMA loans, the Escrow Approval Status should be any of Approved NY - CEMA or Temporary NY CEMA Approved." & vbCRLF
            End If
        ElseIf state="NY" And cema<>"Yes" Then
            If status<>"Approved - NY" And status<>"Temporary NY CEMA Approved" And status<>"Approved NY - CEMA" Then
                FailMsg &= "- " & "For NY Non- CEMA loans, the Escrow Approval Status should be Approved - NY, Temporary NY CEMA Approved, Approved NY - CEMA." & vbCRLF
            End If
        Else
            If status<>"Approved - Limited" And status<>"Approved as Preferred" And status<>"Approved - NY" And status<>"Approved NY - CEMA" And status<>"Temporary NY CEMA Approved"  And status<>"Approved as National Provider" Then
                FailMsg &= "- " & "Escrow Approval Status must be one of the following: Approved - Limited, Approved as Preferred, Approved - NY, Approved NY - CEMA, Temporary NY CEMA Approved, Approved as National Provider." & vbCRLF
            End If
        End If
    End If
    
    'Old rule: Title Company Approval Status (JM020517)
    If Not IsEmpty([411]) And [2001]="2" Then
        Dim cema As String = [CX.NY.CEMA]
        Dim status As String = [CX.TITLE.CO.STATUS]
        If state="NY" And cema="Yes" Then
            If status<>"Approved - NY CEMA" And status<>"Temporary NY CEMA Approved" Then
                FailMsg &= "- " & "For NY CEMA loans, the Title Approval Status should be any of Approved - NY CEMA or Temporary NY CEMA Approved." & vbCRLF
            End If
        ElseIf state="NY" And cema<>"Yes" Then
            If status<>"Approved - NY"  And status<>"Temporary NY CEMA Approved" And status<>"Approved - NY CEMA" Then
                FailMsg &= "- " & "For NY Non- CEMA loans, the Title Approval Status should be Approved - NY, Temporary NY CEMA Approved, Approved - NY CEMA" & vbCRLF
            End If
        Else
            If status<>"Approved - Limited" And status<>"Approved as Preferred" And status<>"Approved - NY" And status<>"Approved - NY CEMA" And status<>"Temporary NY CEMA Approved" And status <>"Approved as National Provider" Then
                FailMsg &= "- " & "Title Approval Status must be one of the following: Approved - Limited, Approved as Preferred, Approved - NY, Approved - NY CEMA, Temporary NY CEMA Approved, Approved as National Provider." & vbCRLF
            End If
        End If
    End If
    
    'Old rule: Wire To Selection Requirement (JM022417)
    If [2001] <> "1" And [2001] <> "2" Then
        FailMsg &= "- " & " The Wire To box for either the escrow company or title company must be checked prior to completing this milestone.  These checkboxes can be located in the File Contact Information section of the Loan Processing summary screen." & vbCRLF
    End If
    
    'Old rule: Title Only/Non Title Spouse Answer (JM011817)
    If [CX.TITLEONLYBORROWERS] = "" And (isNoCashout Or isCashout) And isPrimary Then
        FailMsg &= "- " & "You must answer 'Yes' or 'No' to the question 'Are there any Title only or non borrower spouse in a spousal rights state?' in the Vesting Information of the Closing Disclosure Processing screen." & vbCRLF
    End If
    
    'Old rule: St: KY Recording Info Validation at Ready4Docs (JM060617)
    If state = "KY" And (isNoCashout Or isCashout) And IsEmpty([Log.MS.Date.Ready for Docs]) Then
        If IsEmpty([DISCLOSURE.X1131]) Or [DISCLOSURE.X1132]="" Or [DISCLOSURE.X1133]="" Or [DISCLOSURE.X1134]="" Then
            FailMsg &= "- " & "KY Original Recording Information is required. Go to Account Management, Closing Summary, or Loan Processing Summary Title Information section to complete the required fields." & vbCRLF
        End If
    End If
    
    'Old rule: St: TN Recording Info Validation at Ready4Docs (JM060617)
    If state = "TN" And (isNoCashout Or isCashout) And IsEmpty([Log.MS.Date.Ready for Docs]) Then
        If ([DISCLOSURE.X1135]="" And [DISCLOSURE.X1136]="") Or ([DISCLOSURE.X1137]="" Or [DISCLOSURE.X1138]="" Or [DISCLOSURE.X1139]="" Or [DISCLOSURE.X1140]="") Then
            FailMsg &= "- " & "TN Original Recording Information is required. Go to Account Management, Closing Summary, or Loan Processing Summary Title Information section to complete the required fields." & vbCRLF
        End If
    End If
    
    'Old rule: Recording Fee Validation (JG61717)
    If [#390] <> [#2402] + [#2403] + [#2404] - [#587] Then
        FailMsg &= "- " & "Total of Borrower and Seller Amount of Recording Fee must match the amount itemized in the Recording Fee Itemization window.  Update the entries for Deed, Mortgage, and Releases to match the Total Borrower and Seller amounts in order to proceed." & vbCRLF
    End If
    
    'Old rule: 47. Ready for Docs -- No Negative Escrow Balance (KS070517)
    If IsEmpty([Log.MS.Date.Ready for Docs]) Then
        If [#NEWHUD.X1719] < 0 Then
            FailMsg &= "- " & "A negative escrow balance is not allowed. Please go to the Aggregate Escrow Setup form and correct." & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs -- 900 Section Requirements (JB62717)
    If IsEmpty([Log.MS.Date.Ready for Docs]) Then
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
            FailMsg &= "- " & "Missing no. of months entry in the following fee/s:" & vbCRLF & vbCRLF & msg & vbCRLF
        End If
    End If
    
    'Old rule: Interest To Date Validation (JM071017)
    If IsEmpty([Log.MS.Date.Funding]) Then
        If IsEmpty([L245]) Or [@L245]<>Month(DateAdd("m",-1,[@682]))&"/01/"&Year(DateAdd("m",-1,[@682])) Then
            FailMsg &= "- " & "Interest To Date cannot be empty or cannot be any date other that 1st day of the month prior to 1st Payment Date. Contact your System Administrator for assistance." & vbCRLF
        End If
    End If
    
    'Old rule: Payoff Cannot Be Empty (CT080117)
    If [LE2.X28] <> "Y" And IsEmpty([Log.MS.Date.Funding]) Then
        If [#L85]>0 And ([L84]="" Or [L84].ToLower.contains("payoff"))  Then
            FailMsg &= "- " & "Payoff must contain a proper Payee Name. Go to CD Page 3 to process the Payoffs & Payment." & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs -- FHA (JB8117)
    If isFHA And IsEmpty([Log.MS.Date.Ready for Docs]) Then
        'UFMIP cannot be paid by seller
        If [1765] <> "Y" And [#562] > 0.00 Then
            FailMsg &= "- " & "The financed UFMIP amount cannot be paid by the seller. The UFMIP Paid in Cash box is not checked in the Get MI Window but line 902 on the Itemization shows some or all of the UFMIP as being paid by the seller. This is only allowed if the UFMIP is paid in cash. Please correct this prior to completing the milestone." & vbCRLF
        End If
        'UFMIP cannot be marked as paid by "Other"
        If [SYS.X305] = "Other" And [1765] <> "Y" Then
            FailMsg &= "- " & "The UFMIP cannot be set as paid by Other unless the UFMIP is paid in cash. Line 902 of the Itemization currently shows the fee as being paid by Other but the UFMIP amount is financed.  Please correct this prior to completing the milestone." & vbCRLF
        End If
    End If
    
    'Old rule: St: AK Borrower Benefit WS Req Fields (JM081517)
    If state = "AK" And (isNoCashout Or isCashout) And IsEmpty([Log.MS.Date.Funding]) And Left([1401],1)<> "S" Then
        If IsEmpty([NTB.X1]) Then
            FailMsg &= "- " & "For Alaska Refinance, the existing loan note date is required. Go to Net Tangible Benefit to input the date." & vbCRLF
        End If
        If Abs(DateDiff("m", [NTB.X1], [748]))<=12 And Abs(DateDiff("m", [NTB.X1], [748]))<>0 Then
            If [#NTB.X2]=0 Or [#NTB.X3]=0 Or [NTB.X5]="" Or [#NTB.X7]=0 Or [#NTB.X22]=0 Then
                FailMsg &= "- " & "For Alaska Refinance, net tangible benefit must be completed if refinancing within 12 months." & vbCRLF
            End If
        End If
    End If
    
    'Old rule: VVOE Employer Info Requirement (JM031417)
    If IsEmpty([Log.MS.Date.Shipping])  Then
        Dim msg As String
        If Not IsEmpty([CX.PAIR1.BORROWER.FULLNAME]) And (IsEmpty([FE0102#1]) And [FE0115#1]<>"Y") Then
            msg = msg & "- Borr1: " & [CX.PAIR1.BORROWER.FULLNAME] & Environment.NewLine
        End If
        If Not IsEmpty([CX.PAIR1.COBORROWER.FULLNAME]) And (IsEmpty([FE0202#1]) And [FE0215#1]<>"Y") Then
            msg = msg & "- CoBorr1: " & [CX.PAIR1.COBORROWER.FULLNAME] & Environment.NewLine
        End If
        If Not IsEmpty([CX.PAIR2.BORROWER.FULLNAME]) And (IsEmpty([FE0102#2]) And [FE0115#2]<>"Y") Then
            msg = msg & "- Borr2: " & [CX.PAIR2.BORROWER.FULLNAME] & Environment.NewLine
        End If
        If Not IsEmpty([CX.PAIR2.COBORROWER.FULLNAME]) And (IsEmpty([FE0202#2]) And [FE0215#2]<>"Y") Then
            msg = msg & "- CoBorr2: " & [CX.PAIR2.COBORROWER.FULLNAME] & Environment.NewLine
        End If
        If Not IsEmpty([CX.PAIR3.BORROWER.FULLNAME]) And (IsEmpty([FE0102#3]) And [FE0115#3]<>"Y") Then
            msg = msg & "- Borr3: " & [CX.PAIR3.BORROWER.FULLNAME] & Environment.NewLine
        End If
        If Not IsEmpty([CX.PAIR3.COBORROWER.FULLNAME]) And (IsEmpty([FE0202#3]) And [FE0215#3]<>"Y") Then
            msg = msg & "- CoBorr3: " & [CX.PAIR3.COBORROWER.FULLNAME] & Environment.NewLine
        End If
        If Not IsEmpty([CX.PAIR4.BORROWER.FULLNAME]) And (IsEmpty([FE0102#4]) And [FE0115#4]<>"Y") Then
            msg = msg & "- Borr4: " & [CX.PAIR4.BORROWER.FULLNAME] & Environment.NewLine
        End If
        If Not IsEmpty([CX.PAIR4.COBORROWER.FULLNAME]) And (IsEmpty([FE0202#4]) And [FE0215#4]<>"Y") Then
            msg = msg & "- CoBorr4: " & [CX.PAIR4.COBORROWER.FULLNAME] & Environment.NewLine
        End If
        If msg<>"" Then
            FailMsg &= "- " & "The Employer information field is currently blank for the following borrowers. Please go to the VVOE form to complete the required field(s) before finishing the milestone." & Environment.NewLine & msg & vbCRLF
        End If
    End If
    
    'Old rule: VA Unallowable Fee - Itemization Update required (JM072717)
    If isVA And [#CX.VATOTALUNALLOWABLELENCRED] > 0 And Not IsEmpty([CX.VAAUTOITEMIZELENCREDDTIME]) And [@Log.MS.Date.Disclose Ready] >= #12/14/2017# Then
        FailMsg &= "- " & "VA Unallowable Lender Credit has already been applied but there has been a change in fees. Go to VA Borrower Fees and Charges and perform the Auto Itemize Lender Credits." & vbCRLF
    End If
    
    'Old rule: Compliance Failure Hard Stop Non Agency (JG12192017)
    If ([1401].StartsWith("J") Or [1401].StartsWith("N")Or [1401].StartsWith("S")) And [CX.OVERRIDE.COMPLIANCE.RULES]<>"Y" Then
        Dim msg As String
        'Allow QM Fail for all Non-Prime and I/O for Jumbo Updated 2/2/18 JGillis
        'Updated logic, added messaging JMarcelo 4-24-19
        If Left([1401],1) = "N" Or (Left([1401],1) = "J" And [#1177] > 0) Then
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
            If Left([1401],1) = "N" Then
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
                FailMsg &= "- " & "Milestone cannot be completed with a compliance failure. Correct Compliance Review FAIL in order to proceed." & vbCRLF
            End If
        End If
        If msg>"" Then
            FailMsg &= "- " & "For Non-QM loans, a milestone cannot be completed with a compliance failure other than ATR/QM FAIL. Correct Compliance Review FAIL in order to proceed:" & vbCRLF & vbCRLF & msg & vbCRLF
        End If
    End If
    
    'Old rule: Compliance Failure Hard Stop Non Agency (JG12192017)
    If ([1401].StartsWith("J") Or [1401].StartsWith("N")Or [1401].StartsWith("S")) And [CX.OVERRIDE.COMPLIANCE.RULES]<>"Y" Then
        'Allow only PASS/blank on COMPLIANCEREVIEW.X13 at Ready for Docs
        If UCase([COMPLIANCEREVIEW.X13]) <> "PASS" And [COMPLIANCEREVIEW.X13]<>"" And IsEmpty([Log.MS.Date.Ready for Docs]) Then
            FailMsg &= "- " & "Mavent Compliance Review TILA ROR Result: " & [COMPLIANCEREVIEW.X13] & vbCRLF & "Mavent TILA/ROR test must result in PASS in order to proceed. Please ORDER a Mavent review and correct any errors identified. A Mavent Preview will not be sufficient." & vbCRLF
        End If
        'Allow only PASS/blank on COMPLIANCEREVIEW.X14 at Ready for Docs
        If UCase([COMPLIANCEREVIEW.X14]) <> "PASS"  And IsEmpty([Log.MS.Date.Ready for Docs]) Then
            FailMsg &= "- " & "Mavent Compliance Review TILA Tolerance Result: " & [COMPLIANCEREVIEW.X14] & vbCRLF & "Mavent TILA/Tolerance test must result in PASS in order to proceed. Please ORDER a Mavent review and correct any errors identified. A Mavent Preview will not be sufficient." & vbCRLF
        End If
    End If
    
    'Old rule: St: TX HE Not Eligible (JM122717)
    If state = "TX" And (isNoCashout Or isCashout) And isPrimary And isConv And IsEmpty([Log.MS.Date.Ready for Docs]) And [CX.TXHE.ELIGIBLE]<>"YES" And [@3142]>=#1/1/2018# Then
        If ([1401].Contains("TXCONVERT") Or [CX.TX50F2] = "Y") Then
            FailMsg &= "- " & "This TX50a(6) loan is not eligible as a Conversion product to Rate and Term Refinance. You must review the Eligibility." & vbCRLF
        End If
    End If
    
    'Old rule: Compliance Failure Hard Stop (JB120314)
    If Not [1401].StartsWith("J") And Not [1401].StartsWith("N") And Not [1401].StartsWith("S") And [CX.OVERRIDE.COMPLIANCE.RULES]<>"Y" Then
        'Allow only PASS/blank on COMPLIANCEREVIEW.X13 at Ready for Docs
        If UCase([COMPLIANCEREVIEW.X13]) <> "PASS" And [COMPLIANCEREVIEW.X13]<>"" And IsEmpty([Log.MS.Date.Ready for Docs]) Then
            FailMsg &= "- " & "Mavent Compliance Review TILA ROR Result: " & [COMPLIANCEREVIEW.X13] & vbCRLF & "Mavent TILA/ROR test must result in PASS in order to proceed. Please ORDER a Mavent review and correct any errors identified. A Mavent Preview will not be sufficient." & vbCRLF
        End If
        'Allow only PASS/blank on COMPLIANCEREVIEW.X14 at Ready for Docs
        If UCase([COMPLIANCEREVIEW.X14]) <> "PASS" And IsEmpty([Log.MS.Date.Ready for Docs]) Then
            FailMsg &= "- " & "Mavent Compliance Review TILA Tolerance Result: " & [COMPLIANCEREVIEW.X14] & vbCRLF & "Mavent TILA/Tolerance test must result in PASS in order to proceed. Please ORDER a Mavent review and correct any errors identified. A Mavent Preview will not be sufficient." & vbCRLF
        End If
    End If
    
    'Old rule: Compliance Failure Hard Stop (JB120314)
    If Not [1401].StartsWith("J") And Not [1401].StartsWith("N") And Not [1401].StartsWith("S") And [CX.OVERRIDE.COMPLIANCE.RULES]<>"Y" Then
        'Compliance Review Milestone Tests Update 2/20/18 JGillis to handle various exceptions
        'Updated logic, added messaging JMarcelo 4-24-19
        Dim msg As String
        'Require compliance pass on all tests for FHA, USDA, and Conv
        If (Not isVA) Then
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
            FailMsg &= "- " & "Milestone cannot be completed with a compliance failure:" & vbCRLF & vbCRLF & msg & vbCRLF
        End If
    End If
    
    'Old rule: USDA Conditional Commitment Number Req (JM040518)
    If IsEmpty([Log.MS.Date.Funding]) And isFarm Then
        If [1040]="" Then
            FailMsg &= "- " & "Complete the FHA/VA Case # with the USDA Conditional Commitment Number" & vbCRLF
        End If
        If IsEmpty([3042]) Then
            FailMsg &= "- " & "Complete the Case # Assignment Date with the USDA Conditional Commitment Issue Date" & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs -- Title Proposed Coverage (JM040518)
    If IsEmpty([Log.MS.Date.Ready for Docs]) Then
        If [#CX.TITLEREPORTPROPCOVERAGE]<[#2] Then
            FailMsg &= "- " & "Title Report Proposed Coverage must be equal to or not less than the Total Loan Amount" & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs -- Escrow Holdback Agreement
    If [CX.ESCROWHOLDBACK] = "Y" And IsEmpty([Log.MS.Date.Ready for Docs]) Then
        If ([#CX.ESCROWHOLDBACK.FROMBORR]+[#CX.ESCROWHOLDBACK.FROMSELLER])<>[#CX.ESCHOLDBACK24] Then
            FailMsg &= "- " & "The sum of escrow holdback funds from the Borrower(s) and Seller(s) should equal to the Total Escrow Holdback Amount. Please check the amount distribution on the Escrow Holdback Agreement screen." & vbCRLF
        End If
    End If
    
    'Old rule: Jumbo Chase - Principal Reduction Limit (JM051618)
    If [1401].StartsWith("J") And [CX.PRINCIPALREDUCTIONEXCEPT]<>"Y" And IsEmpty([Log.MS.Date.Funding]) Then
        If [CX.ALTCDPYMTREDOVER2500]="Y" Or  [#L89]>2500 Then
            FailMsg &= "- " & "Principal Reduction is limited to $2500.00 on Jumbo loans." & vbCRLF
        End If
    End If
    
    'Old rule: Jumbo/HB Loan Program to Loan Limit (TW122818) - Non-VA
    If isempty([LOG.MS.DATE.Funding]) And Not([1401].StartsWith("N")) And Not([1401].StartsWith("J")) And [3894] = "Y" And ((isConv Or isFarm) And ([@763] >= #1/1/2019# And [@763] <#1/1/2020#)) And (isFHA And ([@3042] >= #1/1/2019# And [@3042] < #1/1/2020#)) Then
        Dim Msg As String = ""
        'jumbo field flagged for Conventional
        If isConv And [3331] = "Jumbo" And Not [1401].StartsWith("J") Then
            Msg = Msg & "This Conventional loan is listed as a Non-Conforming (Jumbo) in the Loan Limit field (field 3331), however, a jumbo loan program has not been selected.  Please select a jumbo Loan Program in the Loan Program field."
        End If
        'jumbo field NOT flagged for Conventional - EXCLUDES HAWAII AND ALASKA
        If isConv And state <> "HI" And state <> "AK"  And [3331] <> "Jumbo" And [#16] = 1 And [1109] > 726525.00 And Not [1401].StartsWith("J") Then
            Msg = Msg & "This Conventional loan is listed as a 1 unit property with a loan amount higher than $726,525, however, a jumbo Loan Program has not been selected.  Please select a jumbo Loan Program in the Loan Program field."
        End If
        If isConv And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [#16] = 2 And [1109] > 930300.00 And Not [1401].StartsWith("J") Then
            Msg = Msg & "This Conventional loan is listed as a 2 unit property with a loan amount higher than $930,300, however, a jumbo Loan Program has not been selected.  Please select a jumbo Loan Program in the Loan Program field."
        End If
        If isConv And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [#16] = 3 And [1109] > 1124475.00 And Not [1401].StartsWith("J") Then
            Msg = Msg & "This Conventional loan is listed as a 3 unit property with a loan amount higher than $1,124,475, however, a jumbo Loan Program has not been selected.  Please select a jumbo Loan Program in the Loan Program field."
        End If
        If isConv And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [#16] = 4 And [1109] > 1397400.00 And Not [1401].StartsWith("J") Then
            Msg = Msg & "This Conventional loan is listed as a 4 unit property with a loan amount higher than $1,397,400, however, a jumbo Loan Program has not been selected.  Please select a jumbo Loan Program in the Loan Program field."
        End If
        If isConv And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [#16] = 1 And [1109] > 484350.00 And [1109] <= 726525.00 And Not [1401].StartsWith("H") Then
            Msg = Msg & "This Conventional loan is listed as a 1 unit property with a loan amount higher than $484,350 and lower than $726,525.01, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If isConv And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [#16] = 2 And [1109] > 620200.00 And [1109] <= 930300.00 And Not [1401].StartsWith("H") Then
            Msg = Msg & "This Conventional loan is listed as a 2 unit property with a loan amount higher than $620,200 and lower than $930,300.01, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If isConv And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [#16] = 3 And [1109] > 749650.00 And [1109] <= 1124475.00 And Not [1401].StartsWith("H") Then
            Msg = Msg & "This Conventional loan is listed as a 3 unit property with a loan amount higher than $749,650 and lower than $1,124,475.01, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If isConv And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [#16] = 4 And [1109] > 931600.00 And [1109] <= 1397400.00 And Not [1401].StartsWith("H") Then
            Msg = Msg & "This Conventional loan is listed as a 4 unit property with a loan amount higher than $931,600 and lower than $1,397,400.01, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        'FHA High-Balance - EXCLUDES HAWAII AND ALASKA
        If (Not isConv) And state <> "HI" And state <> "AK" And [#16] = 1 And [1109] > 484350.00 And Not [1401].StartsWith("H") And Not [1401].Contains("UH") Then
            Msg = Msg & "This Government loan is listed as a 1 unit property with a loan amount higher than $484,350, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If (Not isConv) And state <> "HI" And state <> "AK" And [#16] = 2 And [1109] > 620200.00 And Not [1401].StartsWith("H") And Not [1401].Contains("UH") Then
            Msg = Msg & "This Government loan is listed as a 2 unit property with a loan amount higher than $620,200, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If (Not isConv) And state <> "HI" And state <> "AK" And [#16] = 3 And [1109] > 749650.00 And Not [1401].StartsWith("H") And Not [1401].Contains("UH") Then
            Msg = Msg & "This Government loan is listed as a 3 unit property with a loan amount higher than $749,650, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If (Not isConv) And state <> "HI" And state <> "AK" And [#16] = 4 And [1109] > 931600.00 And Not [1401].StartsWith("H") And Not [1401].Contains("UH") Then
            Msg = Msg & "This Government loan is listed as a 4 unit property with a loan amount higher than $931,600, however, a high balance loan program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        'Jumbo or HB program incorrectly selected for conforming loan - EXCLUDES HAWAII AND ALASKA
        If [#16] = 1 And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [1109] <= 484350.00 And ([1401].StartsWith("H") Or [1401].StartsWith("J") Or [1401].Contains("UH")) Then
            Msg = Msg & "This loan is listed as a 1 unit property with a loan amount lower than $484,350.01, however, either a high balance or jumbo Loan Program has been selected.  Please select a standard Loan Program in the Loan Program field."
        End If
        If [#16] = 2 And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [1109] <= 620200.00 And ([1401].StartsWith("H") Or [1401].StartsWith("J") Or [1401].Contains("UH")) Then
            Msg = Msg & "This loan is listed as a 2 unit property with a loan amount lower than $620,200.01, however, either a high balance or jumbo Loan Program has been selected.  Please select a standard Loan Program in the Loan Program field."
        End If
        If [#16] = 3 And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [1109] <= 749650.00 And ([1401].StartsWith("H") Or [1401].StartsWith("J") Or [1401].Contains("UH")) Then
            Msg = Msg & "This loan is listed as a 3 unit property with a loan amount lower than $749,650.01, however, either a high balance or jumbo Loan Program has been selected.  Please select a standard Loan Program in the Loan Program field."
        End If
        If [#16] = 4 And state <> "HI" And state <> "AK" And [3331] <> "Jumbo" And [1109] <= 931600.00 And ([1401].StartsWith("H") Or [1401].StartsWith("J") Or [1401].Contains("UH")) Then
            Msg = Msg & "This loan is listed as a 4 unit property with a loan amount lower than $931,600.01, however, either a high balance or jumbo Loan Program has been selected.  Please select a standard Loan Program in the Loan Program field."
        End If
        'jumbo field NOT flagged for Conventional - HAWAII/ALASKA
        If isConv And (state = "HI" Or state = "AK") And [3331] <> "Jumbo" And [#16] = 1 And [1109] > 1089787.00 And Not [1401].StartsWith("J") Then
            Msg = Msg & "This Conventional loan is listed as a 1 unit property with a loan amount higher than $1,089,787, however, a jumbo Loan Program has not been selected.  Please select a jumbo Loan Program in the Loan Program field."
        End If
        If isConv And (state = "HI" Or state = "AK") And [3331] <> "Jumbo" And [#16] = 2 And [1109] > 1395450.00 And Not [1401].StartsWith("J") Then
            Msg = Msg & "This Conventional loan is listed as a 2 unit property with a loan amount higher than $1,395,450, however, a jumbo Loan Program has not been selected.  Please select a jumbo Loan Program in the Loan Program field."
        End If
        If isConv And (state = "HI" Or state = "AK") And [3331] <> "Jumbo" And [#16] = 3 And [1109] > 1686700.00 And Not [1401].StartsWith("J") Then
            Msg = Msg & "This Conventional loan is listed as a 3 unit property with a loan amount higher than $1,686,700, however, a jumbo Loan Program has not been selected.  Please select a jumbo Loan Program in the Loan Program field."
        End If
        If isConv And (state = "HI" Or state = "AK") And [3331] <> "Jumbo" And [#16] = 4 And [1109] > 2096100.00 And Not [1401].StartsWith("J") Then
            Msg = Msg & "This Conventional loan is listed as a 4 unit property with a loan amount higher than $2,096,100, however, a jumbo Loan Program has not been selected.  Please select a jumbo Loan Program in the Loan Program field."
        End If
        If isConv And (state = "HI" Or state = "AK") And [3331] <> "Jumbo" And [#16] = 1 And [1109] > 726525.00 And [1109] <= 1089787.00 And Not [1401].StartsWith("H") Then
            Msg = Msg & "This Conventional loan is listed as a 1 unit property with a loan amount higher than $726,525.00 and lower than $1,089,787.01, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If isConv And (state = "HI" Or state = "AK") And [3331] <> "Jumbo" And [#16] = 2 And [1109] > 930300.00 And [1109] <= 1395450.00 And Not [1401].StartsWith("H") Then
            Msg = Msg & "This Conventional loan is listed as a 2 unit property with a loan amount higher than $930,300.00 and lower than $1,395,450.01, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If isConv And (state = "HI" Or state = "AK") And [3331] <> "Jumbo" And [#16] = 3 And [1109] > 1124475.00 And [1109] <= 1686700.00 And Not [1401].StartsWith("H") Then
            Msg = Msg & "This Conventional loan is listed as a 3 unit property with a loan amount higher than $1,124,475.00 and lower than $1,686,700.01, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If isConv And (state = "HI" Or state = "AK") And [3331] <> "Jumbo" And [#16] = 4 And [1109] > 1397400.00 And [1109] <= 2096100.00 And Not [1401].StartsWith("H") Then
            Msg = Msg & "This Conventional loan is listed as a 4 unit property with a loan amount higher than $1,397,400.00 and lower than $2,096,100.01, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        'FHA High-Balance - HAWAII/ALASKA
        If (Not isConv) And (state = "HI" Or state = "AK") And [#16] = 1 And [1109] > 726525.00 And Not [1401].StartsWith("H") And Not [1401].Contains("UH") Then
            Msg = Msg & "This Government loan is listed as a 1 unit property with a loan amount higher than $726,525.00, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If (Not isConv) And (state = "HI" Or state = "AK") And [#16] = 2 And [1109] > 930300.00 And Not [1401].StartsWith("H") And Not [1401].Contains("UH") Then
            Msg = Msg & "This Government loan is listed as a 2 unit property with a loan amount higher than $930,300.00, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If (Not isConv) And (state = "HI" Or state = "AK") And [#16] = 3 And [1109] > 1124475.00 And Not [1401].StartsWith("H") And Not [1401].Contains("UH") Then
            Msg = Msg & "This Government loan is listed as a 3 unit property with a loan amount higher than $1,124,475.00, however, a high balance Loan Program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        If (Not isConv) And (state = "HI" Or state = "AK") And [#16] = 4 And [1109] > 1397400.00 And Not [1401].StartsWith("H") And Not [1401].Contains("UH") Then
            Msg = Msg & "This Government loan is listed as a 4 unit property with a loan amount higher than $1,397,400.00 , however, a high balance loan program has not been selected.  Please select a high balance Loan Program in the Loan Program field."
        End If
        'Don't allow milestone completion if with errors
        If Msg > "" Then
            FailMsg &= "- " & "This milestone cannot be completed until the following items have been resolved:  " & Msg & vbCRLF
        End If
    End If
    
    'Old rule: Min/Max Late fee amount Req (JM120318)
    If (state = "AL" Or state = "AK" Or state = "CA" Or state = "KS" Or state = "MA" Or state = "AL" Or state = "MN" Or state = "WV") And IsEmpty([Log.MS.Date.Purchased]) Then
        Dim msg As String
        If state="AL" Or state="WV" Then
            If IsEmpty([2831]) Then
                msg = msg & "- Min late fee amount required"
            End If
            If IsEmpty([2832]) Then
                msg = msg & "- Max late fee amount required"
            End If
        End If
        If state="AK" And [#1109]<25000 Then
            If IsEmpty([2831]) Then
                msg = msg & "- Min late fee amount required"
            End If
            If IsEmpty([2832]) Then
                msg = msg & "- Max late fee amount required"
            End If
        End If
        If state="MA" And [#1109]<6000 Then
            If IsEmpty([2831]) Then
                msg = msg & "- Min late fee amount required"
            End If
            If IsEmpty([2832]) Then
                msg = msg & "- Max late fee amount required"
            End If
        End If
        If state="CA" And ([#674]<6 Or [#3876]<5.00) Then
            If IsEmpty([2831]) Then
                msg = msg & "- Min late fee amount required"
            End If
            If IsEmpty([2832]) Then
                msg = msg & "- Max late fee amount required"
            End If
        End If
        If state="MN" And ([#674]<5 Or [#3876]<8.58) Then
            If IsEmpty([2831]) Then
                msg = msg & "- Min late fee amount required"
            End If
            If IsEmpty([2832]) Then
                msg = msg & "- Max late fee amount required"
            End If
        End If
        If state="KS" And [#353]>100 Then
            If IsEmpty([2831]) Then
                msg = msg & "- Min late fee amount required"
            End If
            If IsEmpty([2832]) Then
                msg = msg & "- Max late fee amount required"
            ElseIf [#2832]>25 Then
                msg = msg & "- Max late fee cannot be more than $25"
            End If
        End If
        If msg > "" Then
            FailMsg &= "- " & "Late Fee entry failures found:" & vbCRLF & msg & vbCRLF
        End If
    End If
    
    'Old rule: Real Estate Buyer Seller Agent Validation (JM030419)
    If IsEmpty([Log.MS.Date.Ready for Docs]) And isPurch  And [@3142] >= #10/3/2015#  And ([CX.NOBUYERAGENT]<>"Y" Or [CX.NOSELLERAGENT]<>"Y") Then
        If ([CX.NOBUYERAGENT] = "Y" Or [CX.NOSELLERAGENT] = "Y") And [CX.NOBUYERSELLERAGENT]="" Then
            FailMsg &= "- " & "No Buyer Agent or No Seller Agent flag requires a reason. Please go to the Real Estate Brokers Information screen and select a reason from the dropdown." & vbCRLF
        End If
    End If
    
    'Old rule: VA Full Doc Refinance NTB Test must Pass (JM100319)
    If isVA And [19].Contains("Refinance") And [CX.NTB.TESTRESULT] <> "Yes" And [MORNET.X67] = "FullDocumentation" Then
        FailMsg &= "- " & "The Net Tangible Benefit test for a VA Refinance did not pass. Go to the Net Tangible Benefit form to update information and confirm that loan passes the Net Tangible Benefit test in order to proceed" & vbCRLF
    End If
    
    'Old rule: Section 32 Failure Hard Stop (JB011215)
    If isPrimary And [S32DISC.X51] = "does" Then
        'hard stop for section 32 failure
        FailMsg &= "- " & "This loan exceeds the APR or Fees threshold for Section 32 HOEPA.  Please make the appropriate changes to the interest rate or loan fees in order to proceed." & vbCRLF
    End If
    
    'Old rule: Escrow Holdback VOL Entry Validation (JM042220)
    If isConv And [19].Contains("Refinance") And [#CX.ESCHOLDBACK24]>0 Then
        Dim SearchNum As Integer
        Dim SearchName As String
        Dim SearchType As String
        Dim SearchBal As Decimal
        Dim ResultVal As Integer = -1
        For SearchNum = 0 To 14
            SearchName = Pick(SearchNum,[FL0102],[FL0202],[FL0302],[FL0402],[FL0502],[FL0602],[FL0702],[FL0802],[FL0902],[FL1002],[FL1102],[FL1202],[FL1302],[FL1402],[FL1502])
            SearchType = Pick(SearchNum,[FL0108],[FL0208],[FL0308],[FL0408],[FL0508],[FL0608],[FL0708],[FL0808],[FL0908],[FL1008],[FL1108],[FL1208],[FL1308],[FL1408],[FL1508])
            SearchBal = Pick(SearchNum,[#FL0113],[#FL0213],[#FL0313],[#FL0413],[#FL0513],[#FL0613],[#FL0713],[#FL0813],[#FL0913],[#FL1013],[#FL1113],[#FL1213],[#FL1313],[#FL1413],[#FL1513])
            'Search for a VOL entry that match name Carrington Mortgage Services with Other Liability type and Balance that matches the Escrow Holdback. Result value should be 0 or greater if exact match is found, value remains -1 if no match is found
            If SearchName.ToUpper.Contains("CARRINGTON MORTGAGE SERVICES") And SearchType = "OtherLiability" And SearchBal = [#CX.ESCHOLDBACK24] And [#CX.ESCHOLDBACK24]>0 Then
                ResultVal = SearchNum
            End If
        Next
        'Fail message if no matches found
        If ResultVal = -1 Then
            FailMsg &= "- " & "VOL entry required For Escrow Holdback. Please add an entry showing:" & vbCRLF & "- Carrington Mortgage Services" & vbCRLF & "- Other Liability type" & vbCRLF & "- Balance should match the Escrow Holdback amount In the Quick Entry – VOL window" & vbCRLF & "- Check the Include box In the Payoffs And Payments window to ensure Cash to Close matches on CD and 1003" & vbCRLF
        End If
    End If
    
    'Old rule: FEMA Damage Selection Required  (JM040720)
    If [CX.FEMA.REINSPECTIONREQUIRED] = "Y" Then
        If [CX.FEMA.DAMAGE]="" Or [CX.FEMA.DAMAGE]="Damage Repairs Needed" Or [CX.FEMA.DAMAGE]="Damage Not Repairable" Then
            FailMsg &= "- " & "Damage Reported selections: blank, 'Damage Repairs Needed', 'Damage Not Repairable' are not acceptable. Please reach out to your Manager for next steps." & vbCRLF
        End If
    End If
    
    'Old rule: HPML Section 35 2nd Appraisal Required (JM060120)
    If [CX.HPML2NDAPPRAISALREQ] = "does" And IsEmpty([Log.MS.Date.Funding]) And IsEmpty([CX.APPRAISAL2NDRECEIVED]) Then
        FailMsg &= "- " & "2nd Appraisal Received Date required" & vbCRLF
    End If
    
    'Old rule: Underwriting Review -- Freddie LQA
    If IsEmpty([Log.MS.Date.Ready For Docs]) And isConv And [1543] = "LP" Then
        If [CX.LQA3] = "Ineligible" Then
            FailMsg &= "- " & "The LQA purchase eligibility for Funding is listed as Ineligible.  The loan cannot move forward with this status.  Please update the status accordingly on the LQA Submission Tracking Summary screen." & vbCRLF
        End If
    End If
    
    'Old rule: Underwriting Review -- Freddie LQA
    If IsEmpty([Log.MS.Date.Ready For Docs]) And isConv And [1543] = "LP" Then
        If [CX.LQA2] = "Red" Then
            FailMsg &= "- " & "The LQA risk assessment for Underwriting is listed as Red.  The loan cannot move forward with this status.  Please update the status accordingly on the LQA Submission Tracking Summary screen in the Underwriting section." & vbCRLF
        End If
        If [CX.LQA2] = "Error" Then
            FailMsg &= "- " & "The LQA risk assessment for RFD is listed as Error.  The loan cannot move forward with this status.  Please update the status accordingly on the LQA Submission Tracking Summary screen in the Underwriting section." & vbCRLF
        End If
    End If
    
    'Old rule: Underwriting Review -- Freddie LQA
    If IsEmpty([Log.MS.Date.Ready For Docs]) And isConv And [1543] = "LP" Then
        If [CX.LQA2] = "Yellow" And [CX.LQA10] = "" Then
            FailMsg &= "- " & "The LQA Underwriter risk assessment is listed as Yellow but there is no explanation in the Notes section.  The loan cannot move forward with a yellow risk assessment status unless an explanation of the assessment is provided in the Notes section of the LQA Submission Tracking Screen. Please return to the screen and provide the explanation." & vbCRLF
        End If
    End If
End If

If noChan Or isRetail Or isWhole Then
    'Old rule: St: TX Home Equity Loan Program Validation (JM061318)
    If state = "TX" And isConv And [19].Contains("Refinance") And IsEmpty([Log.MS.Date.Funding]) Then
        If [CX.TXCASHOUTHOMEEQUITY]="No" And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") Then
            FailMsg &= "- " & "This is not identified as a Texas Home Equity loan but a Texas Home Equity loan program was selected. Please select the correct loan program or change your answer to the Texas Home Equity question." & vbCRLF
        End If
        If [CX.TXCASHOUTHOMEEQUITY]="Yes" And Not [1401].Contains("TX") And [CX.TXHOMEEQUITY] <> "Y" And [CX.TX50F2] <> "Y"  Then
            FailMsg &= "- " & "This is a Texas Home Equity loan but the loan program selected is not a Texas Home Equity loan program. Please select the correct loan program or change your answer to the Texas Home Equity question." & vbCRLF
        End If
    End If
    
    'Old rule: SC Attorney Pref used in specified documents (JM062019)
    If state="SC" And IsEmpty([Log.MS.Date.Ready for Docs]) Then
        'Fail if SC Validation Rule Failure without override on non-Investment Props
        If Not isempty([CX.SC.VALIDATION]) And isempty([CX.SC.VALIDATION.OVERRIDE]) And (Not isInvest) Then
            FailMsg &= "- " & "There is an outstanding validation error on the SC Attorney Preference Requirements form.  Go to that form to resolve in order to proceed." & vbCRLF
        End If
    End If
    
    'Old rule: St: DC Loan Commitment Req Validation (JM081619)
    If state="DC" And [CX.OVERRIDEALERTFLAGBUTTON]<>"Y" And IsEmpty([Log.MS.Date.Funding Review]) And [@MS.START]>=#10/3/2019# Then
        If [#CX.DIFF.CDSENTCLOSINGDATE]<3 And Not IsEmpty([CX.LOANCOMMITMENTSENTWITHCD]) Then
            FailMsg &= "- " & "There should be a 3 calendar day gap between the DC Written Commitment Sent Date and Closing Date" & vbCRLF
        End If
    End If
    
    'Old rule: Investment Advantage Vesting Info Validation (JM102419)
    If IsEmpty([Log.MS.Date.Ready for Docs]) Then
        Dim msg As String = ""
        Dim cond1 As String = "CIA - Requirements for Vesting in the Name of a Business Entity"
        Dim cond2 As String = "CIA - Closing in the Name of a Business Entity"
        If [1401].Contains("INVADV") And ([CX.UWCOPENPTD].Contains(cond1) Or [CX.UWCOPENPTF].Contains(cond2)) Then
            If [1859]="" Then
                msg = msg & "- Corp/Trust 1 Name is required" & vbCRLF
            End If
            If [1860]="" Then
                msg = msg & "- Corp/Trust 1 Org State is required" & vbCRLF
            End If
            If [1861]="" Then
                msg = msg & "- Corp/Trust 1 Org Type is required" & vbCRLF
            End If
            If [1871]<>"Individual" Then
                msg = msg & "- Line 1 Vesting Type must be set to 'Individual'" & vbCRLF
            End If
            If [TR0104]<>"Officer" Then
                msg = msg & "- Line 2 Vesting Type must be set to 'Officer'" & vbCRLF
            End If
            If [TR0106]<>"Trust 1" Then
                msg = msg & "- Line 2 Trustee Of must be set to 'Trust 1'" & vbCRLF
            End If
        Else
            If [1871]<>"Individual" Then
                msg = msg & "- Line 1 Vesting Type must be set to 'Individual'" & vbCRLF
            End If
        End If
        If msg>"" Then
            FailMsg &= "- " & "The Vesting fields are not setup to show this is vesting in LLC, so Closing Docs will not be drawn accurately. Please complete the Corporation/Trust 1 fields and ensure Officer of the Corporation is added. Please correct the following Vesting Information issues:" & vbCRLF & vbCRLF & msg & vbCRLF
        End If
    End If
    
    'Old rule: Payoff Amount and Calculated Payoff Total Validation (JM072120)
    If IsEmpty([Log.MS.Date.Funding]) And [CX.OVRIDEPYOFFCALCVAL]<>"Y" And [CX.CMSPAIDOFFLN]<>"" Then
        If [#CX.PAYOFF.TOTAL]<>[#CX.PAYOFF.SUMOFCHRGSCREDS] Then
            FailMsg &= "- " & "Payoff Amount does not equal calculated total. Go to Payoff Request form and select Get Payoff Data" & vbCRLF
        End If
    End If
    
    'Old rule: IA Comparable Rate (JM080521)
    If state="IA" And isPrimary And [#NEWHUD.X1150]>0 Then
        If IsEmpty([Log.MS.Date.Ready for Docs]) And Not IsEmpty([761]) And [#CX.DISCLOSED.SNAP.3]<>[#3] Then
            If ([#CX.IACOMPARABLERATE]>0 And [#CX.IACOMPARABLERATE]<=[#3]) Then
                FailMsg &= "- " & "Note Rate has changed. A Comparable Rate greater than the Note Rate is required." & vbCRLF
            End If
        End If
    End If
    
    'Old rule: Section 184 - HPML Loan Hardstop
    If [1881] = "C.Sec184" And [CX.HPMLFLAG] = "Does" Then
        FailMsg &= "- " & "Section 184 HMPL loans are not permitted" & vbCRLF
    End If
    
    'Old rule: St: GA Notice of Right to Select Attorney Validation Errors
    If state = "GA" And IsEmpty([Log.MS.Date.Ready for Docs]) And [@Log.MS.Date.Disclose Ready] > #6/18/2023# Then
        If [CX.SC.VALIDATION] <> "" And [CX.SC.OVERRIDECOMMENTS] = "" Then
            FailMsg &= "- " & "Validation error messages are present in the GA Notice of Right to Select Attorney form. Please address before advancing the milestone." & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs -- Est. Closing/Closing/Doc Date (JM092315)
    If IsEmpty([Log.MS.Date.Ready for Docs]) Then
        'bypass if override for sunday signing is yes TR1.25.19
        If [CX.OVERRIDE.SUNDAYSIGN] <> "Y" Then
            If [@748]<[@3147] Or [@763]<[@3147] Or [@L770]<[@3147] Then
                FailMsg &= "- " & "Estimated Closing Date / Closing Date / Document Date should be on or after the Earliest Closing Date" & vbCRLF
            End If
        End If
    End If
    
    'Old rule: Payoff Request (PR82117)
    If [@CX.PAYOFF3] <= #7/26/2017# And IsEmpty([Log.MS.Date.Ready for Docs]) And [CX.PAYOFFLETTERNUMBER].Contains("331") And [CX.PAYOFF1] = "Payoff - Internal E360" Then
        FailMsg &= "- " & "Please go to Payoff Request screen and request payoff to refresh the payoff amount." & vbCRLF
    End If
    
    'Old rule: 47. Ready for Docs -- My Loan Detail Requirements (KS121819)
    If Not ([MORNET.X67].Contains("Stream") And [CX.CMSPAIDOFFYESNO] = "Y" And isRetail And IsEmpty([Log.MS.Date.Ready for Docs])) Then
        If ([CX.MLDSTATBORRP1] <> "" Or [CX.MLDSTATBORRP2] <> "" Or [CX.MLDSTATCOBORRP1] <> "") And ([CX.MLDSTATBORRP1] <> "Certification Complete" And [CX.MLDSTATBORRP2] <> "Certification Complete" And [CX.MLDSTATCOBORRP1] <> "Certification Complete") And [CX.MLDOVERRIDE] <> "Y" Then
            FailMsg &= "- " & "The My Loan Detail Certification must be completed by at least one borrower present on the loan." & vbCRLF
        End If
    End If
    
    'Old rule: Loan Limits 2020 - VA (TR040620)
    If IsEmpty([Log.MS.Date.Funding]) And [@763] >= #1/1/2020# And [@763] < #1/1/2021# And isVA And [3894] = "Y" Then
        'VA 2020 Loan Limits - added 4/6/2020 TRodriguez
        Dim product As String
        Dim limit As Decimal
        'Determine Conforming Limits based on State and Units
        If state="HI" Or state="AK" Then
            limit = Pick([#16]-1, 765600, 980325, 1184925, 1472550)
        Else
            limit = Pick([#16]-1, 510400, 653550, 789950, 981700)
        End If
        'Determine if Jumbo program should be used
        If [3331]<>"Jumbo" And [#1109]>limit Then
            product = "High Balance"
        Else If [3331]<>"Jumbo" And [#1109]<=limit Then
            product = "Conforming"
        End If
        'Check if conforming indicator is Jumbo but HB program isn't selected
        If [3331]="Jumbo" And Not [1401].StartsWith("H")  Then
            FailMsg &= "- " & "This loan is listed as a Non-Conforming (Jumbo) in the Loan Limit field (field 3331), however, a High Balance loan program has not been selected. Select a High Balance loan program in order to proceed." & vbCRLF
            'Check if conforming limit is exceeded and HB program isn't selected
        Else If product = "High Balance" And Not [1401].StartsWith("H") Then
            FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
            'Check if loan amount is equal to or lower than conforming limit and Conforming program isn't selected
        Else If product = "Conforming" And [1401].StartsWith("H") Then
            FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " equal to or lower than the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
        Else
            'Do Nothing
        End If
    End If
    
    'Old rule: Loan Limits 2021 - All Loan Types (JM120320)
    If [@763] < #1/1/2022#  And [3894] = "Y" Then
        'Loan Limits Updates for 2021 JMarcelo 12/1/2020
        Dim product As String
        Dim limit As Decimal
        'Determine Conforming Limits based on State and Units
        If state="HI" Or state="AK" Then
            limit = Pick([#16]-1, 822375, 1053000, 1272750, 1581750)
        Else
            limit = Pick([#16]-1, 548250, 702000, 848500, 1054500)
        End If
        'Determine if Jumbo program should be used ([3331] dropdown options: null, Conforming, and Jumbo)
        If [3331]="Conforming" And [#1109]>limit Then
            product = "High Balance"
        ElseIf [3331]="Conforming" And [#1109]<=limit Then
            product = "Conforming"
        ElseIf [3331]="Jumbo" And [#1109]>limit Then
            product = "Jumbo"
        End If
        'VA Validations
        If isVA And ([@763]>=#1/1/2021# And [@763]<#1/1/2022#) Then
            'Jumbo product but HB program isn't selected
            If product = "Jumbo" And Not [1401].StartsWith("H")  Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & ", however, a High Balance loan program has not been selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'High Balance product but HB program isn't selected
            ElseIf product = "High Balance" And Not [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'Conventional Validations
        ElseIf Not [1401].StartsWith("N") And isConv And ([@763]>=#1/1/2021# And [@763]<#1/1/2022#) Then
            'Jumbo product but Jumbo program isn't selected
            If product = "Jumbo" And Not [1401].StartsWith("J")  Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & ", however, a Jumbo loan program has not been selected. Select a Jumbo loan program in order to proceed." & vbCRLF
                'High Balance product but HB program isn't selected
            ElseIf product = "High Balance" And Not [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And Not [1401].StartsWith("C") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'USDA Validations
        ElseIf Not [1401].StartsWith("N") And isFarm And ([@763]>=#1/1/2021# And [@763]<#1/1/2022#) Then
            'High Balance product but HB program isn't selected
            If (product = "High Balance" Or product = "Jumbo") And Not [1401].StartsWith("UH") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And [1401].StartsWith("UH") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'FHA Validations
        ElseIf Not [1401].StartsWith("N") And isFHA And ([@763]>=#1/1/2021# And [@763]<#1/1/2022#) Then
            'High Balance product but HB program isn't selected
            If (product = "High Balance" Or product = "Jumbo") And Not [1401].StartsWith("H") Then
                FailMsg &= "- " & "This Non-Conforming (Jumbo) loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
        End If
    End If
    
    'Old rule: Loan Limits 2022 - All Loan Types (KS121521)
    If IsEmpty([Log.MS.Date.Funding]) And [3894] = "Y" And [@763] >= #1/1/2022# And [@763] < #1/1/2023# Then
        'Loan Limits Updates for 2022 KStekol 12/15/2021
        Dim product As String
        Dim limit As Decimal
        'Determine Conforming Limits based on State and Units
        If state="HI" Or state="AK" Then
            limit = Pick([#16]-1, 970800, 1243050, 1502475, 1867275)
        Else
            limit = Pick([#16]-1, 647200, 828200, 1001650, 1244850)
        End If
        'Determine if Jumbo program should be used ([3331] dropdown options: null, Conforming, and Jumbo)
        If [3331]="Conforming" And [#1109]>limit Then
            product = "High Balance"
        ElseIf [3331]="Conforming" And [#1109]<=limit Then
            product = "Conforming"
        ElseIf [3331]="Jumbo" And [#1109]>limit Then
            product = "Jumbo"
        End If
        'VA Validations
        If isVA And (IsEmpty([763]) Or [@763]>=#1/1/2022#) Then
            'Jumbo product but HB program isn't selected
            If product = "Jumbo" And Not [1401].StartsWith("H")  Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & ", however, a High Balance loan program has not been selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'High Balance product but HB program isn't selected
            ElseIf product = "High Balance" And Not [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'Conventional Validations
        ElseIf Not [1401].StartsWith("N") And isConv And (IsEmpty([763]) Or [@763]>=#1/1/2022#) Then
            'Jumbo product but Jumbo program isn't selected
            If product = "Jumbo" And Not [1401].StartsWith("J")  Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & ", however, a Jumbo loan program has not been selected. Select a Jumbo loan program in order to proceed." & vbCRLF
                'High Balance product but HB program isn't selected
            ElseIf product = "High Balance" And Not [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And Not [1401].StartsWith("C") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'USDA Validations
        ElseIf Not [1401].StartsWith("N") And isFarm And (IsEmpty([763]) Or [@763]>=#1/1/2022#) Then
            'High Balance product but HB program isn't selected
            If (product = "High Balance" Or product = "Jumbo") And Not [1401].StartsWith("UH") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And [1401].StartsWith("UH") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'FHA Validations
        ElseIf Not [1401].StartsWith("N") And isFHA And (IsEmpty([3042]) Or [@3042]>=#1/1/2022#) Then
            'High Balance product but HB program isn't selected
            If (product = "High Balance" Or product = "Jumbo") And Not [1401].StartsWith("H") Then
                FailMsg &= "- " & "This Non-Conforming (Jumbo) loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
        End If
    End If
    
    'Old rule: Loan Limits 2024 - All Loan Types (PJA122023)
    If IsEmpty([Log.MS.Date.Funding]) And [3894] = "Y" And [@763] >= #1/1/2024# Then
        'Loan Limits Updates for 2024 - PAleman 12/20/2023
        Dim product As String
        Dim limit As Decimal
        Dim conf As String = [3331]
        Dim loanAmt As Decimal = [#1109]
        Dim prodCode As String = [1401]
        Dim loanType As String = [1172]
        Dim closingDt As Date = [@763]
        'Loan Limit Updates for 2027 - PJA // MLD-10593
        'Determine Conforming Limits based on State and Units, by Estimated Closing Date (763)
        Dim nonContiguous As Boolean = (state="HI" Or state="AK" Or state="GU" Or state="VI")
        If closingDt >= #1/1/2027# Then
            If nonContiguous Then
                limit = Pick([#16]-1, 1283100, 1642875, 1985850, 2468025)
            Else
                limit = Pick([#16]-1, 855400, 1095250, 1323900, 1645350)
            End If
        Else
            If nonContiguous Then
                limit = Pick([#16]-1, 1149825, 1472250, 1779525, 2211600)
            Else
                limit = Pick([#16]-1, 766550, 981500, 1186350, 1474400)
            End If
        End If
        'Determine if Jumbo program should be used ([3331] dropdown options: null, Conforming, and Jumbo)
        If conf="Conforming" And loanAmt>limit Then
            product = "High Balance"
        ElseIf conf="Conforming" And loanAmt<=limit Then
            product = "Conforming"
        ElseIf conf="Jumbo" And loanAmt>limit Then
            product = "Jumbo"
        End If
        'VA Validations
        If loanType = "VA" And (IsEmpty(closingDt) Or closingDt>=#1/1/2024#) Then
            'Jumbo product but HB program isn't selected
            If product = "Jumbo" And Not prodCode.StartsWith("H")  Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & ", however, a High Balance loan program has not been selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'High Balance product but HB program isn't selected
            ElseIf product = "High Balance" And Not prodCode.StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prodCode & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And prodCode.StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prodCode & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'Conventional Validations
        ElseIf Not prodCode.StartsWith("N") And Not prodCode.StartsWith("S") And loanType="Conventional" And (IsEmpty(closingDt) Or closingDt>=#1/1/2024#) Then
            'Jumbo product but Jumbo program isn't selected
            If product = "Jumbo" And Not prodCode.StartsWith("J")  Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & ", however, a Jumbo loan program has not been selected. Select a Jumbo loan program in order to proceed." & vbCRLF
                'High Balance product but HB program isn't selected
            ElseIf product = "High Balance" And Not prodCode.StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prodCode & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And Not prodCode.StartsWith("C") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prodCode & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'USDA Validations
        ElseIf Not prodCode.StartsWith("N") And Not prodCode.StartsWith("S") And loanType="FarmersHomeAdministration" And (IsEmpty(closingDt) Or closingDt>=#1/1/2024#) Then
            'High Balance product but HB program isn't selected
            If (product = "High Balance" Or product = "Jumbo") And Not prodCode.StartsWith("UH") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prodCode & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And prodCode.StartsWith("UH") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prodCode & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'FHA Validations
        ElseIf Not prodCode.StartsWith("N") And Not prodCode.StartsWith("S") And loanType="FHA" And (IsEmpty([3042]) Or [@3042]>=#1/1/2024#) Then
            'High Balance product but HB program isn't selected
            If (product = "High Balance" Or product = "Jumbo") And Not prodCode.StartsWith("H") Then
                FailMsg &= "- " & "This Non-Conforming (Jumbo) loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prodCode & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And prodCode.StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prodCode & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
        End If
    End If
    
    'Old rule: Loan Limits 2023 - All Loan Types (PJA122023)
    If IsEmpty([Log.MS.Date.Funding]) And [3894] = "Y" And [@763] >= #1/1/2023# And [@763] < #1/1/2024# Then
        'Loan Limits Updates for 2023 - PAleman 12/20/2023
        Dim product As String
        Dim limit As Decimal
        'Determine Conforming Limits based on State and Units
        If state="HI" Or state="AK" Then
            limit = Pick([#16]-1, 1089300, 1394775, 1685850, 2095200)
        Else
            limit = Pick([#16]-1, 726200, 929850, 1123900, 1396850)
        End If
        'Determine if Jumbo program should be used ([3331] dropdown options: null, Conforming, and Jumbo)
        If [3331]="Conforming" And [#1109]>limit Then
            product = "High Balance"
        ElseIf [3331]="Conforming" And [#1109]<=limit Then
            product = "Conforming"
        ElseIf [3331]="Jumbo" And [#1109]>limit Then
            product = "Jumbo"
        End If
        'VA Validations
        If isVA And (IsEmpty([763]) Or [@763]>=#1/1/2023#) Then
            'Jumbo product but HB program isn't selected
            If product = "Jumbo" And Not [1401].StartsWith("H")  Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & ", however, a High Balance loan program has not been selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'High Balance product but HB program isn't selected
            ElseIf product = "High Balance" And Not [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'Conventional Validations
        ElseIf Not [1401].StartsWith("N") And isConv And (IsEmpty([763]) Or [@763]>=#1/1/2023#) Then
            'Jumbo product but Jumbo program isn't selected
            If product = "Jumbo" And Not [1401].StartsWith("J")  Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & ", however, a Jumbo loan program has not been selected. Select a Jumbo loan program in order to proceed." & vbCRLF
                'High Balance product but HB program isn't selected
            ElseIf product = "High Balance" And Not [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And Not [1401].StartsWith("C") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'USDA Validations
        ElseIf Not [1401].StartsWith("N") And isFarm And (IsEmpty([763]) Or [@763]>=#1/1/2023#) Then
            'High Balance product but HB program isn't selected
            If (product = "High Balance" Or product = "Jumbo") And Not [1401].StartsWith("UH") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And [1401].StartsWith("UH") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
            'FHA Validations
        ElseIf Not [1401].StartsWith("N") And isFHA And (IsEmpty([3042]) Or [@3042]>=#1/1/2023#) Then
            'High Balance product but HB program isn't selected
            If (product = "High Balance" Or product = "Jumbo") And Not [1401].StartsWith("H") Then
                FailMsg &= "- " & "This Non-Conforming (Jumbo) loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " exceeding the conforming limit $" & limit & ", however this " & [1401] & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
                'Conforming product but Conforming program isn't selected
            ElseIf product = "Conforming" And [1401].StartsWith("H") Then
                FailMsg &= "- " & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & [1109] & " which is within the conforming limit of $" & limit & ", however this " & [1401] & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
            Else
                'Do Nothing
            End If
        End If
    End If
    
    'Old rule: TX Plan Code Validation (TR02202024)
    If isConv And state="TX" Then
        Dim planCode As String = [1881]
        'Require C.TXHomeEqConvert plancode on TX Conversion 50F2
        If [CX.TX50F2]="Y" And plancode<>"C.TXHomeEqConvert" Then
            FailMsg &= "- " & "TX Conversion 50(f)(2) loans require plan code (C.TXHomeEqConvert)." & vbCRLF & "You must update the plancode on RegZ-CD screen in order to proceed." & vbCRLF
        End If
        'Require C.TXHomeEquity plancode on TX Conversion 50F2
        If [CX.TXHOMEEQUITY]="Y" And plancode<>"C.TXHomeEquity" Then
            FailMsg &= "- " & "TX Home Equity 50(a)(6) loans require plan code (C.TXHomeEquity)." & vbCRLF & "You must update the plancode on RegZ-CD screen in order to proceed." & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs - SC QC Status must be QC Passed
    If state = "SC" Then
        If [CX.QC.STATUS] <> "QC Passed" Then
            FailMsg &= "- " & "QC Status must show QC Passed before milestone may be completed." & vbCRLF
        End If
    End If
End If

If noChan Or isRetail Then
    'Old rule: Loan Participants RTL CMS FHA Streams (PR62117)
    If IsEmpty([Log.MS.Date.Ready for Docs]) And Not IsEmpty([CX.FRAUDAUDITRECEIVEDDATE]) And isFHA And [MORNET.X67].Contains("Stream") And [CX.CMSPAIDOFFYESNO] = "Y" Then
        If [CX.LDPGSA.MISSEDCHECKBOXES]<>"" Then
            FailMsg &= "- " & "The following unchecked Loan Participants must be addressed. Required names must be entered and then Fraud Report must be run in order to check the boxes:" & VbCrlf & VbCrlf & [CX.LDPGSA.MISSEDCHECKBOXES] & vbCRLF
        Else
            'Do Nothing
        End If
        
        'Old rule: Vylla Title/Escrow Requirement (TR030320)
        If IsEmpty([Log.MS.Date.Final Conds In]) And [19].Contains("Refinance") And [CX.BRANCHCHANNEL] <> "Retail Branch"  Then
            'Require Vylla Title when licensed unless override completed.Require Vylla Escrow on CA files. 3/3/2020 TRodriguez
            'If state="CA" And Not [610].Contains("Vylla Escrow") And [CX.TITLECOOVERRIDEFLAG] <> "Y" Then
            'FailMsg &= "- " & "Vylla Escrow is required on CA loans. Go to the Loan Processing Summary screen to update the Escrow Contact information." & vbCRLF
            'End If
            If [@3142]<=#5/13/2020# And state<> "WA" And [CX.CTSLICENSED]= "YES"  And [CX.TITLECOOVERRIDEFLAG]<> "Y" And Not [411].StartsWith("Vylla") Then
                FailMsg &= "- " & "Vylla Title is required. Go to the Loan Processing Summary screen to update the Title Contact information or have your manager override the requirement." & vbCRLF
            End If
            If [@3142]>#5/13/2020# And [CX.CTSLICENSED]= "YES"  And [CX.TITLECOOVERRIDEFLAG]<> "Y" And Not [411].StartsWith("Vylla") Then
                FailMsg &= "- " & "Vylla Title is required. Go to the Loan Processing Summary screen to update the Title Contact information or have your manager override the requirement." & vbCRLF
            End If
        End If
    End If
    'Old rule: St: TX - Home Equity at Docs Out (BP082514)
    If IsEmpty([Log.MS.Date.Docs Out]) And (state = "TX") And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") And (isConv) And (isNoCashout Or isCashout) And (isPrimary) Then
        If [@748] < [@CUST99FV] Then
            FailMsg &= "- " & "Loan Program is TX - Home Equity.  The Closing Date must be at least 12 days AFTER the Borrower has received the 'TX - Notice Concerning Extensions of Credit' document.  Please review Disclosure Tracking for the Borrower Received Date." & vbCRLF
        End If
    End If
    
    'Old rule: St: TX - Home Equity Max Loan Amount (JM100214)
    If IsEmpty([Log.MS.Date.Disclose Ready]) And state = "TX" And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") And isConv And Not Left([1401],1)="N" And [19].Contains("Refi") And isPrimary And [#1109] > 647200 Then
        FailMsg &= "- " & "Max Loan Amount for a Texas Home Equity loan is $647,200.00.  Please reduce the total loan amount to continue." & vbCRLF
    End If
    
    'Old rule: St: TX - Home Equity NoCashOut LTV/CLTV Check (JM100214)
    If IsEmpty([Log.MS.Date.Disclose Ready]) And (state = "TX") And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") And (isConv) And (isNoCashout) And (isFixed Or isAdj) And ([#353] > 80 Or [#976] > 80) Then
        FailMsg &= "- " & "Max LTV / LTV for a No Cash Out TX Home Equity loan is 80%.  Please correct to Finish the current Milestone." & vbCRLF
    End If
    
    'Old rule: St: TX - Home Equity Occupancy Check (BP082614)
    If IsEmpty([Log.MS.Date.Disclose Ready]) And (state = "TX") And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") And (isConv) And (isNoCashout Or isCashout) And ((Not isPrimary)) Then
        If (Not isPrimary) Then
            FailMsg &= "- " & "Occupancy for Texas Home Equity Loan Program MUST be Primary Only. Please correct Occupancy Type to continue." & vbCRLF
        End If
    End If
    
    'Old rule: St: TX - Home Equity CashOut ARM LTV/CLTV Check (JM100214)
    If IsEmpty([Log.MS.Date.Disclose Ready]) And (state = "TX") And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") And (isConv) And (isCashout) And (isAdj) And ([#353] > 75 Or [#976] > 75) Then
        FailMsg &= "- " & "Max LTV / LTV for an Adjustable Rate (ARM) - Cash Out TX Home Equity loan is 75%.  Please correct to Finish the current Milestone." & vbCRLF
    End If
    
    'Old rule: St: TX - Home Equity CashOut Fixed LTV/CLTV Check (JM100214)
    If IsEmpty([Log.MS.Date.Disclose Ready]) And (state = "TX") And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") And (isConv) And (isCashout) And (isFixed) And ([#353] > 80 Or [#976] > 80) Then
        FailMsg &= "- " & "Max LTV / LTV for a Cash Out - Fixed -  TX Home Equity loan is 80%.  Please correct to Finish the current Milestone." & vbCRLF
    End If
    
    'Old rule: St: TX - Home Equity  (BP090414)
    If IsEmpty([Log.MS.Date.Ready for Docs]) And (state = "TX") And ([1401].Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") And (isConv) And (isNoCashout Or isCashout) And (isPrimary) Then
        If [#1821] <> [#356] Then
            FailMsg &= "- " & "Loan Program is TX - Home Equity.  The Estimated Property Value must be the Same as the returned Appraised Value.  Please review both amounts and correct to move forward." & vbCRLF
        End If
    End If
    
    'Old rule: NY CEMA - Collateral Received Date Req Ready for Docs (JM020417)
    If state = "NY" And (isNoCashout Or isCashout) And [CX.NY.CEMA] = "Yes" Then
        If IsEmpty([CX.COLLATERALRECEIVEDDATE]) Then
            FailMsg &= "- " & "CEMA loans require the original loan Collateral to be released from the original Lender. Contact the original Lender to request the Collateral and update the NY CEMA screen." & vbCRLF
        End If
    End If
    
    'Old rule: NY CEMA - Collateral Received Date Requirement (JM020417)
    If state = "NY" And [CX.NY.CEMA] = "Yes" Then
        If IsEmpty([CX.COLLATERALRECEIVEDDATE]) Then
            FailMsg &= "- " & "This is a NY CEMA loan. Collateral must be received prior to printing final loan documents." & vbCRLF
        End If
    End If
    
    'Old rule: NY CEMA - Compliance Cert Req (JM030617)
    If state = "NY" And (isNoCashout Or isCashout) And [CX.NY.CEMA] = "Yes" And [CX.CEMASNAPATCOMPCERT] = "No" Then
        FailMsg &= "- " & "This is a CEMA loan, but the Loan Estimate Compliance Certificate was ordered for a Non-CEMA loan. You must re-order Smart LE to upload the appropriate certificate." & vbCRLF
    End If
    
    'Old rule: NY CEMA - Compliance Cert Req 2 (JM030617)
    If state = "NY" And (isNoCashout Or isCashout) And [CX.NY.CEMA] = "No" And [CX.CEMASNAPATCOMPCERT] = "Yes" Then
        FailMsg &= "- " & "This is a Non-CEMA loan, but the Loan Estimate Certificate was ordered for a CEMA loan. You must re-order Smart LE to upload the appropriate certificate." & vbCRLF
    End If
    
    'Old rule: NY CEMA - Manager's Approval Requirement (JM030117)
    If [CX.NY.CEMA] = "Yes" And [#CX.NETBENEFITTOBORROWERCEMA] < 0 And [CX.CONTINUEWITHCEMA.BY] = "" Then
        FailMsg &= "- " & "This is a NY CEMA loan where there is not a benefit to the borrower. To continue, you must obtain a Manager's approval in the Management Approval section." & vbCRLF
    End If
    
    'Old rule: Chase Investor cannot exceed the HPML threshold (JM052118)
    If [1401].StartsWith("J") And ([1401].Contains("51") Or [1401].Contains("56") Or [#1177] > 0) And Not IsEmpty([761]) And [CX.HPMLFLAG] = "does" And (IsEmpty([Log.MS.Date.Disclose Ready]) Or [@Log.MS.Date.Disclose Ready]>=#5/21/2018#) Then
        FailMsg &= "- " & "Loans where Chase is the Investor cannot exceed the HPML threshold. Please review the HPML Details form and reduce the APR before finishing the milestone." & vbCRLF
    End If
    
    'Old rule: Ready for Docs - System Stops
    'Payoff Demand expiration [CX.DOC.EXP.PAYOFF]
    'updated 6/20/24 EAbbinante - applied to FirstLien only (MLD-8289)
    If [420] = "FirstLien" And Not IsEmpty([CX.DOC.EXP.PAYOFF]) And Today > [@CX.DOC.EXP.PAYOFF] Then
        FailMsg &= "- " & "Payoff Demand Expired Date (CX.DOC.EXP.PAYOFF) is expired." & vbCRLF
    End If
    'Soft Pull expiration [CX.DOC.EXP.CREDITSOFT]
    If Not IsEmpty([CX.DOC.EXP.CREDITSOFT]) And Today > [@CX.DOC.EXP.CREDITSOFT] Then
        FailMsg &= "- " & "Soft Pull Expiration (CX.DOC.EXP.CREDITSOFT) is expired." & vbCRLF
    End If
    'VOM Expiration [CX.DOC.EXP.MTGRATING]
    If Not IsEmpty([CX.DOC.EXP.MTGRATING]) And Today > [@CX.DOC.EXP.MTGRATING] Then
        FailMsg &= "- " & "VOM Expiration (CX.DOC.EXP.MTGRATING) is expired." & vbCRLF
    End If
    
    'Old rule: Unapproved cure amount restrictions
    If IsEmpty([Log.MS.Date.Ready for Docs]) Then
        If [#CX.CRA.UNAPPROVEDAMT] > 10.00 Then
            FailMsg &= "- " & "Cure amount in the Fee Variance must be approved in the Concession Request and Approval Form, or Re-Disclose COC for the increased costs to reset the baselines. If Cure is still present after COC, review with Manager." & vbCRLF
        End If
    End If
    
    'Old rule: Credit Authorization Consent completion required (JM042419)
    If IsEmpty([Log.MS.Date.Ready for Docs]) And [CX.CR.AUTH.3]<>"Y" Then
        FailMsg &= "- " & "Credit Authorization Consent completion required for all individual borrowers. Please obtain consent to pull credit for each individual borrower and complete consent checkboxes in Credit Authorization screen." & vbCRLF
    End If
    
    'Old rule: Wet State Rules RTL (JM073019)
    If IsEmpty([Log.MS.Date.Ready for Docs]) And [CX.WETFUND] = "Y" And isPurch Then
        If isempty([CX.QC.COMPLETED]) Then
            FailMsg &= "- " & "Quality Control must be completed prior to finishing milestone.  See QC Request and Results form to see current status." & vbCRLF
        End If
    End If
    
    'Old rule: ALTA Loan Amount Check (MLD-10436)
    If [@Log.MS.Date.Ready for Docs] = DateTime.MinValue And [#CX.ALTA.LOANAMOUNT] < [#2] And Not ([420] = "SecondLien" And [#2] <= 149999) Then
        FailMsg &= "- " & "ALTA Loan Amount is less than the total loan amount. Please provide an updated ALTA to proceed." & vbCRLF
    End If        
    
End If

If noChan Or isWhole Then
    'Old rule: Flood Insurance Escrow Required Wholesale (MM090116))
    If ([541].StartsWith("A") Or [541].StartsWith("V")) And [NEWHUD.X338] <> "Y"And [NEWHUD.X342] <> "Y" And [CX.FLOODIMPOUNDWAIVED] <> "Y" Then
        FailMsg &= "- " & "Flood Insurance in Zones A or V. This loan requires escrow/impound for Flood Insurance." & vbCRLF
    End If
    
    'Old rule: St: SC - WLS Licensing  (BP052714)
    If Not IsEmpty([@Log.MS.Date.Ready for Docs]) Then
        If (state ="SC" Or state = "UT") And ([CX.PRODCENTER] = "Jacksonville, FL") Then
            FailMsg &= "- " & "Subject Property is in South Carolina and Docs cannot be drawn in the Jacksonville Operation Center.  Please update the Production Center before proceeding." & vbCRLF
        End If
    End If
    
    'Old rule: St: LA Broker AUS Fee Maximum Amt Validation (JM062415)
    If state="LA" Then
        If [#349]>25 Then
            FailMsg &= "- " & "Broker AUS Fee maximum amount is $25.00. Please correct entry on Itemization line 815 and try again." & vbCRLF
        End If
    End If
    
    'Old rule: LO Compensation Validation (JM101716)
    If ([LCP.X1]="Lender Paid" And [NEWHUD.X1718]="N") Or ([LCP.X1]="Borrower Paid" And [NEWHUD.X1718]="Y") Then
        FailMsg &= "- " & "Broker Compensation is not properly entered in the 2015 Itemization. Loan Set up must correct and disclose." & vbCRLF
    End If
    
    'Old rule: NY CEMA WSL - Collateral Received Date Req RFD (JM080317)
    If state = "NY" And (isNoCashout Or isCashout) And [CX.NY.CEMA] = "Yes" And [@MS.START] >= #9/21/2017# Then
        If IsEmpty([CX.COLLATERALRECEIVEDDATE]) Then
            FailMsg &= "- " & "CEMA loans require the original loan Collateral to be released from the original Lender. Contact the original Lender to request the Collateral and update the NY CEMA screen." & vbCRLF
        End If
    End If
    
    'Old rule: NY CEMA WSL - Compliance Cert Req (JM080317)
    If state = "NY" And (isNoCashout Or isCashout) And [CX.NY.CEMA] = "Yes" And [CX.CEMASNAPATCOMPCERT] = "No" And [@MS.START] >= #9/21/2017# Then
        FailMsg &= "- " & "This is a CEMA loan, but the Loan Estimate Compliance Certificate was ordered for a Non-CEMA loan. You must re-order Smart LE to upload the appropriate certificate." & vbCRLF
    End If
    
    'Old rule: NY CEMA WSL - Compliance Cert Req 2 (JM080317)
    If state = "NY" And (isNoCashout Or isCashout) And [CX.NY.CEMA] = "No" And [CX.CEMASNAPATCOMPCERT] = "Yes" And [@MS.START] >= #9/21/2017# Then
        FailMsg &= "- " & "This is a Non-CEMA loan, but the Loan Estimate Certificate was ordered for a CEMA loan. You must re-order Smart LE to upload the appropriate certificate." & vbCRLF
    End If
    
    'Old rule: Anti-Steering Validation Req (JM050118)
    If Not IsEmpty([761]) And [CX.ANTISTEERSTATUS] = "FAIL" And IsEmpty([Log.MS.Date.Ready for Docs]) Then
        FailMsg &= "- " & "Anti-Steering Disclosure status must PASS. Please address any fail message(s) within the Anti-Steering Disclosure form prior to finishing this milestone" & vbCRLF
    End If
    
    'Old rule: CFL Validation (JM050618)
    If state = "CA" And [CX.CFLVALIDATION] = "FAIL" And [ORGID]<>"70000" And (IsEmpty([CX.DATE.SUBMISSION.ACCEPT]) Or [@CX.DATE.SUBMISSION.ACCEPT]>=#5/17/2018#) Then
        FailMsg &= "- " & "Please go to the Submission Acceptance screen and correct the following CA Licensing Data errors:" & vbCRLF & [CX.CFLFAILMSGS] & vbCRLF
    End If
    
    'Old rule: St: MD Broker Compensation Finders Fee (JM080918)
    If state="MD" And [19].Contains("Refinance") And IsEmpty([Log.MS.Date.Funding Review]) And [364] <> "1810567586" Then
        If [#CX.PRIORLOAN.TOTBRCOMP] > ([#TOTPCC]+[#TOTPOC])*0.08 Then
            FailMsg &= "- " & "Total broker comp amount plus the original broker comp amount is greater than 8% of all the fees charged on this MD loan. In order to pass, you must either lower the Borrower Paid Comp or switch from Lender Paid Comp to Borrower Paid. To review the calc, please navigate to the Account Management or Submission to Underwriting form." & vbCRLF
        End If
    End If
    
    'MLD-10235
    If state="SC" And Not IsEmpty([CX.SC.VALIDATION]) And IsEmpty([CX.SC.VALIDATION.OVERRIDE]) And [1811] <> "Investor" Then
        count = count + 1
        FailMsg &= count & ". There is an outstanding validation error on the SC Attorney Preference Requirements form.  Go to that form to resolve in order to proceed." & vbCRLF & " " & vbCRLF
    End If
End If

If noChan Or isRetail Or isBrok Then
    'Old rule: Flood Insurance Escrow Required (PR12312015)
    If ([541].StartsWith("A") Or [541].StartsWith("V")) And [NEWHUD.X338] <> "Y" And [NEWHUD.X342] <> "Y" And [CX.FLOODIMPOUNDWAIVED] <> "Y" Then
        FailMsg &= "- " & "Flood Insurance in Zones A or V. This loan requires escrow/impound for Flood Insurance." & vbCRLF
    End If
End If

If isWhole Or isCorr Then
    'Old rule: 100 Down Program Validation (JM041520)
    If [1401].Contains("100D") Then
        'MS Validation from Submittal to Funding (acceptable score is blank or >=580)
        If IsEmpty([Log.MS.Date.Ready for Docs]) And ([#VASUMM.X23]>0 And [#VASUMM.X23]<580) Then
            FailMsg &= "- " & "The $100 down program must not be used for FICOs of 579 and below" & vbCRLF
        End If
    End If
End If

If isCorr Then
    'Old rule: 47. Ready for Docs -- Correspondent
    If isempty([Log.MS.Date.Ready for Docs]) Then
        'if [#CX.CREDITS.EXCESS]>500 then
        'FailMsg &= "- " & "Loan has excess credits which are not permitted (up to $500 allowed).  Go to the Closing Credits form to see options for resolving." & vbCRLF
        'end if
    End If
    
    'Old rule: 47. Ready for Docs -- Correspondent
    If isempty([Log.MS.Date.Ready for Docs]) Then
        If [1393] <> "" Then
            FailMsg &= "- " & "Loan Status - field 1393 - must be set to Active Loan in order for this milestone to be completed." & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs -- Correspondent
    If isempty([Log.MS.Date.Ready for Docs]) Then
        If [#CX.UWCOPENPTDCOUNT]<>0 Then
            FailMsg &= "- " & "All Prior to Docs conditions must be Cleared in order to proceed." & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs -- Correspondent
    If isempty([Log.MS.Date.Ready for Docs]) Then
        If IsEmpty([L245]) Then
            FailMsg &= "- " & "The Interest To date -- field L245 -- cannot be blank" & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs -- Correspondent
    If isempty([Log.MS.Date.Ready for Docs]) Then
        If Not isempty([CX.UWCOPENPTA]) Then
            FailMsg &= "- " & "All Prior to Approval conditions must be cleared in order to proceed." & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs -- Correspondent
    If isempty([Log.MS.Date.Ready for Docs]) Then
        'Payment Seasoning Restrictions for Gov't Refinances
        'VA applies to all Refinances and FHA/USDA applies only to Streamline and Cashout Refis
        If isVA And (Not isPurch) And [CX.PROPERTY.FREECLEAR] <> "Y" And ([#CX.REFI.PAYMENTCOUNT] < 6 Or [#CX.REFISEASONEDDAYSCOUNT] < 210) Then
            FailMsg &= "- " & "VA Refinance transactions require at least 6 payments made and at least 210 seasoned days in order to qualify. Please check the Payment Seasoning screen for more information." & vbCRLF
        ElseIf (Not isConv) And ([mornet.x67].contains("Streamline") Or isCashout) And [CX.PROPERTY.FREECLEAR] <> "Y" And ([#CX.REFI.PAYMENTCOUNT] < 6 Or [#CX.REFISEASONEDDAYSCOUNT] < 210) Then
            FailMsg &= "- " & "FHA/USDA Streamline or Cashout Refinance transactions require at least 6 payments made and at least 210 seasoned days in order to qualify.  Please check the Payment Seasoning screen for more information." & vbCRLF
        End If
    End If
    
    'Old rule: 47. Ready for Docs -- Correspondent
    If isempty([Log.MS.Date.Ready for Docs]) Then
        Dim msg As String =""
        If (Not IsEmpty([L770]) And [@L770]<[@3147]) Or (Not IsEmpty([748]) And [@748]<[@3147]) Or (Not IsEmpty([1887]) And [@1887]<[@3147]) Then
            msg = msg & "- Document/Closing/Doc Signing Date must be on or after the Earliest Closing Date, based on the Disclosure Delivery Dates. Refer to the Appraisal Authorization and Delivery Dates found within the Loan Processing Summary/Account Management Forms." & vbCRLF
        End If
        If (Not IsEmpty([L770]) And [@L770]<[@CX.APPR.EARLIESTCLOSING]) Or (Not IsEmpty([748]) And [@748]<[@CX.APPR.EARLIESTCLOSING]) Or (Not IsEmpty([1887]) And [@1887]<[@CX.APPR.EARLIESTCLOSING]) Then
            msg = msg & "- Document/Closing/Doc Signing Date must be on or after the Earliest Closing Date, based on the Appraisal Delivery Dates. Refer to the Appraisal Authorization and Delivery Dates found within the Loan Processing Summary/Account Management Forms." & vbCRLF
        End If
        If msg > "" Then
            FailMsg &= "- " & "The following issues were found:" & vbCRLF & vbCRLF & msg & vbCRLF
        End If
    End If
    
    'Old rule: NMLS Format Validation - Correspondent
    Dim str As String
    str = [3238]
    If Not IsEmpty(str) And (str.Length()<4 Or  Not IsNumeric(str)) Then
        FailMsg &= "- " & "Invalid NMLS number. The correct format must be at least 4 characters and should only contain numbers.  Please enter the correct NMLS number." & vbCRLF
    End If
End If

If FailMsg <> "" Then
    Dim msgHead = "Please correct the following items before finishing this milestone:" & vbCRLF
    Fail(msgHead & FailMsg)
End If
