Dim FailMsg = ""

Dim isRetail = [2626].Contains("Retail")
Dim isCorr = [2626].Contains("Corr")
Dim isBrok = [2626].Contains("Broke")
Dim isWhole = [2626].Contains("Whole")
Dim noChan = [2626] = ""
Dim isFHA = [1172].Contains("FHA")
Dim isVA = [1172].Contains("VA")
Dim isRefi = [19].Contains("Refinance")
Dim isCashout = [19] = "Cash-Out Refinance"
Dim isNoCashout = [19] = "NoCash-Out Refinance"
Dim isStreamline = [MORNET.X67].Contains("Stream")

Dim prog = [1401]
Dim progFirst = Left(prog, 1)

If noChan Or isRetail Or isWhole Or isBrok Then
    If isFHA And isStreamline And [3659] = "Non-Credit Qualifying" And (Not IsEmpty([736]) Or Not IsEmpty([146]) Or Not IsEmpty([149]) Or Not IsEmpty([152])) Then
        
        'Old rule: 30. Submittal -- FHA Streamline Requirements (JB42716)
        FailMsg &= "- " & "This FHA streamline is listed as a Non-Credit Qualifying loan -- field 3659 -- but there is income listed on page 2 of the 1003.  Please remove any income for this Non-Credit Qualifying streamline prior to proceeding." & vbCRLF
    End If
    If IsEmpty([L245]) Then
        
        'Old rule: 30. Submittal -- General All (PR12115)
        FailMsg &= "- " & "The Interest To Date -- field L245 -- cannot be blank" & vbCRLF
    End If
    If [1393] <> "" Then
        
        'Old rule: 30. Submittal -- General All (PR12115)
        FailMsg &= "- " & "Loan Status - field 1393 - must be set to Active Loan in order for this milestone to be completed." & vbCRLF
    End If
    If isFHA And (isNoCashout Or isCashout) And ([MORNET.X40] = "StreamlineWithAppraisal" Or [MORNET.X40] = "StreamlineWithoutAppraisal") Then
        
        'Old rule: GNMA FHA Streamline (JM121316)
        'Old rule: GNMA FHA Streamline Field Requirements (JM121316)
        If Not IsEmpty([3042]) And Not IsEmpty([CX.PREVIOUSLOANOPENDATE]) Then
            If DateDiff("m", [CX.PREVIOUSLOANOPENDATE], [3042]) + 1 < 6 Then
                FailMsg &= "- " & "For FHA Streamline Refinance, there must be at least six (6) months of payments made on the previous loan. Go to FHA Management and Loan Processing Summary screens to verify the Case Assignment Date and the Previous Loan Open Date." & vbCRLF
            End If
        Else
            FailMsg &= "- " & "For FHA Streamline Refinance, the Previous Loan Open Date and Case Assignment Date are required. Go to FHA Management and Loan Processing Summary screen to input the date(s)." & vbCRLF
        End If
    End If
    If isVA And [958] = "IRRRL" And Not IsEmpty([CX.PREVIOUSLOANOPENDATE]) Then
        
        'Old rule: GNMA VA IRRL (JM121316)
        If [@763] > [@748] Then
            If DateDiff("m", [CX.PREVIOUSLOANOPENDATE], [763]) + 1 < 6 Then
                FailMsg &= "- " & "For VA IRRRL, there must be at least six (6) months of payments made on the previous loan. Go to Borrower Summary and Loan Processing Summary screens to verify the Estimated Closing Date and the Previous Loan Open Date." & vbCRLF
            End If
        Else If [@748] >= [@763] Then
            If DateDiff("m", [CX.PREVIOUSLOANOPENDATE], [748]) + 1 < 6 Then
                FailMsg &= "- " & "For VA IRRRL, there must be at least six (6) months of payments made on the previous loan. Go to Borrower Summary and Loan Processing Summary screens to verify the Closing Date and the Previous Loan Open Date." & vbCRLF
            End If
        End If
    End If
    If [CX.FHATOFHA] = "Y" And isFHA And (isNoCashout Or isCashout) Then
        
        'Old rule: Refinance Authorization No MIP Refund Validation SUB (JM020217)
        If [#L145] = 0 And [CX.NOMIPREFUNDREMAINING] <> "Y" Then
            FailMsg &= "- " & "Refinance Authorization Screen must be completed to properly calculate the MIP Refund" & vbCRLF
        End If
    End If
End If

If isRetail Then
    If [CX.APPRAISALREQD] = "Y" Then
        
        'Old rule: 30. Submittal -- Appraisal Payment (PR81618)
        If [#641] > 0 And [CX.APPRAISAL.PAYMENT] = "" Then
            FailMsg &= "- " & "Appraisal Payment Method must be selected in the Loan Processing Summary Screen." & vbCRLF
        End If
        If [#641] > 0 And ([CX.APPRAISAL.PAYMENT] = "Lender Invoiced" Or [CX.APPRAISAL.PAYMENT] = "Partial Payment") And [CX.APPRPAYMENT.MNGMTDECISION] = "" Then
            FailMsg &= "- " & "Invoiced Appraisal Payment Method requires approval from management in the Loan Processing Summary Screen." & vbCRLF
        End If
    End If
    If [CX.PREUW.STATUS] <> "Review Approved" And [CX.PREUW.STATUS] <> "" Then
        
        'Old rule: 30. Submittal -- General Retail (PR10417)
        FailMsg &= "- " & "This loan has been selected for a Pre-Underwriting Review prior to submission to Underwriting.  The loan must be reviewed on the Underwriting Evaluation screen by the Closing Processor or Processing Manager in order to proceed." & vbCRLF
    End If
    If (progFirst = "N" Or progFirst = "J" Or progFirst = "S") And [CX.MUS.ELIGIBILITY] <> "Manual Eligible" Then
        
        'Old rule: 30. Submittal -- General Retail (PR10417)
        FailMsg &= "- " & "Non-Agency, Jumbo, and Second lien loans must have M-AUS eligibility rules run prior to Underwriting. Go to Underwriting M-AUS Non Agency form and run M-AUS eligibility in order to proceed." & vbCRLF
    End If
    If IsEmpty([300]) And Not IsEmpty([Document.DateReceived.Credit Report]) Then
        
        'Old rule: Credit Reference and Report Non-Credit Qualifying Req (JM102519)
        FailMsg &= "- " & "A Credit Report exists in the eFolder, please select 'Import Liabilities' to populate a Credit Reference Number." & vbCRLF
    End If
    'If Not IsEmpty([300]) And IsEmpty([Document.DateReceived.Credit Report]) Then
        
        'Old rule: Credit Reference and Report Non-Credit Qualifying Req (JM102519)
        'FailMsg &= "- " & "A Credit Reference Number exists, but there is no attachment to Credit Report document. Please attach the Credit Report in the eFolder." & vbCRLF
    'End If
    If isStreamline Then
        
        'Old rule: Import Liabilities Requirement at Submittal (JM082819)
        If Not IsEmpty([Document.DateReceived.Credit Report]) And IsEmpty([300]) Then
            FailMsg &= "- " & "Please select Import Liabilities to populate a Credit Reference Number" & vbCRLF
        End If
        If IsEmpty([Document.DateReceived.Credit Report]) And Not IsEmpty([300]) Then
            FailMsg &= "- " & "A Credit Reference Number exists, but there is no attachment to Credit Report document. Please attach the Credit Report in the eFolder." & vbCRLF
        End If
    End If
    If [#CX.PROMOAMOUNT] > 0 And [CX.PROMOTOLENDERCREDIT] <> "Y" And [CX.PROMOCODE] <> "Waterfall5" Then
        
        'Old rule: Marketing Promo Amt to Lender Credit (JM110921)
        FailMsg &= "- " & "Promotional amount must be applied to the loan via a Lender Credit." & vbCRLF
    End If
    If [CX.PROCESSING.TEAM].Contains("Conventional") And [CX.PROCESSING.CENTER] = "" Then
        
        'Old rule: Require Processing Center Field (TR040721)
        FailMsg &= "- " & "Processing Center is not selected. Go to the Borrower Summary - Origination. screen to select the Processing Center in order to proceed." & vbCRLF
    End If
    If [14] = "SC" And IsEmpty([Document.DateReceived.CMS - SC Require Attorney/Insurance Preference Form (Signed)]) Then
        
        'Old rule: SC Attorney Pref Written Matches Verbal
        FailMsg &= "- " & "CMS - SC Require Attorney/Insurance Preference Form (Signed) document is required to be attached in the eFolder" & vbCRLF
    End If
    If [14] = "TX" And (prog.Contains("TX") Or [CX.TXHOMEEQUITY] = "Y" Or [CX.TX50F2] = "Y") And [1172] = "Conventional" And ([19] = "NoCash-Out Refinance" Or [19] = "Cash-Out Refinance") And [1811] = "PrimaryResidence" Then
        
        'Old rule: St: TX - Home Equity at Submittal (BP082514)
        If [@763] < [@CUST99FV] Then
            FailMsg &= "- " & "Loan Program is TX - Home Equity.  The Estimated Closing Date must be at least 12 days AFTER the Borrower has received the 'TX - Notice Concerning Extensions of Credit' document.  Please review Disclosure Tracking for the Borrower Received Date." & vbCRLF
        End If
    End If
    If Not isStreamline And IsEmpty([228]) Then
        
        'Old rule: Submittal - First Mortgage P&I
        FailMsg &= "- " & "First Mortgage P&I Required" & vbCRLF
    End If
    If [14] = "SC" And Not IsEmpty([CX.SC.VALIDATION]) And IsEmpty([CX.SC.VALIDATION.OVERRIDE]) And [1811] <> "Investor" Then
        
        'MLD-10235
        FailMsg &= "- " & "There is an outstanding validation error on the SC Attorney Preference Requirements form.  Go to that form to resolve in order to proceed." & vbCRLF
    End If
End If

If isWhole Then
    If ([@3152] > [@3143]) And [CX.BGFEDATEDISCLOSED] <> "Y" Then
        
        'Old rule: 30. Submittal -- Wholesale General (PR82714)
        FailMsg &= "- " & "Initial Disclosure Date is more than 3 business days from the Submission Acceptance Date/ TIL/LE Application Date. Please review the Disclosure Tracking to ensure compliance." & vbCRLF
    End If
    If Not IsEmpty([Document.DateReceived.Broker Conditions]) Then
        
        'Old rule: 30. Submittal -- Wholesale General (PR82714)
        FailMsg &= "- " & "There are still some attachments in the Broker Conditions eFolder document that must be reviewed and placed into appropriate document folders or into the Unassigned documents.  Please clear all attachments from the Broker Conditions eFolder document in order to proceed." & vbCRLF
    End If
    
    'Credit data must be available for FACT Act disclosures
    Dim msg1 As String = ""
    
    If IsEmpty([VASUMM.X23]) And Not isStreamline Then
        msg1 = msg1 & "- Credit Score for Decision Making must be entered." & vbCRLF
    End If
    If IsEmpty([300]) And Not isStreamline Then
        msg1 = msg1 & "- Credit Reference # must be entered." & vbCRLF
    End If
    If [2626] = "Banked - Wholesale" And (IsEmpty([624]) Or IsEmpty([626]) Or IsEmpty([627]) Or IsEmpty([1245]) Or IsEmpty([628]) Or IsEmpty([629])) Then
        msg1 = msg1 & "- Please re-issue Credit Report to populate Consumer Reporting Agency's complete contact details." & vbCRLF
    End If
    
    If msg1 > "" Then
        FailMsg &= "Credit Report Data Validation:" & vbCRLF & msg1
    End If
    
    'MAVENT results -- For QM Loans, no Mavent FAILS, otherwise allow ATR/QM Fail for Non-QM for Jumbo and Non-Prime  *Added 12/19/2017 JGillis
    Dim msg2 As String = ""
    
    If progFirst = "N" Or (progFirst = "J" And [#1177] > 0) Then
        If [COMPLIANCEREVIEW.X4] = "FAIL" Or [COMPLIANCEREVIEW.X5] = "FAIL" Or [COMPLIANCEREVIEW.X6] = "FAIL" Or [COMPLIANCEREVIEW.X7] = "FAIL" Or [COMPLIANCEREVIEW.X8] = "FAIL" Or [COMPLIANCEREVIEW.X9] = "FAIL" Or [COMPLIANCEREVIEW.X10] = "FAIL" Or [COMPLIANCEREVIEW.X11] = "FAIL" Or [COMPLIANCEREVIEW.X12] = "FAIL" Or [COMPLIANCEREVIEW.X13] = "FAIL" Or [COMPLIANCEREVIEW.X16] = "FAIL" Or [COMPLIANCEREVIEW.X17] = "FAIL" Then
            msg2 = msg2 & "- One or more Mavent Compliance Report results failed.  For Non-QM Loan, ATR/QM FAIL result is allowed." & vbCRLF
        End If
    Else
        If [COMPLIANCEREVIEW.X1] = "FAIL" Then
            If isVA And Not isStreamline Then
                
                'allow ATR/QM Fail for VA Non-Streamlines
                If [COMPLIANCEREVIEW.X2] = "FAIL" Or [COMPLIANCEREVIEW.X4] = "FAIL" Or [COMPLIANCEREVIEW.X5] = "FAIL" Or [COMPLIANCEREVIEW.X6] = "FAIL" Or [COMPLIANCEREVIEW.X7] = "FAIL" Or [COMPLIANCEREVIEW.X8] = "FAIL" Or [COMPLIANCEREVIEW.X9] = "FAIL" Or [COMPLIANCEREVIEW.X10] = "FAIL" Or [COMPLIANCEREVIEW.X11] = "FAIL" Or [COMPLIANCEREVIEW.X12] = "FAIL" Or [COMPLIANCEREVIEW.X13] = "FAIL" Or [COMPLIANCEREVIEW.X14] = "FAIL" Or [COMPLIANCEREVIEW.X16] = "FAIL" Then
                    msg2 = msg2 & "- One or more Mavent Compliance Report results failed." & vbCRLF
                End If
            Else
                
                'No FAILS allowed for all other loan types
                msg2 = msg2 & "- One or more Mavent Compliance Report results failed." & vbCRLF
            End If
        End If
    End If
    If IsEmpty([COMPLIANCEREVIEW.X3]) Then
        
        'MAVENT needs to be run
        msg2 = msg2 & "- Please run a MAVENT Compliance Report." & vbCRLF
    End If
    
    If msg2 > "" Then
        FailMsg &= "Mavent Compliance Validation:" & vbCRLF & msg2
    End If
    If [CX.BROKERDISCLOSURESVALID] <> "Y" And [CX.BROKERDISCPATH] = "broker disclosed" Then
        
        'Valid Broker Disclosure check on Lender Disclosed
        FailMsg &= "- " & "Validated all broker disclosures are dated on or after 1003 Signature Date on Submission to Underwriting screen." & vbCRLF
    End If
    If [TPO.X27] = "2" Or [TPO.X27] = "Restricted" Then
        
        'Stop any Broker/Seller Rating of Restricted
        FailMsg &= "- " & "This Broker/Seller has been restricted from proceeding with any loans.  Loan cannot proceed with a Restricted Rating.  Contact Client Administration with any questions." & vbCRLF
    End If
    If IsEmpty([Document.DateReceived.Fraud/Audit Services]) And IsEmpty([Document.DateReceived.Fraud]) Then
        
        'Fraud report required in eFolder using either Fraud or Fraud/Audit Services document name  JGillis 3/11/18
        FailMsg &= "- " & "Fraud report has not been placed in eFolder and is required in order to proceed.  Please run TQL Fraud report and add to eFolder under the Fraud document label to proceed." & vbCRLF
    End If
    If [CX.BGFEDATEDISCLOSED] = "Y" And [CX.BROKERBORRAUTHCERTBY] = "" Then
        
        'Old rule: Broker Borrower Authorization Task - Broker Disclosed (JM080117)
        FailMsg &= "- " & "Completion of Broker Borrower Authorization certification task in the Submission Acceptance screen required." & vbCRLF
    End If
    If [CX.BGFEDATEDISCLOSED] <> "Y" And [CX.BROKERBORRAUTHCERTBY] = "" Then
        
        'Old rule: Broker Borrower Authorization Task - CMS Disclosed (JM080117)
        FailMsg &= "- " & "Completion of Broker Borrower Authorization certification task in the Submission to Underwriting screen required." & vbCRLF
    End If
End If

If isCorr Then
    If [2293] = "Not Waived" Then
        
        'Old rule: 30. Submittal -- Corr Mth Count Rqd When Mthly Amt is Present
        Dim msg3 As String = ""
        
        If [#230] <> 0 And [#1387] = 0 Then
            msg3 = msg3 & "- Line 1002 - Homeowner's Insurance" & vbCRLF
        End If
        If [#231] <> 0 And [#1386] = 0 Then
            msg3 = msg3 & "- Line 1004 - Property Taxes" & vbCRLF
        End If
        If [#L268] <> 0 And [#L267] = 0 Then
            msg3 = msg3 & "- Line 1005 - City Property Tax" & vbCRLF
        End If
        If [#235] <> 0 And [#1388] = 0 Then
            msg3 = msg3 & "- Line 1006 - Flood Ins. Reserve" & vbCRLF
        End If
        If [#1630] <> 0 And [#1629] = 0 Then
            msg3 = msg3 & "- Line 1007 - " & [1628] & vbCRLF
        End If
        If [#253] <> 0 And [#340] = 0 Then
            msg3 = msg3 & "- Line 1008 - " & [660] & vbCRLF
        End If
        If [#254] <> 0 And [#341] = 0 Then
            msg3 = msg3 & "- Line 1009 - " & [661] & vbCRLF
        End If
        If [#L267] <> 0 And [#L268] = 0 Then
            msg3 = msg3 & "- Line 1005 - City Property Tax" & vbCRLF
        End If
        
        If msg3 > "" Then
            FailMsg &= "Month Count required for the following monthly itemization amounts:" & vbCRLF & msg3
        End If
    End If
    If isFHA And isStreamline And [3659] = "Non-Credit Qualifying" And (Not IsEmpty([736]) Or Not IsEmpty([146]) Or Not IsEmpty([149]) Or Not IsEmpty([152])) Then
        
        'Old rule: 30. Submittal -- Correspondent FHA Streamline Rqt (CT1114)
        FailMsg &= "- " & "This FHA streamline is listed as a Non-Credit Qualifying loan -- field 3659 -- but there is income listed on page 2 of the 1003.  Please remove any income for this Non-Credit Qualifying streamline prior to proceeding." & vbCRLF
    End If
    If [TPO.X27] = "2" Or [TPO.X27] = "Restricted" Then
        
        'Old rule: 30. Submittal -- Correspondent General (TR110718)
        FailMsg &= "- " & "This Broker/Seller has been restricted from proceeding with any loans.  Loan cannot proceed with a Restricted Rating.  Contact Client Administration with any questions." & vbCRLF
    End If
    If isVA And [MORNET.X67] = "FullDocumentation" And isRefi Then
        
        'Old rule: Submittal - VA Full Doc Refinance (Correspondent)
        Dim msg4 As String = ""
        
        If [#NTB.X2] = 0 Then
            msg4 = msg4 & "- Existing Loan Information Loan Amount (NTB.X2)" & vbCRLF
        End If
        If [#NTB.X20] = 0 Then
            msg4 = msg4 & "- Existing Loan Information Payment Amount (NTB.X20)" & vbCRLF
        End If
        If [#NTB.X22] = 0 Then
            msg4 = msg4 & "- Existing Loan Information Payment with Mortgage Insurance Amount (NTB.X22)" & vbCRLF
        End If
        If [#NTB.X3] = 0 Then
            msg4 = msg4 & "- Existing Loan Information Payment Loan Term (NTB.X3)" & vbCRLF
        End If
        If [#NTB.X4] = 0 Then
            msg4 = msg4 & "- Existing Loan Information Months Remaining (NTB.X4)" & vbCRLF
        End If
        If [#NTB.X7] = 0 Then
            msg4 = msg4 & "- Existing Loan Information Interest Rate (NTB.X7)" & vbCRLF
        End If
        If [NTB.X45] <> "Y" And [NTB.X39] <> "Y" And [NTB.X37] <> "Y" And [NTB.X38] <> "Y" And [CX.NTB.BENEFITTOBORR.CUST1] <> "Y" And [CX.NTB.BENEFITTOBORR.CUST2] <> "Y" And [CX.NTB.BENEFITTOBORR.CUST3] <> "Y" And [NTB.X40] <> "Y" Then
            msg4 = msg4 & "- At least one NTB benefit is required." & vbCRLF
        End If
        If IsEmpty([CX.NTB.DATE]) Then
            msg4 = msg4 & "- Initial NTB Disclosure Date required" & vbCRLF
        End If
        If Not IsEmpty([CX.NTB.DATE]) And [@CX.NTB.DATE] > [@3143] Then
            msg4 = msg4 & "- Initial NTB Disclosure Date cannot be greater than the LE Disclosure Due Date" & vbCRLF
        End If
        
        If msg4 > "" Then
            FailMsg &= "Please correct the following validation errors found in Net Tangible Benefit form:" & vbCRLF & msg4
        End If
    End If
    If [4008#1] = "Individual" Then

        'Old rule: 30. Submittal -- Corr HMDA 2018 DI and GMI Requirements
        'Grouped by person: ethnicity, race, and sex (required + Face-to-Face specificity)
        'Borrower 1
        If [4210#1] <> "Y" And [4211#1] <> "Y" And [4205#1] <> "Y" Then
            FailMsg &= "- " & "Borrower Ethnicity for " & [4000#1] & " " & [4002#1] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#1] = "FaceToFace" And [4205#1] = "Y" Then
            FailMsg &= "- " & "Borrower Ethnicity for " & [4000#1] & " " & [4002#1] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [1524#1] <> "Y" And [1525#1] <> "Y" And [1526#1] <> "Y" And [1527#1] <> "Y" And [1528#1] <> "Y" And [4252#1] <> "Y" Then
            FailMsg &= "- " & "Borrower Race for " & [4000#1] & " " & [4002#1] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#1] = "FaceToFace" And [4252#1] = "Y" Then
            FailMsg &= "- " & "Borrower Race for " & [4000#1] & " " & [4002#1] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [4193#1] <> "Y" And [4194#1] <> "Y" And [4195#1] <> "Y" Then
            FailMsg &= "- " & "Borrower Sex for " & [4000#1] & " " & [4002#1] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#1] = "FaceToFace" And [4195#1] = "Y" Then
            FailMsg &= "- " & "Borrower Sex for " & [4000#1] & " " & [4002#1] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
    End If
    If Not IsEmpty([4000#2]) And [4008#2] = "Individual" Then

        'Old rule: 30. Submittal -- Corr HMDA 2018 DI and GMI Requirements
        'Borrower 2
        If [4210#2] <> "Y" And [4211#2] <> "Y" And [4205#2] <> "Y" Then
            FailMsg &= "- " & "Borrower Ethnicity for " & [4000#2] & " " & [4002#2] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#2] = "FaceToFace" And [4205#2] = "Y" Then
            FailMsg &= "- " & "Borrower Ethnicity for " & [4000#2] & " " & [4002#2] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [1524#2] <> "Y" And [1525#2] <> "Y" And [1526#2] <> "Y" And [1527#2] <> "Y" And [1528#2] <> "Y" And [4252#2] <> "Y" Then
            FailMsg &= "- " & "Borrower Race for " & [4000#2] & " " & [4002#2] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#2] = "FaceToFace" And [4252#2] = "Y" Then
            FailMsg &= "- " & "Borrower Race for " & [4000#2] & " " & [4002#2] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [4193#2] <> "Y" And [4194#2] <> "Y" And [4195#2] <> "Y" Then
            FailMsg &= "- " & "Borrower Sex for " & [4000#2] & " " & [4002#2] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#2] = "FaceToFace" And [4195#2] = "Y" Then
            FailMsg &= "- " & "Borrower Sex for " & [4000#2] & " " & [4002#2] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
    End If
    If Not IsEmpty([4000#3]) And [4008#3] = "Individual" Then

        'Old rule: 30. Submittal -- Corr HMDA 2018 DI and GMI Requirements
        'Borrower 3
        If [4210#3] <> "Y" And [4211#3] <> "Y" And [4205#3] <> "Y" Then
            FailMsg &= "- " & "Borrower Ethnicity for " & [4000#3] & " " & [4002#3] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#3] = "FaceToFace" And [4205#3] = "Y" Then
            FailMsg &= "- " & "Borrower Ethnicity for " & [4000#3] & " " & [4002#3] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [1524#3] <> "Y" And [1525#3] <> "Y" And [1526#3] <> "Y" And [1527#3] <> "Y" And [1528#3] <> "Y" And [4252#3] <> "Y" Then
            FailMsg &= "- " & "Borrower Race for " & [4000#3] & " " & [4002#3] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#3] = "FaceToFace" And [4252#3] = "Y" Then
            FailMsg &= "- " & "Borrower Race for " & [4000#3] & " " & [4002#3] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [4193#3] <> "Y" And [4194#3] <> "Y" And [4195#3] <> "Y" Then
            FailMsg &= "- " & "Borrower Sex for " & [4000#3] & " " & [4002#3] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#3] = "FaceToFace" And [4195#3] = "Y" Then
            FailMsg &= "- " & "Borrower Sex for " & [4000#3] & " " & [4002#3] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
    End If
    If Not IsEmpty([4000#4]) And [4008#4] = "Individual" Then

        'Old rule: 30. Submittal -- Corr HMDA 2018 DI and GMI Requirements
        'Borrower 4
        If [4210#4] <> "Y" And [4211#4] <> "Y" And [4205#4] <> "Y" Then
            FailMsg &= "- " & "Borrower Ethnicity for " & [4000#4] & " " & [4002#4] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#4] = "FaceToFace" And [4205#4] = "Y" Then
            FailMsg &= "- " & "Borrower Ethnicity for " & [4000#4] & " " & [4002#4] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [1524#4] <> "Y" And [1525#4] <> "Y" And [1526#4] <> "Y" And [1527#4] <> "Y" And [1528#4] <> "Y" And [4252#4] <> "Y" Then
            FailMsg &= "- " & "Borrower Race for " & [4000#4] & " " & [4002#4] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#4] = "FaceToFace" And [4252#4] = "Y" Then
            FailMsg &= "- " & "Borrower Race for " & [4000#4] & " " & [4002#4] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [4193#4] <> "Y" And [4194#4] <> "Y" And [4195#4] <> "Y" Then
            FailMsg &= "- " & "Borrower Sex for " & [4000#4] & " " & [4002#4] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4143#4] = "FaceToFace" And [4195#4] = "Y" Then
            FailMsg &= "- " & "Borrower Sex for " & [4000#4] & " " & [4002#4] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
    End If
    If Not IsEmpty([4004#1]) And [4009#1] = "Individual" Then

        'Old rule: 30. Submittal -- Corr HMDA 2018 DI and GMI Requirements
        'CoBorrower 1
        If [4213#1] <> "Y" And [4214#1] <> "Y" And [4206#1] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Ethnicity for " & [4004#1] & " " & [4006#1] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#1] = "FaceToFace" And [4206#1] = "Y" Then
            FailMsg &= "- " & "CoBorrower Ethnicity for " & [4004#1] & " " & [4006#1] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [1532#1] <> "Y" And [1533#1] <> "Y" And [1534#1] <> "Y" And [1535#1] <> "Y" And [1536#1] <> "Y" And [4253#1] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Race for " & [4004#1] & " " & [4006#1] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#1] = "FaceToFace" And [4253#1] = "Y" Then
            FailMsg &= "- " & "CoBorrower Race for " & [4004#1] & " " & [4006#1] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [4197#1] <> "Y" And [4198#1] <> "Y" And [4199#1] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Sex for " & [4004#1] & " " & [4006#1] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#1] = "FaceToFace" And [4199#1] = "Y" Then
            FailMsg &= "- " & "CoBorrower Sex for " & [4004#1] & " " & [4006#1] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
    End If
    If Not IsEmpty([4004#2]) And [4009#2] = "Individual" Then

        'Old rule: 30. Submittal -- Corr HMDA 2018 DI and GMI Requirements
        'CoBorrower 2
        If [4213#2] <> "Y" And [4214#2] <> "Y" And [4206#2] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Ethnicity for " & [4004#2] & " " & [4006#2] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#2] = "FaceToFace" And [4206#2] = "Y" Then
            FailMsg &= "- " & "CoBorrower Ethnicity for " & [4004#2] & " " & [4006#2] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [1532#2] <> "Y" And [1533#2] <> "Y" And [1534#2] <> "Y" And [1535#2] <> "Y" And [1536#2] <> "Y" And [4253#2] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Race for " & [4004#2] & " " & [4006#2] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#2] = "FaceToFace" And [4253#2] = "Y" Then
            FailMsg &= "- " & "CoBorrower Race for " & [4004#2] & " " & [4006#2] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [4197#2] <> "Y" And [4198#2] <> "Y" And [4199#2] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Sex for " & [4004#2] & " " & [4006#2] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#2] = "FaceToFace" And [4199#2] = "Y" Then
            FailMsg &= "- " & "CoBorrower Sex for " & [4004#2] & " " & [4006#2] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
    End If
    If Not IsEmpty([4004#3]) And [4009#3] = "Individual" Then

        'Old rule: 30. Submittal -- Corr HMDA 2018 DI and GMI Requirements
        'CoBorrower 3
        If [4213#3] <> "Y" And [4214#3] <> "Y" And [4206#3] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Ethnicity for " & [4004#3] & " " & [4006#3] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#3] = "FaceToFace" And [4206#3] = "Y" Then
            FailMsg &= "- " & "CoBorrower Ethnicity for " & [4004#3] & " " & [4006#3] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [1532#3] <> "Y" And [1533#3] <> "Y" And [1534#3] <> "Y" And [1535#3] <> "Y" And [1536#3] <> "Y" And [4253#3] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Race for " & [4004#3] & " " & [4006#3] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#3] = "FaceToFace" And [4253#3] = "Y" Then
            FailMsg &= "- " & "CoBorrower Race for " & [4004#3] & " " & [4006#3] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [4197#3] <> "Y" And [4198#3] <> "Y" And [4199#3] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Sex for " & [4004#3] & " " & [4006#3] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#3] = "FaceToFace" And [4199#3] = "Y" Then
            FailMsg &= "- " & "CoBorrower Sex for " & [4004#3] & " " & [4006#3] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
    End If
    If Not IsEmpty([4004#4]) And [4009#4] = "Individual" Then

        'Old rule: 30. Submittal -- Corr HMDA 2018 DI and GMI Requirements
        'CoBorrower 4
        If [4213#4] <> "Y" And [4214#4] <> "Y" And [4206#4] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Ethnicity for " & [4004#4] & " " & [4006#4] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#4] = "FaceToFace" And [4206#4] = "Y" Then
            FailMsg &= "- " & "CoBorrower Ethnicity for " & [4004#4] & " " & [4006#4] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [1532#4] <> "Y" And [1533#4] <> "Y" And [1534#4] <> "Y" And [1535#4] <> "Y" And [1536#4] <> "Y" And [4253#4] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Race for " & [4004#4] & " " & [4006#4] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#4] = "FaceToFace" And [4253#4] = "Y" Then
            FailMsg &= "- " & "CoBorrower Race for " & [4004#4] & " " & [4006#4] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
        If [4197#4] <> "Y" And [4198#4] <> "Y" And [4199#4] <> "Y" Then
            FailMsg &= "- " & "CoBorrower Sex for " & [4004#4] & " " & [4006#4] & " in Government Monitoring Section on Page 3 of the 1003 must be completed in order to proceed." & vbCRLF
        End If
        If [4131#4] = "FaceToFace" And [4199#4] = "Y" Then
            FailMsg &= "- " & "CoBorrower Sex for " & [4004#4] & " " & [4006#4] & " must be specified if application was taken Face to Face" & vbCRLF
        End If
    End If
End If

If isRetail Or isWhole Then
    If isFHA And IsEmpty([Log.MS.Date.Submittal]) Then
        
        'Old rule: 30. Submittal -- FHA (JB8117)
        If [1765] <> "Y" And [#562] > 0.00 Then
            FailMsg &= "- " & "The financed UFMIP amount cannot be paid by the seller. The UFMIP Paid in Cash box is not checked in the Get MI Window but line 902 on the Itemization shows some or all of the UFMIP as being paid by the seller. This is only allowed if the UFMIP is paid in cash. Please correct this prior to completing the milestone." & vbCRLF
        End If
        If [SYS.X305] = "Other" And [1765] <> "Y" Then
            FailMsg &= "- " & "The UFMIP cannot be set as paid by Other unless the UFMIP is paid in cash. Line 902 of the Itemization currently shows the fee as being paid by Other but the UFMIP amount is financed.  Please correct this prior to completing the milestone." & vbCRLF
        End If
    End If
    If [HMDA.X12] <> "Preapproval was requested" And IsEmpty([Log.MS.Date.Submittal]) And [19] = "Purchase" Then
        If IsEmpty([CX.APPROVAL.CONTINGENCYEXP]) And [CX.NOCONTINGENCY] <> "X" Then
            FailMsg &= "- " & "Purchase Approval Contingency Expiration Date or the Indicator that there are no Purchase Contingencies must be input on the Timeline Tracking - Purchase form in Encompass in order to proceed.  Please complete either item in order to proceed." & vbCRLF
        End If
    End If
End If

If isWhole Or isCorr Then
    If [CX.UWEXCEPTCOLLATERALREQ] <> "Y" Then
        
        'Old rule: Rural Tier Stop - Submittal
        If [#CX.MUS.RURALTIER] = "3" Then
            FailMsg &= "- " & "Tier 3 Rural Properties are not eligible and may not be submitted to Underwriting." & vbCRLF
        End If
    End If
End If

If FailMsg <> "" Then
    Dim msgHead = "Please correct the following items before finishing this milestone:" & vbCRLF
    Fail(msgHead & FailMsg)
End If