Dim FailMsg As String = ""

Dim isFHA = [1172] = "FHA"
Dim isFarm = [1172] = "FarmersHomeAdministration"
Dim isVA = [1172] = "VA"
Dim isConv = [1172] = "Conventional"
Dim isPurch = [19] = "Purchase"
Dim isRefi = [19].Contains("Refi")
Dim isCashout = [19] = "Cash-Out Refinance"
Dim isNoCashout = [19] = "NoCash-Out Refinance"
Dim isCondo = [1553].Contains("Condo")
Dim isPrimaryRes = [1811] = "PrimaryResidence"
Dim isAdj = [608] = "AdjustableRate"
Dim isFixed = [608] = "Fixed"
Dim prog = [1401]
Dim product As String
Dim limit As Decimal
Dim state As String = [14]
Dim conf As String = [3331]
Dim loanAmt As Decimal = [#1109]
Dim closingDt As Date = [@763]

'Old rule: 10. Disclose Ready -- 900 Section Requirements (JB62717)
If [#L251]=0 And [#642]>0 Then
    FailMsg = FailMsg & "- 903. Homeowner's Insurance is missing # of months" & vbCRLF
End If
If [#NEWHUD2.X4397]=0 And [#NEWHUD.X591]<>0 Then
    FailMsg = FailMsg & "- 904. Property Taxes is missing # of months" & vbCRLF
End If
If [#NEWHUD2.X4399]=0 And [#643]<>0 Then
    FailMsg = FailMsg & "- 906. Flood Insurance is missing # of months" & vbCRLF
End If
If [#NEWHUD2.X4401]=0 And [#L260]<>0 Then
    FailMsg = FailMsg & "- 907. " & [L259] & " is missing # of months" & vbCRLF
End If
If [#NEWHUD2.X4403]=0 And [#1667]<>0 Then
    FailMsg = FailMsg & "- 908. " & [1666] & " is missing # of months" & vbCRLF
End If
If [#NEWHUD2.X4405]=0 And [#NEWHUD.X592]<>0 Then
    FailMsg = FailMsg & "- 909. " & [NEWHUD.X583] & " is missing # of months" & vbCRLF
End If
If [#NEWHUD2.X4407]=0 And [#NEWHUD.X593]<>0 Then
    FailMsg = FailMsg & "- 910. " & [NEWHUD.X584] & " is missing # of months" & vbCRLF
End If
If [#NEWHUD2.X4409]=0 And [#NEWHUD.X1588]<>0 Then
    FailMsg = FailMsg & "- 911. " & [NEWHUD.X1586] & " is missing # of months" & vbCRLF
End If
If [#NEWHUD2.X4411]=0 And [#NEWHUD.X1596]<>0 Then
    FailMsg = FailMsg & "- 912. " & [NEWHUD.X1594] & " is missing # of months" & vbCRLF
End If

'Old rule: Month Count Required When Monthly Amt is Present (JM111416)
If [2293] = "Not Waived" Then
    If [#230]<>0 And [#1387]=0 Then
        FailMsg = FailMsg & "- 1002. Homeowner's Insurance is missing # of months" & vbCRLF
    End If
    If [#231]<>0 And [#1386]=0 Then
        FailMsg = FailMsg & "- 1004. Property Taxes is missing # of months" & vbCRLF
    End If
    If [#L268]<>0 And [#L267]=0 Then
        FailMsg = FailMsg & "- 1005. City Property Tax is missing # of months" & vbCRLF
    End If
    If [#235]<>0 And [#1388]=0 Then
        FailMsg = FailMsg & "- 1006. Flood Ins. Reserve is missing # of months" & vbCRLF
    End If
    If [#1630]<>0 And [#1629]=0 Then
        FailMsg = FailMsg & "- 1007. " & [1628] & "is missing # of months" & vbCRLF
    End If
    If [#253]<>0 And [#340]=0 Then
        FailMsg = FailMsg & "- 1008. " & [660] & "is missing # of months" & vbCRLF
    End If
    If [#254]<>0 And [#341]=0 Then
        FailMsg = FailMsg & "- 1009. " & [661] & "is missing # of months" & vbCRLF
    End If
    If [#L267]<>0 And [#L268]=0 Then
        FailMsg = FailMsg & "- 1005. City Property Tax is missing # of months" & vbCRLF
    End If
End If

'Old rule: 10. Disclose Ready -- All Loans (JB92915)
If [11].Contains("TBD") And [HMDA.X12] <> "Preapproval was requested" Then
    FailMsg = FailMsg & "- You cannot disclose a TBD unless Preapproval was requested. Go to Borrower Summary - Origination screen to request a Preapproval in the Subject Property Section." & vbCRLF
End If
If [CX.BSO.TBD] = "Y" Then
    FailMsg = FailMsg & "- This loan is flagged as a Prequal. Only Preapprovals can be disclosed. Go to the Preapproval Info button found on the Borrower Summary - Origination or Quick Application. Flag the loan as Preapproval Requested to proceed with disclosures." & vbCRLF
End If
If [LCP.X1]="Borrower Paid" And [#CX.BOPAIDCOMPTOTAL]=0 And [CX.ZEROBOPAIDCONFIRMATION]<>"Y" Then
    FailMsg = FailMsg & "- Ops Manager must confirm that the $0 Borrower-Paid Compensation is correct and accurate in the Account Management or Submission Acceptance screen." & vbCRLF
End If
If [1825]= "2020" And [NEWHUD.X351] = "Y" And [NEWHUD.X78] = "" Then
    FailMsg = FailMsg & "- Fee Descriptions are required in lines 1007, 1008, or 1009 where monthly costs are present. Please go to the 2015 Itemization to review." & vbCRLF
End If

'Old rule: CMS Paid Off - FiServ Loan Numbers Validation (JM101017)
If isRefi And IsEmpty([Log.MS.Date.Ready for Docs]) Then
    If [ORGID] <> "70000"
        If [CX.CMSPAIDOFFYESNO] = "" Then
            FailMsg = FailMsg & "- Please select either Yes or No on the CMS Paid Off Loan dropdown from the Account Management Summary form to continue." & vbCRLF
        ElseIf [CX.CMSPAIDOFFYESNO] = "Y" Then
            If [CX.CMSPAIDOFFLN] = "" Then
                FailMsg = FailMsg & "- CMS Paid Off Loan Number required" & vbCRLF
            End If
        End If
    End If
    If [ORGID] = "70000"
        If [CX.CMSPAIDOFFYESNO] = "" Then
            FailMsg = FailMsg & "- Please select either Yes or No on the CMS Paid Off Loan dropdown from the Vylla Origination form to continue." & vbCRLF
        ElseIf [CX.CMSPAIDOFFYESNO] = "Y" Then
            If [CX.CMSPAIDOFFLN] = "" Then
                FailMsg = FailMsg & "- CMS Paid Off Loan Number required" & vbCRLF
            End If
        End If
    End If
End If

'Old rule: VA Seller Credits Itemization Req (JM091917)
If isVA And isPurch And [CX.SELLER.CREDIT] = "Y" And [#OTHPCC] = 0 Then
    FailMsg = FailMsg & "- Seller Credits are present and must be itemized as Paid by O in Closing Credits Screen prior to disclosing a VA loan." & vbCRLF
End If

'Old rule: St: IL GFE/LE of Charges to be Paid by Seller  (PR121014)
If state = "IL" And (isVA Or isFHA) And isPurch Then
    If IsEmpty([NEWHUD.X278]) And [CX.SELLER.CREDIT] = "Y" Then
        FailMsg = FailMsg & "- All seller credits must be itemized on the 2015 Itemization." & vbCRLF
    End If
End If

'Old rule: St: IL Election of Escrow Account Validation (JM1715)
If state = "IL" And isPurch And [#353] > 80.000 Then
    If [1550]="N" Or [2293]="Waived" Or [2294]="No Impounds" Or [MORNET.X15]="Y" Then
        FailMsg = FailMsg & "- All Illinois purchase loans with LTV > 80% must be Escrowed. Please correct Escrows in field 1550 or in the Underwriting Summary Field: 2294. " & vbCRLF
    End If
End If

'Old rule: 10. Disclose Ready -- NY CEMA Settlement Fee Payee (NT112818)
If state = "NY" And [CX.NY.CEMA] = "Yes" Then
    If ([NEWHUD.X203].ToLower().Contains("carrington") Or [NEWHUD.X203].ToLower().Contains("vylla") Or IsEmpty([NEWHUD.X203])) Then
        FailMsg = FailMsg & "- For all New York CEMA loans, the Settlement Fee cannot be 0.00 and must be paid to an Attorney." & vbCRLF
    Else
        If ([NEWHUD2.X11] = "0.00" Or IsEmpty([NEWHUD2.X11])) Then
            FailMsg = FailMsg & "- For all New York CEMA loans, the Settlement Fee cannot be 0.00 and must be paid to an Attorney." & vbCRLF
        End If
    End If
End If

'Old rule: St: LA Broker AUS Fee Maximum Amt Validation (JM062415)
If state = "LA" Then
    If [#349]>25 Then
        FailMsg = FailMsg & "- Broker AUS Fee maximum amount is $25.00. Please correct entry on Itemization line 815 and try again." & vbCRLF
    End If
End If

'Old rule: St: MD Broker Compensation Finders Fee (JM080918)
If state = "MD" And isRefi And IsEmpty([Log.MS.Date.Funding Review]) And [364] <> "1810567586" Then
    If [#CX.PRIORLOAN.TOTBRCOMP] > ([#TOTPCC]+[#TOTPOC])*0.08 Then
        FailMsg = FailMsg & "- Total broker comp amount plus the original broker comp amount is greater than 8% of all the fees charged on this MD loan. In order to pass, you must either lower the Borrower Paid Comp or switch from Lender Paid Comp to Borrower Paid. To review the calc, please navigate to the Account Management or Submission to Underwriting form." & vbCRLF
    End If
End If

'Old rule: 10. Disclose Ready -- Aggregate Escrow Setup Req (JM10815)
If [2294] <> "No Impounds" Then
    If ([#231]>0 And [NEWHUD.X337]<>"Y") Or ([#230]>0 And [NEWHUD.X339]<>"Y") Or ([#235]>0 And [NEWHUD.X338]<>"Y") Or ([#L268]>0 And [NEWHUD.X1726]<>"Y") Or ([#1630]>0 And [NEWHUD.X340]<>"Y") Or ([#253]>0 And [NEWHUD.X341]<>"Y") Or ([#254]>0 And [NEWHUD.X342]<>"Y") Or ([#NEWHUD.X1707]>0 And [NEWHUD.X343]<>"Y")  Then
        FailMsg = FailMsg & "- Complete the Aggregate Set up for all amounts being escrowed. Go to the Aggregate Escrow screen to enter due dates and cushion." & vbCRLF
    End If
    'Old rule: 10. Disclose Ready -- Wholesale General (TR022020)
    'Require Proposed Taxes + Hazard Insurance TRodriguez 2/20/2020
    If IsEmpty([230]) Or IsEmpty([1405]) Then
        FailMsg = FailMsg & "- Hazard Insurance and/or RE Taxes in the 1003 cannot be blank" & vbCRLF
    End If
End If

'Old rule: 10. Disclose Ready -- FHA Streamline Requirements (JB42716)
If isFHA And [mornet.x67] = "StreamlineRefinance" Then
    If [3659] = "Non-Credit Qualifying" And (Not IsEmpty([736]) Or Not IsEmpty([146]) Or Not IsEmpty([149]) Or Not IsEmpty([152])) Then
        FailMsg = FailMsg & "- This FHA streamline is listed as a Non-Credit Qualifying loan -- field 3659 -- but there is income listed on page 2 of the 1003.  Please remove any income for this Non-Credit Qualifying streamline prior to proceeding." & vbCRLF
    End If
End If

'Old rule: 10. Disclose Ready -- Wholesale Non Broker Disclosed (KS052317)
If [CX.BGFEDATEDISCLOSED]<>"Y" And [ORGID] <> "70000" Then
    If [LoanTeamMember.Name.Loan Officer] = [317] Then
        FailMsg = FailMsg & "- The AE's name has overwritten the Broker Loan Originator's name and will print on the disclosures.  Please go to the Submission Disclosure form and click the Restore Broker Info button in order to proceed." & vbCRLF
    End If
End If

'Old rule: FACT Act - Credit Liabilities Validation (JM030816)
If IsEmpty([Log.MS.Date.Docs Out]) Then
    'FACTA Disclosure data requirements for Disclose Ready
    If IsEmpty([Log.MS.Date.Processing]) And [CX.BROKERDISCPATH] <> "lender disclosed" Then
        'Check for Key Factors if FICO is present 2/25/20 TRodriguez
        If (Not IsEmpty([67#1]) And Not IsEmpty([300#1]) And IsEmpty([DISCLOSURE.X13#1])) Or (Not IsEmpty([67#2]) And Not IsEmpty([300#2]) And IsEmpty([DISCLOSURE.X13#2])) Or (Not IsEmpty([67#3]) And Not IsEmpty([300#3]) And IsEmpty([DISCLOSURE.X13#3])) Or (Not IsEmpty([67#4]) And Not IsEmpty([300#4]) And IsEmpty([DISCLOSURE.X13#4])) Or (Not IsEmpty([67#5]) And Not IsEmpty([300#5]) And IsEmpty([DISCLOSURE.X13#5])) Or (Not IsEmpty([67#6]) And Not IsEmpty([300#6]) And IsEmpty([DISCLOSURE.X13#6])) Or (Not IsEmpty([67#7]) And Not IsEmpty([300#7]) And IsEmpty([DISCLOSURE.X13#7])) Or (Not IsEmpty([67#8]) And Not IsEmpty([300#8]) And IsEmpty([DISCLOSURE.X13#8])) Or (Not IsEmpty([60#1]) And Not IsEmpty([300#1]) And IsEmpty([DISCLOSURE.X17#1])) Or (Not IsEmpty([60#2]) And Not IsEmpty([300#2]) And IsEmpty([DISCLOSURE.X17#2])) Or (Not IsEmpty([60#3]) And Not IsEmpty([300#3]) And IsEmpty([DISCLOSURE.X17#3])) Or (Not IsEmpty([60#4]) And Not IsEmpty([300#4]) And IsEmpty([DISCLOSURE.X17#4]))  Or (Not IsEmpty([60#5]) And Not IsEmpty([300#5]) And IsEmpty([DISCLOSURE.X17#5]))  Or (Not IsEmpty([60#6]) And Not IsEmpty([300#6]) And IsEmpty([DISCLOSURE.X17#6]))  Or (Not IsEmpty([60#7]) And Not IsEmpty([300#7]) And IsEmpty([DISCLOSURE.X17#7])) Or (Not IsEmpty([60#8]) And Not IsEmpty([300#8]) And IsEmpty([DISCLOSURE.X17#8])) Or (Not IsEmpty([1450#1]) And Not IsEmpty([300#1]) And IsEmpty([DISCLOSURE.X33#1])) Or (Not IsEmpty([1450#2]) And Not IsEmpty([300#2]) And IsEmpty([DISCLOSURE.X33#2])) Or (Not IsEmpty([1450#3]) And Not IsEmpty([300#3]) And IsEmpty([DISCLOSURE.X33#3])) Or (Not IsEmpty([1450#4]) And Not IsEmpty([300#4]) And IsEmpty([DISCLOSURE.X33#4])) Or (Not IsEmpty([1450#5]) And Not IsEmpty([300#5]) And IsEmpty([DISCLOSURE.X33#5])) Or (Not IsEmpty([1450#6]) And Not IsEmpty([300#6]) And IsEmpty([DISCLOSURE.X33#6])) Or (Not IsEmpty([1450#7]) And Not IsEmpty([300#7]) And IsEmpty([DISCLOSURE.X33#7])) Or (Not IsEmpty([1450#8]) And Not IsEmpty([300#8]) And IsEmpty([DISCLOSURE.X33#8])) Or (Not IsEmpty([1452#1]) And Not IsEmpty([300#1]) And IsEmpty([DISCLOSURE.X37#1])) Or (Not IsEmpty([1452#2]) And Not IsEmpty([300#2]) And IsEmpty([DISCLOSURE.X37#2])) Or (Not IsEmpty([1452#3]) And Not IsEmpty([300#3]) And IsEmpty([DISCLOSURE.X37#3])) Or (Not IsEmpty([1452#4]) And Not IsEmpty([300#4]) And IsEmpty([DISCLOSURE.X37#4])) Or (Not IsEmpty([1452#5]) And Not IsEmpty([300#5]) And IsEmpty([DISCLOSURE.X37#5])) Or (Not IsEmpty([1452#6]) And Not IsEmpty([300#6]) And IsEmpty([DISCLOSURE.X37#6])) Or (Not IsEmpty([1452#7]) And Not IsEmpty([300#7]) And IsEmpty([DISCLOSURE.X37#7])) Or (Not IsEmpty([1452#8]) And Not IsEmpty([300#8]) And IsEmpty([DISCLOSURE.X37#8])) Or (Not IsEmpty([1414#1]) And Not IsEmpty([300#1]) And IsEmpty([DISCLOSURE.X53#1])) Or (Not IsEmpty([1414#2]) And Not IsEmpty([300#2]) And IsEmpty([DISCLOSURE.X53#2])) Or (Not IsEmpty([1414#3]) And Not IsEmpty([300#3]) And IsEmpty([DISCLOSURE.X53#3])) Or (Not IsEmpty([1414#4]) And Not IsEmpty([300#4]) And IsEmpty([DISCLOSURE.X53#4])) Or (Not IsEmpty([1414#5]) And Not IsEmpty([300#5]) And IsEmpty([DISCLOSURE.X53#5])) Or (Not IsEmpty([1414#6]) And Not IsEmpty([300#6]) And IsEmpty([DISCLOSURE.X53#6])) Or (Not IsEmpty([1414#7]) And Not IsEmpty([300#7]) And IsEmpty([DISCLOSURE.X53#7])) Or (Not IsEmpty([1414#8]) And Not IsEmpty([300#8]) And IsEmpty([DISCLOSURE.X53#8])) Or (Not IsEmpty([1415#1]) And Not IsEmpty([300#1]) And IsEmpty([DISCLOSURE.X57#1])) Or (Not IsEmpty([1415#2]) And Not IsEmpty([300#2]) And IsEmpty([DISCLOSURE.X57#2])) Or (Not IsEmpty([1415#3]) And Not IsEmpty([300#3]) And IsEmpty([DISCLOSURE.X57#3])) Or (Not IsEmpty([1415#4]) And Not IsEmpty([300#4]) And IsEmpty([DISCLOSURE.X57#4])) Or (Not IsEmpty([1415#5]) And Not IsEmpty([300#5]) And IsEmpty([DISCLOSURE.X57#5])) Or (Not IsEmpty([1415#6]) And Not IsEmpty([300#6]) And IsEmpty([DISCLOSURE.X57#6])) Or (Not IsEmpty([1415#7]) And Not IsEmpty([300#7]) And IsEmpty([DISCLOSURE.X57#7])) Or (Not IsEmpty([1415#8]) And Not IsEmpty([300#8]) And IsEmpty([DISCLOSURE.X57#8]))  Then
            FailMsg = FailMsg & "- Credit report FACTA information is missing and must be completed in order to proceed. Import credit liabilities for all applications or confirm there are no key factors present for the appropriate credit bureau in the Key Factors window." & vbCRLF
        End If
        'Require the Credit report dates if a credit score is present 03/10/20 TRodriguez
        If (Not IsEmpty([67#1])And IsEmpty([DISCLOSURE.X11#1])) Or (Not IsEmpty([67#2]) And IsEmpty([DISCLOSURE.X13#2])) Or (Not IsEmpty([67#3]) And IsEmpty([DISCLOSURE.X11#3])) Or (Not IsEmpty([67#4]) And IsEmpty([DISCLOSURE.X11#4])) Or (Not IsEmpty([67#5]) And IsEmpty([DISCLOSURE.X11#5])) Or (Not IsEmpty([67#6]) And IsEmpty([DISCLOSURE.X11#6])) Or (Not IsEmpty([67#7]) And IsEmpty([DISCLOSURE.X11#7])) Or (Not IsEmpty([67#8]) And IsEmpty([DISCLOSURE.X11#8])) Or (Not IsEmpty([60#1]) And IsEmpty([DISCLOSURE.X12#1])) Or (Not IsEmpty([60#2]) And IsEmpty([DISCLOSURE.X12#2])) Or (Not IsEmpty([60#3]) And IsEmpty([DISCLOSURE.X12#3])) Or (Not IsEmpty([60#4]) And IsEmpty([DISCLOSURE.X12#4])) Or (Not IsEmpty([60#5]) And IsEmpty([DISCLOSURE.X12#5])) Or (Not IsEmpty([60#6]) And IsEmpty([DISCLOSURE.X12#6])) Or (Not IsEmpty([60#7]) And IsEmpty([DISCLOSURE.X12#7])) Or (Not IsEmpty([60#8]) And IsEmpty([DISCLOSURE.X12#8])) Or (Not IsEmpty([1450#1]) And IsEmpty([DISCLOSURE.X31#1])) Or (Not IsEmpty([1450#2]) And IsEmpty([DISCLOSURE.X31#2])) Or (Not IsEmpty([1450#3]) And IsEmpty([DISCLOSURE.X31#3])) Or (Not IsEmpty([1450#4]) And IsEmpty([DISCLOSURE.X31#4])) Or (Not IsEmpty([1450#5]) And IsEmpty([DISCLOSURE.X31#5])) Or (Not IsEmpty([1450#6]) And IsEmpty([DISCLOSURE.X31#6])) Or (Not IsEmpty([1450#7]) And IsEmpty([DISCLOSURE.X31#7])) Or (Not IsEmpty([1450#8]) And IsEmpty([DISCLOSURE.X31#8])) Or (Not IsEmpty([1452#1]) And IsEmpty([DISCLOSURE.X32#1])) Or (Not IsEmpty([1452#2]) And IsEmpty([DISCLOSURE.X32#2])) Or (Not IsEmpty([1452#3]) And IsEmpty([DISCLOSURE.X32#3])) Or (Not IsEmpty([1452#4]) And IsEmpty([DISCLOSURE.X32#4])) Or (Not IsEmpty([1452#5]) And IsEmpty([DISCLOSURE.X32#5])) Or (Not IsEmpty([1452#6]) And IsEmpty([DISCLOSURE.X32#6])) Or (Not IsEmpty([1452#7]) And IsEmpty([DISCLOSURE.X32#7])) Or (Not IsEmpty([1452#8]) And IsEmpty([DISCLOSURE.X32#8])) Or (Not IsEmpty([1414#1]) And IsEmpty([DISCLOSURE.X51#1])) Or (Not IsEmpty([1414#2]) And IsEmpty([DISCLOSURE.X51#2])) Or (Not IsEmpty([1414#3]) And IsEmpty([DISCLOSURE.X51#3])) Or (Not IsEmpty([1414#4]) And IsEmpty([DISCLOSURE.X51#4])) Or (Not IsEmpty([1414#5]) And IsEmpty([DISCLOSURE.X51#5])) Or (Not IsEmpty([1414#6]) And IsEmpty([DISCLOSURE.X51#6])) Or (Not IsEmpty([1414#7]) And IsEmpty([DISCLOSURE.X51#7])) Or (Not IsEmpty([1414#8]) And IsEmpty([DISCLOSURE.X51#8])) Or (Not IsEmpty([1415#1]) And IsEmpty([DISCLOSURE.X52#1])) Or (Not IsEmpty([1415#2]) And IsEmpty([DISCLOSURE.X52#2])) Or (Not IsEmpty([1415#3]) And IsEmpty([DISCLOSURE.X52#3])) Or (Not IsEmpty([1415#4]) And IsEmpty([DISCLOSURE.X52#4])) Or (Not IsEmpty([1415#5]) And IsEmpty([DISCLOSURE.X52#5])) Or (Not IsEmpty([1415#6]) And IsEmpty([DISCLOSURE.X52#6])) Or (Not IsEmpty([1415#7]) And IsEmpty([DISCLOSURE.X52#7])) Or (Not IsEmpty([1415#8]) And IsEmpty([DISCLOSURE.X52#8]))  Then
            FailMsg = FailMsg & "- Credit Report Dates are missing from the FACTA information and must be completed in order to proceed. Import credit liabilities for all applications if the credit report was ordered via the integration or manually add the dates on the FACT Act Disclosure screen." & vbCRLF
        End If
    End If
End If

'Old rule: Starting Balance on No Impounds Validation (JM030719)
If IsEmpty([Log.MS.Date.Funding]) And [364] <>"2203991964" Then
    If [2294]="No Impounds" And [#HUD23]>0 And ([NEWHUD.X337]="Y" Or [NEWHUD.X339]="Y" Or [NEWHUD.X1726]="Y" Or [NEWHUD.X340]="Y" Or [NEWHUD.X341]="Y" Or [NEWHUD.X342]="Y" Or [NEWHUD.X343]="Y") Then
        FailMsg = FailMsg & "- Impounds Type is set to 'No Impounds' Please Clear any non-Flood Impound Settings in the Aggregate Escrow Setup screen in order to Proceed." & vbCRLF
    End If
    If [CX.FLOODIMPOUNDWAIVED]="Y" And [#HUD23]>0 And [NEWHUD.X338]="Y" Then
        FailMsg = FailMsg & "- Flood Impound is Waived. Please Clear Flood Impound Settings in the Aggregate Escrow Setup screen in order to Proceed." & vbCRLF
    End If
End If

'Old rule: Loan Limits 2024 - All Loan Types (PJA122023)
If IsEmpty([Log.MS.Date.Funding]) And [3894] = "Y" And closingDt >= #1/1/2024# Then
    'Loan Limits Updates for 2024 - PAleman 12/20/2023
    'Loan Limit Updates for 2026 - EA MLD-9831
    'Loan Limit Updates for 2027 - PJA // MLD-10593
    'Determine Conforming Limits based on State and Units, by Estimated Closing Date (763)
    Dim nonContiguous As Boolean = (state="HI" Or state="AK" Or state="GU" Or state="VI")
    If closingDt >= #01/01/2027# Then
        If nonContiguous Then
            limit = Pick([#16]-1, 1283100, 1642875, 1985850, 2468025)
        Else
            limit = Pick([#16]-1, 855400, 1095250, 1323900, 1645350)
        End If
    ElseIf closingDt >= #01/01/2026# Then
        If nonContiguous Then
            limit = Pick([#16]-1, 1249125, 1599375, 1933200, 2402625)
        Else
            limit = Pick([#16]-1, 832750, 1066250, 1288800, 1601750)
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
    If isVA And (IsEmpty(closingDt) Or closingDt>=#1/1/2024#) Then
        'Jumbo product but HB program isn't selected
        If product = "Jumbo" And Not prog.StartsWith("H")  Then
            FailMsg = FailMsg & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & ", however, a High Balance loan program has not been selected. Select a High Balance loan program in order to proceed." & vbCRLF
            'High Balance product but HB program isn't selected
        ElseIf product = "High Balance" And Not prog.StartsWith("H") Then
            FailMsg = FailMsg & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prog & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
            'Conforming product but Conforming program isn't selected
        ElseIf product = "Conforming" And prog.StartsWith("H") Then
            FailMsg = FailMsg & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prog & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
        Else
            'Do Nothing
        End If
        'Conventional Validations
    ElseIf Not prog.StartsWith("N") And Not prog.StartsWith("S") And isConv And (IsEmpty(closingDt) Or closingDt>=#1/1/2024#) Then
        'Jumbo product but Jumbo program isn't selected
        If product = "Jumbo" And Not prog.StartsWith("J")  Then
            FailMsg = FailMsg & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & ", however, a Jumbo loan program has not been selected. Select a Jumbo loan program in order to proceed." & vbCRLF
            'High Balance product but HB program isn't selected
        ElseIf product = "High Balance" And Not prog.StartsWith("H") Then
            FailMsg = FailMsg & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prog & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
            'Conforming product but Conforming program isn't selected
        ElseIf product = "Conforming" And Not prog.StartsWith("C") Then
            FailMsg = FailMsg & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prog & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
        Else
            'Do Nothing
        End If
        'USDA Validations
    ElseIf Not prog.StartsWith("N") And Not prog.StartsWith("S") And isFarm And (IsEmpty(closingDt) Or closingDt>=#1/1/2024#) Then
        'High Balance product but HB program isn't selected
        If (product = "High Balance" Or product = "Jumbo") And Not prog.StartsWith("UH") Then
            FailMsg = FailMsg & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prog & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
            'Conforming product but Conforming program isn't selected
        ElseIf product = "Conforming" And prog.StartsWith("UH") Then
            FailMsg = FailMsg & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prog & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
        Else
            'Do Nothing
        End If
        'FHA Validations
    ElseIf Not prog.StartsWith("N") And Not prog.StartsWith("S") And isFHA And (IsEmpty([3042]) Or [@3042]>=#1/1/2024#) Then
        'High Balance product but HB program isn't selected
        If (product = "High Balance" Or product = "Jumbo") And Not prog.StartsWith("H") Then
            FailMsg = FailMsg & "This Non-Conforming (Jumbo) loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prog & " loan program is selected. Select a High Balance loan program in order to proceed." & vbCRLF
            'Conforming product but Conforming program isn't selected
        ElseIf product = "Conforming" And prog.StartsWith("H") Then
            FailMsg = FailMsg & "This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prog & " loan program is selected. Select a Conforming loan program in order to proceed." & vbCRLF
        Else
            'Do Nothing
        End If
    End If
End If

'Old rule: 10. Disclose Ready -- AE Must Match LO (CT)
If Not [315].toUPPER.contains("VYLLA") And IsEmpty([Log.MS.Date.Ready for Docs]) And [LoanTeamMember.Name.Account Executive]<>[LoanTeamMember.Name.Loan Officer] Then
    FailMsg = FailMsg & "- The Account Executive does not match the Loan Officer. You must go to File Contact to update the Account Executive role to be the same as the Loan Officer selected in Disclosed Ready milestone screen." & vbCRLF
End If

If FailMsg <> "" Then
    Dim msgHead = "Please correct the following items before finishing this milestone:" & vbCRLF
    Fail(msgHead & FailMsg)
End If