IgnoreValidationErrors
'AUS Monitoring Logic -- Updated 2/9/18 by JGillis to add UserName and Change Date/time to messaging
'AUS Monitoring Logic -- updated 1/16/18 by JGillis for Non-Prime/Jumbo M-AUS
'AUS Monitoring Logic -- updated 5/19/20 by TRodriguez for Loan Applicant Attestation
'AUS Monitoring Logic -- updated 3/6/21 by TRodriguez Retire Loan Applicant Attestation
'AUS Monitoring Logic -- updated 5/18/2026 by PJA to compare Non-Warrantable Condo indicator (MLD-10154)

Dim Msg As String = ""

'Calculate any change to Taxes/Insurance/Association as a percentage of the income and allow up to a 2% increase and store only if increase
Dim TIAChange As Decimal
TIAChange = IIf([#1389] > 0 And [#AUS.X41] > 0, Div(([#1809#1] - [#CX.AUS.PIMI]), [#1389]) - Div(([#AUS.X32] - [#CX.AUS.PIMIAPPROVED]), [#AUS.X41]), 0)
TIAChange = IIf(TIAChange > 0, TIAChange * 100, 0)

'Rounding the LTV/CLTV and HCLTV up to a whole number
Dim ausLTV As Integer = IIf(Int([#CX.AUS.LAST.SUB.LTV]) = [#CX.AUS.LAST.SUB.LTV], [#CX.AUS.LAST.SUB.LTV], Int([#CX.AUS.LAST.SUB.LTV])+1)
Dim ausCLTV As Integer = IIf(Int([#CX.AUS.LAST.SUB.CLTV]) = [#CX.AUS.LAST.SUB.CLTV], [#CX.AUS.LAST.SUB.CLTV], Int([#CX.AUS.LAST.SUB.CLTV])+1)
Dim ausHCLTV As Integer = IIf(Int([#CX.AUS.LAST.SUB.HCLTV]) = [#CX.AUS.LAST.SUB.HCLTV], [#CX.AUS.LAST.SUB.HCLTV], Int([#CX.AUS.LAST.SUB.HCLTV])+1)
Dim ldLTV As Integer = IIf(Int([#353]) = [#353], [#353], Int([#353])+1)
Dim ldCLTV As Integer = IIf(Int([#976]) = [#976], [#976], Int([#976])+1)
Dim ldHCLTV As Integer = IIf(Int([#1540]) = [#1540], [#1540], Int([#1540])+1)

If Not IsEmpty([CX.AUS.UPDATED]) Then
    If [#AUS.X19] < [#3] Then
        Msg = Msg & "Note Rate increased by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [AUS.X1] <> [1543] Then
        Msg = Msg & "AUS Underwriting Type changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If ausLTV <> ldLTV Then
        Msg = Msg & "LTV has changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If ausCLTV <> ldCLTV Then
        Msg = Msg & "CLTV changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If ausHCLTV <> ldHCLTV Then
        Msg = Msg & "HCLTV changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'Housing Expense Ratio - Decrease OK; Increase under 0.10% is OK
    If [#AUS.X14] + 0.1 + TIAChange < [#740] Then
        Msg = Msg & "Housing Expense Ratio changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'Total Expense Ratio - Decrease OK; Increase under 0.10% is OK
    If [#AUS.X15] + 0.1 + TIAChange < [#742] Then
        Msg = Msg & "Total Expense Ratio changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [#AUS.X16] <> [#2] Then
        Msg = Msg & "Total Loan Amount changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [#AUS.X17] <> [#136] Then
        Msg = Msg & "Sales Price changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [#AUS.X18] <> [#356] Then
        Msg = Msg & "Appraised Value changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [AUS.X23] <> [19] Then
        Msg = Msg & "Loan Purpose changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [AUS.X24] <> [299] Then
        Msg = Msg & "Refi Purpose changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [CX.AUS.LASTAPP.LOANTYPE] <> [1172] Then 'updated comparison field [AUS.X20] to new custom calc field per MLD-8246
        Msg = Msg & "Loan Type changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [#AUS.X21] <> [#4] Then
        Msg = Msg & "Loan Term changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [AUS.X22] <> [608] Then
        Msg = Msg & "Amortization Type changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'Exclude FICO comparison rules for FHA/VA Streamline Non-Credit Qualifying loans - JM 5/21/19 as per MLD-2811
    If Not (([1172] = "VA" Or [1172] = "FHA") And [MORNET.X67].Contains("Streamline") And [3659] = "Non-Credit Qualifying") Then
        If [#CX.AUS.FICO] <> [#VASUMM.X23] Then
            Msg = Msg & "FICO/Credit Score changed by " & UserName & " on " & Now & "." & vbCRLF
        End If
    End If
    
    If [CX.AUS.OCCUPANCY] <> [1811#1] Then
        Msg = Msg & "Occupancy changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [CX.AUS.PROPERTYTYPE] <> [1553] Then
        Msg = Msg & "Property Type changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'Calculate any change to Taxes/Insurance/Association as a percentage of the income and allow up to a 2% increase for Non-USDA, but max $50 increase for USDA; VA loans have zero tolerance so any increase to the housing expense requires re-approval
    If [#AUS.X32] + 1 < [#1809] And [1172] = "VA" Then
        Msg = Msg & "Total Housing Payment increased on VA loan by " & UserName & " on " & Now & "." & vbCRLF
    Else If (TIAChange > 2 And [1172] <> "FarmersHomeAdministration") And ([3659] <> "Non-Credit Qualifying" Or IsEmpty([CX.AUS.PIMIAPPROVED])) Then
        Msg = Msg & "Total Housing Payment increased beyond tolerance changed on Credit Qualifying loan by " & UserName & " on " & Now & "." & vbCRLF
    Else If ([#AUS.X32] + 50 < [#1809] And [1172] = "FarmersHomeAdministration") And ([3659] <> "Non-Credit Qualifying" Or IsEmpty([CX.AUS.PIMIAPPROVED])) Then
        Msg = Msg & "Total Housing Payment increased beyond $50 USDA tolerance changed on Credit Qualifying loan by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'USDA allows up to $50 increase to P&I Payment
    Dim USDATolerance As Integer
    USDATolerance = IIf([1172] = "FarmersHomeAdministration", 50, 0)
    If Not IsEmpty([CX.AUS.PIMIAPPROVED]) And Int([#CX.AUS.PIMIAPPROVED]) + USDATolerance < Int([#CX.AUS.PIMI]) And [3659] = "Non-Credit Qualifying" Then
        Msg = Msg & "P&I Payment or Mortgage Insurance Amount has changed on a non-credit qualifying Streamline/IRRRL by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [#AUS.X33] + USDATolerance + 1 < [#350] Then
        Msg = Msg & "Total Monthly Debt increased beyond tolerance by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'Income can change up or down by $1 without alert
    If ABS([#AUS.X41] - [#1389]) > 1 Then
        Msg = Msg & "Total Monthly Income changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'Assets can change up or down by $1 without alert
    If ABS([#AUS.X42] - [#915#1]) > 1 Then
        Msg = Msg & "Total Liquid Assets changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [#CX.AUS.RESERVES] > [#1548] Then
        If [3659] = "Non-Credit Qualifying" And [#1548] > 0 Then
            'OK For Reserves To decrease As Long As Not negative For non-credit quals
        Else
            Msg = Msg & "# Months Reserves decreased by " & UserName & " on " & Now & "." & vbCRLF
        End If
    End If
    
    If [#CX.AUS.MIP] - [#969] > .01 Or [#CX.AUS.MIP] - [#969] < -.01 Then
        Msg = Msg & "UFMIP/Funding Fee/Guarantee Fee changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [CX.AUS.ELIGIBILITY] <> [CX.MUS.ELIGIBILITY] And (Left([1401], 1) = "J" Or Left([1401], 1) = "N") Then
        Msg = Msg & "M-AUS Eligibility has changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [CX.AUS.CREDITGRADE] <> [2343] And (Left([1401], 1) = "J" Or Left([1401], 1) = "N") Then
        Msg = Msg & "M-AUS Credit Grade has changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'Undisclosed Debt messaging (Credit Qualifying only): JeMarcelo MLD-3146 8/14/19
    If Not ([1401].Contains("INVADV") Or ([1401].Contains("SR") And [3659] = "Non-Credit Qualifying") Or [1401].Contains("IRRRL") Or [1401] = "U30FP") Then
        If [CX.AUS.UNDISCLOSEDDEBT] <> "Y" And [CX.CLDOCVALID.ADDTLDEBT] = "Y" Then
            Msg = Msg & "Undisclosed Debt has changed by " & UserName & " on " & Now & "." & vbCRLF
        End If
    End If
    
    'Any program changes require re-approval
    If [1401] <> [CX.AUS.LOANPROGRAM] And Not IsEmpty([CX.AUS.LOANPROGRAM]) Then
        Msg = Msg & "Loan Program changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'DTI test at 45% threshold for Conforming Conventional
    If [1172] = "Conventional" And Not [1401].StartsWith("N") And [#AUS.X15] <= 45 And [#742] > 45 Then
        Msg = Msg & "Conventional loan debt ratio increased above 45% and was previously approved under 45% by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'DSCR is less than approved DSCR
    If [CX.MUS.DSR] < [CX.AUS.DSCR] Then
        Msg = Msg & "DSCR is lower than previous approved value and changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'MLD-8349 adding Credit Reference # snapshot
    If [CX.AUS.300] <> [300] Then
        Msg = Msg & "Credit Reference Number Changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'MLD-9687 Non Agency Updates for Rural Area and Declining Market
    If (IsEmpty([3314]) And [CX.AUS.RURAL] = "Y") Or ([3314] = "N" And [CX.AUS.RURAL] = "Y") Or ([3314] = "Y" And ([CX.AUS.RURAL] = "N" Or IsEmpty([CX.AUS.RURAL]))) Then
        Msg = Msg & "Rural Area indicator changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    If [CX.AA.LPNEIGHBORHOOD] <> [CX.AUS.NEIGHBORHOOD] Then
        Msg = Msg & "Declining Market indicator changed by " & UserName & " on " & Now & "." & vbCRLF
    End If
    
    'MLD-10154 adding messaging for Non-Warrantable Condo changes
    If IsEmpty([LOG.MS.Date.CLEAR TO CLOSE]) Or [@LOG.MS.Date.CLEAR TO CLOSE] > #06/03/2026# Then
        If [3316] <> [CX.AUS.3316] And Not ([3316] = "" And [CX.AUS.3316] = "N") And Not ([3316] = "N" And [CX.AUS.3316] = "") Then
            Msg = Msg & "Non-Warrantable Condo indicator changed by " & UserName & " on " & Now & "." & vbCRLF
        End If
    End If
    
    'MLD-10157 adding messaging for Condotel changes
    If IsEmpty([LOG.MS.Date.CLEAR TO CLOSE]) Or [@LOG.MS.Date.CLEAR TO CLOSE] > #06/03/2026# Then
        If [3315] <> [CX.AUS.3315] And Not ([3315] = "" And [CX.AUS.3315] = "N") And Not ([3315] = "N" And [CX.AUS.3315] = "") Then
            Msg = Msg & "Condotel indicator changed by " & UserName & " on " & Now & "." & vbCRLF
        End If
    End If
    
    'Failure Message
    If Msg <> ""
        [CX.AUS.TRACKING] = Msg
    Else
        [CX.AUS.TRACKING] = ""
    End If
End If