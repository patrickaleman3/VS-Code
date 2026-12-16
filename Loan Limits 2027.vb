'Loan Limits Updates for 2027 - PJA // MLD-10593 12/10/2026
Dim product As String
Dim limit As Decimal
Dim state As String = [14]
Dim conf As String = [3331]
Dim loanAmt As Decimal = [#1109]
Dim prodCode As String = [1401]
Dim loanType As String = [1172]

'Determine Conforming Limits based on State and Units
'Loan Limit Updates for 2027 - PJA // MLD-10593
Dim nonContiguous As Boolean = (state="HI" Or state="AK" Or state="GU" Or state="VI")
If nonContiguous Then
    limit = Pick([#16]-1, 1283100, 1642875, 1985850, 2468025)
Else
    limit = Pick([#16]-1, 855400, 1095250, 1323900, 1645350)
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
If loanType = "VA" Then
    'Jumbo product but HB program isn't selected
    If product = "Jumbo" And Not prodCode.StartsWith("H")  Then
        Fail("This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & ", however, a High Balance loan program has not been selected. Select a High Balance loan program in order to proceed.")
    'High Balance product but HB program isn't selected
    ElseIf product = "High Balance" And Not prodCode.StartsWith("H") Then
        Fail("This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prodCode & " loan program is selected. Select a High Balance loan program in order to proceed.")
    'Conforming product but Conforming program isn't selected
    ElseIf product = "Conforming" And prodCode.StartsWith("H") Then
        Fail("This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prodCode & " loan program is selected. Select a Conforming loan program in order to proceed.")
    Else
    'Do Nothing
    End If

'Conventional Validations
ElseIf Not prodCode.StartsWith("N") And Not prodCode.StartsWith("S") And loanType="Conventional" Then
    'Jumbo product but Jumbo program isn't selected
    If product = "Jumbo" And Not prodCode.StartsWith("J")  Then
        Fail("This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & ", however, a Jumbo loan program has not been selected. Select a Jumbo loan program in order to proceed.")
    'High Balance product but HB program isn't selected
    ElseIf product = "High Balance" And Not prodCode.StartsWith("H") Then
        Fail("This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prodCode & " loan program is selected. Select a High Balance loan program in order to proceed.")
    'Conforming product but Conforming program isn't selected
    ElseIf product = "Conforming" And Not prodCode.StartsWith("C") Then
        Fail("This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prodCode & " loan program is selected. Select a Conforming loan program in order to proceed.")
    Else
    'Do Nothing
    End If

'USDA Validations
ElseIf Not prodCode.StartsWith("N") And Not prodCode.StartsWith("S") And loanType="FarmersHomeAdministration" Then
    'High Balance product but HB program isn't selected
    If (product = "High Balance" Or product = "Jumbo") And Not prodCode.StartsWith("UH") Then
        Fail("This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prodCode & " loan program is selected. Select a High Balance loan program in order to proceed.")
    'Conforming product but Conforming program isn't selected
    ElseIf product = "Conforming" And prodCode.StartsWith("UH") Then
        Fail("This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prodCode & " loan program is selected. Select a Conforming loan program in order to proceed.")
    Else
    'Do Nothing
    End If

'FHA Validations
ElseIf Not prodCode.StartsWith("N") And Not prodCode.StartsWith("S") And loanType="FHA" Then
    'High Balance product but HB program isn't selected
    If (product = "High Balance" Or product = "Jumbo") And Not prodCode.StartsWith("H") Then
        Fail("This Non-Conforming (Jumbo) loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " exceeding the conforming limit $" & limit & ", however this " & prodCode & " loan program is selected. Select a High Balance loan program in order to proceed.")
    'Conforming product but Conforming program isn't selected
    ElseIf product = "Conforming" And prodCode.StartsWith("H") Then
        Fail("This " & product & " loan is listed as a " & [16] & " unit property with a loan amount of $" & loanAmt & " which is within the conforming limit of $" & limit & ", however this " & prodCode & " loan program is selected. Select a Conforming loan program in order to proceed.")
    Else
    'Do Nothing
    End If
End If