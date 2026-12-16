'Baseline Updates
IgnoreValidationErrors

'Uncheck coc box
If [3168] = "Y" Then
    [3168] = "N"
End If


'Update 800 baselines based on fee change reason - UW requested

'801 section
If [CX.BASELINE.CHANGE1] = "UW requested" Then
    [cx.baseline.60] = [#454]
End If
If [CX.BASELINE.CHANGE2] = "UW requested" Then
    [cx.baseline.61] = [#L228]
End If
If [CX.BASELINE.CHANGE3] = "UW requested" Then
    [cx.baseline.62] = [#1621]
End If
If [CX.BASELINE.CHANGE4] = "UW requested" Then
    [cx.baseline.63] = [#367]
    [CX.BASELINE.CHANGE4] = ""
End If
If [CX.BASELINE.CHANGE7] = "UW requested" Then
    [cx.baseline.66] = [#155]
End If
If [CX.BASELINE.CHANGE8] = "UW requested" Then
    [cx.baseline.67] = [#1625]
End If
If [CX.BASELINE.CHANGE9] = "UW requested" Then
    [cx.baseline.68] = [#1839]
End If
If [CX.BASELINE.CHANGE10] = "UW requested" Then
    [cx.baseline.69] = [#1842]
End If
If [CX.BASELINE.CHANGE11] = "UW requested" Then
    [cx.baseline.70] = [#newhud.x733]
End If
If [CX.BASELINE.CHANGE12] = "UW requested" Then
    [cx.baseline.71] = [#newhud.x1237]
End If
If [CX.BASELINE.CHANGE13] = "UW requested" Then
    [cx.baseline.72] = [#newhud.x1245]
End If
If [CX.BASELINE.CHANGE14] = "UW requested" Then
    [cx.baseline.73] = [#newhud.x1253]
End If
If [CX.BASELINE.CHANGE15] = "UW requested" Then
    [cx.baseline.74] = [#newhud.x1261]
End If
If [CX.BASELINE.CHANGE16] = "UW requested" Then
    [cx.baseline.75] = [#newhud.x1269]
End If
If [CX.BASELINE.CHANGE17] = "UW requested" Then
    [cx.baseline.76] = [#newhud.x1277]
End If
If [CX.BASELINE.CHANGE18] = "UW requested" Then
    [cx.baseline.77] = [#newhud.x1285]
End If

'800 - 3rd section
If [CX.BASELINE.CHANGE19] = "UW requested" Then
    [cx.baseline.81] = [#newhud2.x9]
End If
If [CX.BASELINE.CHANGE20] = "UW requested" Then
    [cx.baseline.82] = [#641]
    [CX.BASELINE.CHANGE20] = ""
End If
If [CX.BASELINE.CHANGE21] = "UW requested" Then
    [cx.baseline.83] = [#640]
End If
If [CX.BASELINE.CHANGE22] = "UW requested" Then
    [cx.baseline.84] = [#336]
End If
If [CX.BASELINE.CHANGE23] = "UW requested" Then
    [cx.baseline.85] = [#newhud.x400]
End If
If [CX.BASELINE.CHANGE24] = "UW requested" Then
    [cx.baseline.86] = [#newhud.x136]
End If
If [CX.BASELINE.CHANGE25] = "UW requested" Then
    [cx.baseline.87] = [#newhud.x137]
End If
If [CX.BASELINE.CHANGE26] = "UW requested" Then
    [cx.baseline.88] = [#newhud.x138]
End If
If [CX.BASELINE.CHANGE27] = "UW requested" Then
    [cx.baseline.89] = [#newhud.x139]
End If
If [CX.BASELINE.CHANGE28] = "UW requested" Then
    [cx.baseline.90] = [#newhud.x140]
End If
If [CX.BASELINE.CHANGE29] = "UW requested" Then
    [cx.baseline.91] = [#370]
End If
If [CX.BASELINE.CHANGE30] = "UW requested" Then
    [cx.baseline.92] = [#372]
End If
If [CX.BASELINE.CHANGE31] = "UW requested" Then
    [cx.baseline.93] = [#349]
End If
If [CX.BASELINE.CHANGE32] = "UW requested" Then
    [cx.baseline.94] = [#932]
End If
If [CX.BASELINE.CHANGE33] = "UW requested" Then
    [cx.baseline.95] = [#1009]
End If
If [CX.BASELINE.CHANGE34] = "UW requested" Then
    [cx.baseline.96] = [#newhud.x1293]
End If
If [CX.BASELINE.CHANGE35] = "UW requested" Then
    [cx.baseline.97] = [#newhud.x1301]
End If
If [CX.BASELINE.CHANGE36] = "UW requested" Then
    [cx.baseline.98] = [#newhud.x1309]
End If
If [CX.BASELINE.CHANGE37] = "UW requested" Then
    [cx.baseline.99] = [#newhud.x1317]
End If
If [CX.BASELINE.CHANGE38] = "UW requested" Then
    [cx.baseline.100] = [#newhud.x1325]
End If
If [CX.BASELINE.CHANGE39] = "UW requested" Then
    [cx.baseline.101] = [#newhud.x1333]
End If
If [CX.BASELINE.CHANGE40] = "UW requested" Then
    [cx.baseline.102] = [#newhud.x1341]
End If
If [CX.BASELINE.CHANGE41] = "UW requested" Then
    [cx.baseline.103] = [#newhud.x1349]
End If
If [CX.BASELINE.CHANGE42] = "UW requested" Then
    [cx.baseline.104] = [#newhud.x1357]
End If
If [CX.BASELINE.CHANGE43] = "UW requested" Then
    [cx.baseline.105] = [#newhud.x1365]
End If
If [CX.BASELINE.CHANGE44] = "UW requested" Then
    [cx.baseline.106] = [#newhud.x1373]
End If
If [CX.BASELINE.CHANGE45] = "UW requested" Then
    [cx.baseline.107] = [#newhud.x1381]
End If
If [CX.BASELINE.CHANGE46] = "UW requested" Then
    [cx.baseline.108] = [#newhud.x1389]
End If
If [CX.BASELINE.CHANGE47] = "UW requested" Then
    [cx.baseline.109] = [#newhud.x1397]
End If
If [CX.BASELINE.CHANGE48] = "UW requested" Then
    [cx.baseline.110] = [#newhud.x1405]
End If
If [CX.BASELINE.CHANGE49] = "UW requested" Then
    [cx.baseline.111] = [#newhud.x1413]
    [CX.BASELINE.CHANGE49] = ""
End If
If [CX.BASELINE.CHANGE50] = "UW requested" Then
    [cx.baseline.112] = [#554]
End If
If [CX.BASELINE.CHANGE51] = "UW requested" Then
    [cx.baseline.113] = [#newhud.x657]
End If

'800 section: If current amount is lower than baseline update baseline
'801 section
If [#454] < [#cx.baseline.60] Then
    [cx.baseline.60] = [#454]
End If
If [#L228] < [#cx.baseline.61] Then
    [cx.baseline.61] = [#L228]
End If
If [#1621] < [#cx.baseline.62] Then
    [cx.baseline.62] = [#1621]
End If
If [#367] < [#cx.baseline.63] Then
    [cx.baseline.63] = [#367]
End If

'
If [#439] <= [#CX.BASELINE.64] Then
    [CX.BASELINE.64] = [#439]
End If

If [#NEWHUD.x225] <= [#CX.BASELINE.65] Then
    [CX.BASELINE.65] = [#NEWHUD.x225]
End If
'

If [#155] < [#cx.baseline.66] Then
    [cx.baseline.66] = [#155]
End If
If [#1625] < [#cx.baseline.67] Then
    [cx.baseline.67] = [#1625]
End If
If [#1839] < [#cx.baseline.68] Then
    [cx.baseline.68] = [#1839]
End If
If [#1842] < [#cx.baseline.69] Then
    [cx.baseline.69] = [#1842]
End If
If [#newhud.x733] < [#cx.baseline.70] Then
    [cx.baseline.70] = [#newhud.x733]
End If
If [#newhud.x1237] < [#cx.baseline.71] Then
    [cx.baseline.71] = [#newhud.x1237]
End If
If [#newhud.x1245] < [#cx.baseline.72] Then
    [cx.baseline.72] = [#newhud.x1245]
End If
If [#newhud.x1253] < [#cx.baseline.73] Then
    [cx.baseline.73] = [#newhud.x1253]
End If
If [#newhud.x1261] < [#cx.baseline.74] Then
    [cx.baseline.74] = [#newhud.x1261]
End If
If [#newhud.x1269] < [#cx.baseline.75] Then
    [cx.baseline.75] = [#newhud.x1269]
End If
If [#newhud.x1277] < [#cx.baseline.76] Then
    [cx.baseline.76] = [#newhud.x1277]
End If
If [#newhud.x1285] < [#cx.baseline.77] Then
    [cx.baseline.77] = [#newhud.x1285]
End If

'800 - 3rd section
If [#newhud2.x9] < [#cx.baseline.81] Then
    [cx.baseline.81] = [#newhud2.x9]
End If
If [#641] < [#cx.baseline.82] Then
    [cx.baseline.82] = [#641]
End If
If [#640] < [#cx.baseline.83] Then
    [cx.baseline.83] = [#640]
End If
If [#336] < [#cx.baseline.84] Then
    [cx.baseline.84] = [#336]
End If
If [#newhud.x400] < [#cx.baseline.85] Then
    [cx.baseline.85] = [#newhud.x400]
End If
If [#newhud.x136] < [#cx.baseline.86] Then
    [cx.baseline.86] = [#newhud.x136]
End If
If [#newhud.x137] < [#cx.baseline.87] Then
    [cx.baseline.87] = [#newhud.x137]
End If
If [#newhud.x138] < [#cx.baseline.88] Then
    [cx.baseline.88] = [#newhud.x138]
End If
If [#newhud.x139] < [#cx.baseline.89] Then
    [cx.baseline.89] = [#newhud.x139]
End If
If [#newhud.x140] < [#cx.baseline.90] Then
    [cx.baseline.90] = [#newhud.x140]
End If
If [#370] < [#cx.baseline.91] Then
    [cx.baseline.91] = [#370]
End If
If [#372] < [#cx.baseline.92] Then
    [cx.baseline.92] = [#372]
End If
If [#349] < [#cx.baseline.93] Then
    [cx.baseline.93] = [#349]
End If
If [#932] < [#cx.baseline.94] Then
    [cx.baseline.94] = [#932]
End If
If [#1009] < [#cx.baseline.95] Then
    [cx.baseline.95] = [#1009]
End If
If [#newhud.x1293] < [#cx.baseline.96] Then
    [cx.baseline.96] = [#newhud.x1293]
End If
If [#newhud.x1301] < [#cx.baseline.97] Then
    [cx.baseline.97] = [#newhud.x1301]
End If
If [#newhud.x1309] < [#cx.baseline.98] Then
    [cx.baseline.98] = [#newhud.x1309]
End If
If [#newhud.x1317] < [#cx.baseline.99] Then
    [cx.baseline.99] = [#newhud.x1317]
End If
If [#newhud.x1325] < [#cx.baseline.100] Then
    [cx.baseline.100] = [#newhud.x1325]
End If
If [#newhud.x1333] < [#cx.baseline.101] Then
    [cx.baseline.101] = [#newhud.x1333]
End If
If [#newhud.x1341] < [#cx.baseline.102] Then
    [cx.baseline.102] = [#newhud.x1341]
End If
If [#newhud.x1349] < [#cx.baseline.103] Then
    [cx.baseline.103] = [#newhud.x1349]
End If
If [#newhud.x1357] < [#cx.baseline.104] Then
    [cx.baseline.104] = [#newhud.x1357]
End If
If [#newhud.x1365] < [#cx.baseline.105] Then
    [cx.baseline.105] = [#newhud.x1365]
End If
If [#newhud.x1373] < [#cx.baseline.106] Then
    [cx.baseline.106] = [#newhud.x1373]
End If
If [#newhud.x1381] < [#cx.baseline.107] Then
    [cx.baseline.107] = [#newhud.x1381]
End If
If [#newhud.x1389] < [#cx.baseline.108] Then
    [cx.baseline.108] = [#newhud.x1389]
End If
If [#newhud.x1397] < [#cx.baseline.109] Then
    [cx.baseline.109] = [#newhud.x1397]
End If
If [#newhud.x1405] < [#cx.baseline.110] Then
    [cx.baseline.110] = [#newhud.x1405]
End If
If [#newhud.x1413] < [#cx.baseline.111] Then
    [cx.baseline.111] = [#newhud.x1413]
End If
If [#554] < [#cx.baseline.112] Then
    [cx.baseline.112] = [#554]
End If
If [#newhud.x657] < [#cx.baseline.113] Then
    [cx.baseline.113] = [#newhud.x657]
End If

'1100 section: If current amount is lower than baseline update baseline

If [#NEWHUD.X952] = 0.00 Then
    [cx.baseline.20] = [#NEWHUD.X952]
End If
If [#NEWHUD.X961] = 0.00 Then
    [cx.baseline.21] = [#NEWHUD.X961]
End If
If [#NEWHUD.X970] = 0.00 Then
    [cx.baseline.22] = [#NEWHUD.X970]
End If
If [#NEWHUD.X979] = 0.00 Then
    [cx.baseline.23] = [#NEWHUD.X979]
End If
If [#NEWHUD.X988] = 0.00 Then
    [cx.baseline.24] = [#NEWHUD.X988]
End If
If [#NEWHUD.X997] = 0.00 Then
    [cx.baseline.25] = [#NEWHUD.X997]
End If
If [#NEWHUD2.X11] = 0.00 Then
    [cx.baseline.26] = [#NEWHUD2.X11]
End If
If [#NEWHUD2.X14] = 0.00 Then
    [cx.baseline.27] = [#NEWHUD2.X14]
End If
If [#NEWHUD.X808] = 0.00 Then
    [cx.baseline.28] = [#NEWHUD.X808]
End If
If [#NEWHUD.X810] = 0.00 Then
    [cx.baseline.29] = [#NEWHUD.X810]
End If
If [#NEWHUD.X812] = 0.00 Then
    [cx.baseline.30] = [#NEWHUD.X812]
End If
If [#NEWHUD.X814] = 0.00 Then
    [cx.baseline.31] = [#NEWHUD.X814]
End If
If [#NEWHUD.X816] = 0.00 Then
    [cx.baseline.32] = [#NEWHUD.X816]
End If
If [#NEWHUD.X818] = 0.00 Then
    [cx.baseline.33] = [#NEWHUD.X818]
End If
If [#NEWHUD.X572] = 0.00 Then
    [cx.baseline.34] = [#NEWHUD.X572]
End If
If [#NEWHUD.X639] = 0.00 Then
    [cx.baseline.35] = [#NEWHUD.X639]
End If
If [#NEWHUD.X640] = 0.00 Then
    [cx.baseline.36] = [#NEWHUD.X640]
End If
If [#NEWHUD.X641] = 0.00 Then
    [cx.baseline.37] = [#NEWHUD.X641]
End If
If [#NEWHUD.X215] = 0.00 Then
    [cx.baseline.38] = [#NEWHUD.X215]
End If
If [#NEWHUD.X216] = 0.00 Then
    [cx.baseline.39] = [#NEWHUD.X216]
End If
If [#1763] = 0.00 Then
    [cx.baseline.40] = [#1763]
End If
If [#1768] = 0.00 Then
    [cx.baseline.41] = [#1768]
End If
If [#1773] = 0.00 Then
    [cx.baseline.42] = [#1773]
End If
If [#1778] = 0.00 Then
    [cx.baseline.43] = [#1778]
End If
If [#NEWHUD.X1604] = 0.00 Then
    [cx.baseline.44] = [#NEWHUD.X1604]
End If
If [#NEWHUD.X1612] = 0.00 Then
    [cx.baseline.45] = [#NEWHUD.X1612]
End If

'Baseline Update for CoC  - specific reasons
'Reasons: Government Increased, Loan Amount, Added to Title - update 1200 baselines
'added Add or Remove Borrower from Title MLD-9582
If [CX.COC.DUPLICATE].Contains("Government Increased") Or [CX.COC.DUPLICATE].Contains("Loan Amount") Or [CX.COC.DUPLICATE].Contains("Added to Title") Or [CX.COC.DUPLICATE].Contains("Add to or Remove") Or [CX.COC.DUPLICATE].Contains("Add or Remove Borrower from Title") Then
    [CX.BASELINE.50] = [#390]
    [CX.BASELINE.51] = [#NEWHUD.X731]
    [CX.BASELINE.52] = [#647]
    [CX.BASELINE.53] = [#648]
    [CX.BASELINE.54] = [#374]
    [CX.BASELINE.55] = [#1641]
    [CX.BASELINE.56] = [#1644]
    [CX.BASELINE.57] = [#NEWHUD.X1620]
    [CX.BASELINE.58] = [#NEWHUD.X1627]
End If

'update lender's title insurance if Loan Amount Changed is selected for CoC
If [CX.COC.DUPLICATE].Contains("Loan Amount") Then
    [CX.BASELINE.35] = [#NEWHUD.X639]
End If

'update baselines for Deed Preparation Fee and Notary Fees when Add to or remove from Title -- or old version -- is selected
'added Add or Remove Borrower from Title MLD-9582
If [CX.COC.DUPLICATE].Contains("Added to Title") Or [CX.COC.DUPLICATE].Contains("Add to or Remove") Or [CX.COC.DUPLICATE].Contains("Add or Remove Borrower from Title") Then
    If [NEWHUD.X951].Contains("Deed") Or [NEWHUD.X951].Contains("Notary") Or [NEWHUD.X951].Contains("Document") Or [NEWHUD.X951].Contains("Doc Fee") Then '"Document"
        [CX.BASELINE.20] = [#NEWHUD.X952]
    End If
    If [NEWHUD.X960].Contains("Deed") Or [NEWHUD.X960].Contains("Notary") Or [NEWHUD.X960].Contains("Document") Or [NEWHUD.X960].Contains("Doc Fee") Then
        [CX.BASELINE.21] = [#NEWHUD.X961]
    End If
    If [NEWHUD.X969].Contains("Deed") Or [NEWHUD.X969].Contains("Notary") Or [NEWHUD.X969].Contains("Document") Or [NEWHUD.X969].Contains("Doc Fee") Then
        [CX.BASELINE.22] = [#NEWHUD.X970]
    End If
    If [NEWHUD.X978].Contains("Deed") Or [NEWHUD.X978].Contains("Notary") Or [NEWHUD.X978].Contains("Document") Or [NEWHUD.X978].Contains("Doc Fee") Then
        [CX.BASELINE.23] = [#NEWHUD.X979]
    End If
    If [NEWHUD.X987].Contains("Deed") Or [NEWHUD.X987].Contains("Notary") Or [NEWHUD.X987].Contains("Document") Or [NEWHUD.X987].Contains("Doc Fee") Then
        [CX.BASELINE.24] = [#NEWHUD.X988]
    End If
    If [NEWHUD.X996].Contains("Deed") Or [NEWHUD.X996].Contains("Notary") Or [NEWHUD.X996].Contains("Document") Or [NEWHUD.X996].Contains("Doc Fee") Then
        [CX.BASELINE.25] = [#NEWHUD.X997]
    End If
    If [NEWHUD.X809].Contains("Deed") Or [NEWHUD.X809].Contains("Notary") Or [NEWHUD.X809].Contains("Document") Or [NEWHUD.X809].Contains("Doc Fee") Then
        [CX.BASELINE.29] = [#NEWHUD.X810]
    End If
    If [NEWHUD.X811].Contains("Deed") Or [NEWHUD.X811].Contains("Notary") Or [NEWHUD.X811].Contains("Document") Or [NEWHUD.X811].Contains("Doc Fee") Then
        [CX.BASELINE.30] = [#NEWHUD.X812]
    End If
    If [NEWHUD.X813].Contains("Deed") Or [NEWHUD.X813].Contains("Notary") Or [NEWHUD.X813].Contains("Document") Or [NEWHUD.X813].Contains("Doc Fee") Then
        [CX.BASELINE.31] = [#NEWHUD.X814]
    End If
    If [NEWHUD.X815].Contains("Deed") Or [NEWHUD.X815].Contains("Notary") Or [NEWHUD.X815].Contains("Document") Or [NEWHUD.X815].Contains("Doc Fee") Then
        [CX.BASELINE.32] = [#NEWHUD.X816]
    End If
    If [NEWHUD.X817].Contains("Deed") Or [NEWHUD.X817].Contains("Notary") Or [NEWHUD.X817].Contains("Document") Or [NEWHUD.X817].Contains("Doc Fee") Then
        [CX.BASELINE.33] = [#NEWHUD.X818]
    End If
    If [NEWHUD.X208].Contains("Deed") Or [NEWHUD.X208].Contains("Notary") Or [NEWHUD.X208].Contains("Document") Or [NEWHUD.X208].Contains("Doc Fee") Then
        [CX.BASELINE.38] = [#NEWHUD.X215]
    End If
    If [NEWHUD.X209].Contains("Deed") Or [NEWHUD.X209].Contains("Notary") Or [NEWHUD.X209].Contains("Document") Or [NEWHUD.X209].Contains("Doc Fee") Then
        [CX.BASELINE.39] = [#NEWHUD.X216]
    End If
    If [1762].Contains("Deed") Or [1762].Contains("Notary") Or [1762].Contains("Document") Or [1762].Contains("Doc Fee") Then
        [CX.BASELINE.40] = [#1763]
    End If
    If [1767].Contains("Deed") Or [1767].Contains("Notary") Or [1767].Contains("Document") Or [1767].Contains("Doc Fee") Then
        [CX.BASELINE.41] = [#1768]
    End If
    If [1772].Contains("Deed") Or [1772].Contains("Notary") Or [1772].Contains("Document") Or [1772].Contains("Doc Fee") Then
        [CX.BASELINE.42] = [#1773]
    End If
    If [1777].Contains("Deed") Or [1777].Contains("Notary") Or [1777].Contains("Document") Or [1777].Contains("Doc Fee") Then
        [CX.BASELINE.43] = [#1778]
    End If
    If [NEWHUD.X1602].Contains("Deed") Or [NEWHUD.X1602].Contains("Notary") Or [NEWHUD.X1602].Contains("Document") Or [NEWHUD.X1602].Contains("Doc Fee") Then
        [CX.BASELINE.44] = [#NEWHUD.X1604]
    End If
    If [NEWHUD.X1610].Contains("Deed") Or [NEWHUD.X1610].Contains("Notary") Or [NEWHUD.X1610].Contains("Document") Or [NEWHUD.X1610].Contains("Doc Fee") Then
        [CX.BASELINE.45] = [#NEWHUD.X1612]
    End If

End If

'update baselines for Notary Fees when DUAL SIGNING is selected
If [CX.COC.DUPLICATE].Contains("Dual") Then
    If [NEWHUD.X951].Contains("Notary") Then
        [CX.BASELINE.20] = [#NEWHUD.X952]
    End If
    If [NEWHUD.X960].Contains("Notary") Then
        [CX.BASELINE.21] = [#NEWHUD.X961]
    End If
    If [NEWHUD.X969].Contains("Notary") Then
        [CX.BASELINE.22] = [#NEWHUD.X970]
    End If
    If [NEWHUD.X978].Contains("Notary") Then
        [CX.BASELINE.23] = [#NEWHUD.X979]
    End If
    If [NEWHUD.X987].Contains("Notary") Then
        [CX.BASELINE.24] = [#NEWHUD.X988]
    End If
    If [NEWHUD.X996].Contains("Notary") Then
        [CX.BASELINE.25] = [#NEWHUD.X997]
    End If
    If [NEWHUD.X809].Contains("Notary") Then
        [CX.BASELINE.29] = [#NEWHUD.X810]
    End If
    If [NEWHUD.X811].Contains("Notary") Then
        [CX.BASELINE.30] = [#NEWHUD.X812]
    End If
    If [NEWHUD.X813].Contains("Notary") Then
        [CX.BASELINE.31] = [#NEWHUD.X814]
    End If
    If [NEWHUD.X815].Contains("Notary") Then
        [CX.BASELINE.32] = [#NEWHUD.X816]
    End If
    If [NEWHUD.X817].Contains("Notary") Then
        [CX.BASELINE.33] = [#NEWHUD.X818]
    End If
    If [NEWHUD.X208].Contains("Notary") Then
        [CX.BASELINE.38] = [#NEWHUD.X215]
    End If
    If [NEWHUD.X209].Contains("Notary") Then
        [CX.BASELINE.39] = [#NEWHUD.X216]
    End If
    If [1762].Contains("Notary") Then
        [CX.BASELINE.40] = [#1763]
    End If
    If [1767].Contains("Notary") Then
        [CX.BASELINE.41] = [#1768]
    End If
    If [1772].Contains("Notary") Then
        [CX.BASELINE.42] = [#1773]
    End If
    If [1777].Contains("Notary") Then
        [CX.BASELINE.43] = [#1778]
    End If
    If [NEWHUD.X1602].Contains("Notary") Then
        [CX.BASELINE.44] = [#NEWHUD.X1612]
    End If
    If [NEWHUD.X1610].Contains("Notary") Then
        [CX.BASELINE.45] = [#NEWHUD.X1612]
    End If
End If

'update itemized lender credit baseline if current credit is higher than baseline
If [#CX.CREDITS.LENDERITEM] > [#CX.BASELINE.200] Then
    [CX.BASELINE.200] = [#CX.CREDITS.LENDERITEM]
End If

'update sum lender credit baseline if current credit is higherer than baseline
'If [#CX.ALL.LENDERCREDITS] > [#CX.ALL.LENDERCREDITS.BL] Then
'    [CX.ALL.LENDERCREDITS.BL] = [#CX.ALL.LENDERCREDITS]
'End If

If [#CX.FEEVARIANCE.LUMPSUM] > [#CX.BASELINE.202] Then
    [CX.BASELINE.202] = [#CX.FEEVARIANCE.LUMPSUM]
End If

'cure summary update trigger - must be in this code at bottom to maintain trigger order - must trigger after baselines are reset
[CX.CURESUM.TRIGGER] = ""
[CX.CURESUM.TRIGGER] = "go"

'update 1100 & 1200 section for curative title
If [CX.COC.DUPLICATE].Contains("Curative") Then
    [CX.BASELINE.20] = [#CX.CURRENTAMT.1100.1]
    [CX.BASELINE.21] = [#CX.CURRENTAMT.1100.2]
    [CX.BASELINE.23] = [#CX.CURRENTAMT.1100.4]
    [CX.BASELINE.24] = [#CX.CURRENTAMT.1100.5]
    [CX.BASELINE.25] = [#CX.CURRENTAMT.1100.6]
    [CX.BASELINE.29]= [#CX.CURRENTAMT.1100.10]
    [CX.BASELINE.30]= [#CX.CURRENTAMT.1100.11]
    [CX.BASELINE.31]= [#CX.CURRENTAMT.1100.12]
    [CX.BASELINE.32]= [#CX.CURRENTAMT.1100.13]
    [CX.BASELINE.33]= [#CX.CURRENTAMT.1100.14]
    [CX.BASELINE.38]= [#CX.CURRENTAMT.1100.19]
    [CX.BASELINE.39]= [#CX.CURRENTAMT.1100.20]
    [CX.BASELINE.40]= [#CX.CURRENTAMT.1100.21]
    [CX.BASELINE.41]= [#CX.CURRENTAMT.1100.22]
    [CX.BASELINE.42]= [#CX.CURRENTAMT.1100.23]
    [CX.BASELINE.43]= [#CX.CURRENTAMT.1100.24]
    [CX.BASELINE.44]= [#CX.CURRENTAMT.1100.25]
    [CX.BASELINE.45]= [#CX.CURRENTAMT.1100.26]
    
    [CX.BASELINE.50] = [#CX.CURRENTAMT.1200.1]
    [CX.BASELINE.51] = [#CX.CURRENTAMT.1200.2]
    [CX.BASELINE.52] = [#CX.CURRENTAMT.1200.3]
    [CX.BASELINE.53] = [#CX.CURRENTAMT.1200.4]
    [CX.BASELINE.54] = [#CX.CURRENTAMT.1200.5]
    [CX.BASELINE.55] = [#CX.CURRENTAMT.1200.6]
    [CX.BASELINE.56] = [#CX.CURRENTAMT.1200.7]
    [CX.BASELINE.57] = [#CX.CURRENTAMT.1200.8]
    [CX.BASELINE.58] = [#CX.CURRENTAMT.1200.9]
End If

'Disaster Re-Inspection
'added Property Re-inspection Required MLD-9582
If [CX.COC.DUPLICATE].Contains("Disaster") Or [CX.COC.DUPLICATE].Contains("Property Re-inspection Required") Then
    If [NEWHUD2.X7] = "Inspection Fee" Or [NEWHUD2.X7] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE19].Contains("Disaster Reinspection") Then
            [CX.BASELINE.81] = [#CX.CURRENTAMT.800.19]
        End If
    End If
    
    
    If [NEWHUD.X126] = "Inspection Fee" Or [NEWHUD.X126] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE24].Contains("Disaster Reinspection") Then
            [CX.BASELINE.86] = [#CX.CURRENTAMT.800.24]
        End If
    End If
    
    If [NEWHUD.X127] = "Inspection Fee" Or [NEWHUD.X127] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE25].Contains("Disaster Reinspection") Then
            [CX.BASELINE.87] = [#CX.CURRENTAMT.800.25]
        End If
    End If
    
    If [NEWHUD.X128] = "Inspection Fee" Or [NEWHUD.X128] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE26].Contains("Disaster Reinspection") Then
            [CX.BASELINE.88] = [#CX.CURRENTAMT.800.26]
        End If
    End If
    
    If [NEWHUD.X129] = "Inspection Fee" Or [NEWHUD.X129] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE27].Contains("Disaster Reinspection") Then
            [CX.BASELINE.89] = [#CX.CURRENTAMT.800.27]
        End If
    End If
    
    If [NEWHUD.X130] = "Inspection Fee" Or [NEWHUD.X130] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE28].Contains("Disaster Reinspection") Then
            [CX.BASELINE.90] = [#CX.CURRENTAMT.800.28]
        End If
    End If
    
    If [369] = "Inspection Fee" Or [369] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE29].Contains("Disaster Reinspection") Then
            [CX.BASELINE.91] = [#CX.CURRENTAMT.800.29]
        End If
    End If
    
    If [371] = "Inspection Fee" Or [371] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE30].Contains("Disaster Reinspection") Then
            [CX.BASELINE.92] = [#CX.CURRENTAMT.800.30]
        End If
    End If
    
    If [348] = "Inspection Fee" Or [348] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE31].Contains("Disaster Reinspection") Then
            [CX.BASELINE.93] = [#CX.CURRENTAMT.800.31]
        End If
    End If
    
    If [931] = "Inspection Fee" Or [931] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE32].Contains("Disaster Reinspection") Then
            [CX.BASELINE.94] = [#CX.CURRENTAMT.800.32]
        End If
    End If
    
    If [1390] = "Inspection Fee" Or [1390] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE33].Contains("Disaster Reinspection") Then
            [CX.BASELINE.95] = [#CX.CURRENTAMT.800.33]
        End If
    End If
    
    If [NEWHUD.X1291] = "Inspection Fee" Or [NEWHUD.X1291] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE34].Contains("Disaster Reinspection") Then
            [CX.BASELINE.96] = [#CX.CURRENTAMT.800.34]
        End If
    End If
    
    If [NEWHUD.X1299] = "Inspection Fee" Or [NEWHUD.X1299] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE35].Contains("Disaster Reinspection") Then
            [CX.BASELINE.97] = [#CX.CURRENTAMT.800.35]
        End If
    End If
    
    If [NEWHUD.X1307] = "Inspection Fee" Or [NEWHUD.X1307] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE36].Contains("Disaster Reinspection") Then
            [CX.BASELINE.98] = [#CX.CURRENTAMT.800.36]
        End If
    End If
    
    If [NEWHUD.X1315] = "Inspection Fee" Or [NEWHUD.X1315] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE37].Contains("Disaster Reinspection") Then
            [CX.BASELINE.99] = [#CX.CURRENTAMT.800.37]
        End If
    End If
    
    If [NEWHUD.X1323] = "Inspection Fee" Or [NEWHUD.X1323] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE38].Contains("Disaster Reinspection") Then
            [CX.BASELINE.100] = [#CX.CURRENTAMT.800.38]
        End If
    End If
    
    If [NEWHUD.X1331] = "Inspection Fee" Or [NEWHUD.X1331] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE39].Contains("Disaster Reinspection") Then
            [CX.BASELINE.101] = [#CX.CURRENTAMT.800.39]
        End If
    End If
    
    If [NEWHUD.X1339] = "Inspection Fee" Or [NEWHUD.X1339] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE40].Contains("Disaster Reinspection") Then
            [CX.BASELINE.102] = [#CX.CURRENTAMT.800.40]
        End If
    End If
    
    If [NEWHUD.X1347] = "Inspection Fee" Or [NEWHUD.X1347] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE41].Contains("Disaster Reinspection") Then
            [CX.BASELINE.103] = [#CX.CURRENTAMT.800.41]
        End If
    End If
    
    If [NEWHUD.X1355] = "Inspection Fee" Or [NEWHUD.X1355] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE42].Contains("Disaster Reinspection") Then
            [CX.BASELINE.104] = [#CX.CURRENTAMT.800.42]
        End If
    End If
    
    If [NEWHUD.X1363] = "Inspection Fee" Or [NEWHUD.X1363] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE43].Contains("Disaster Reinspection") Then
            [CX.BASELINE.105] = [#CX.CURRENTAMT.800.43]
        End If
    End If
    
    If [NEWHUD.X1371] = "Inspection Fee" Or [NEWHUD.X1371] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE44].Contains("Disaster Reinspection") Then
            [CX.BASELINE.106] = [#CX.CURRENTAMT.800.44]
        End If
    End If
    
    If [NEWHUD.X1379] = "Inspection Fee" Or [NEWHUD.X1379] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE45].Contains("Disaster Reinspection") Then
            [CX.BASELINE.107] = [#CX.CURRENTAMT.800.45]
        End If
    End If
    
    If [NEWHUD.X1387] = "Inspection Fee" Or [NEWHUD.X1387] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE46].Contains("Disaster Reinspection") Then
            [CX.BASELINE.108] = [#CX.CURRENTAMT.800.46]
        End If
    End If
    
    If [NEWHUD.X1395] = "Inspection Fee" Or [NEWHUD.X1395] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE47].Contains("Disaster Reinspection") Then
            [CX.BASELINE.109] = [#CX.CURRENTAMT.800.47]
        End If
    End If
    
    If [NEWHUD.X1403] = "Inspection Fee" Or [NEWHUD.X1403] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE48].Contains("Disaster Reinspection") Then
            [CX.BASELINE.110] = [#CX.CURRENTAMT.800.48]
        End If
    End If
    
    If [NEWHUD.X1411] = "Inspection Fee" Or [NEWHUD.X1411] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE49].Contains("Disaster Reinspection") Then
            [CX.BASELINE.111] = [#CX.CURRENTAMT.800.49]
        End If
    End If
    
    If [410] = "Inspection Fee" Or [410] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE50].Contains("Disaster Reinspection") Then
            [CX.BASELINE.112] = [#CX.CURRENTAMT.800.50]
        End If
    End If
    
    If [NEWHUD.X656] = "Inspection Fee" Or [NEWHUD.X656] = "Reinspection Fee" Then
        If  [CX.BASELINE.CHANGE51].Contains("Disaster Reinspection") Then
            [CX.BASELINE.113] = [#CX.CURRENTAMT.800.51]
        End If
    End If
End If

'CEMA change
If [CX.COC.DUPLICATE].Contains("CEMA") Then
    '801 Our Origination Charge
    If [154] = "CEMA NY" Then 
        [CX.BASELINE.66] = [CX.CURRENTAMT.800.7]
    End If

    If [1627] = "CEMA NY" Then 
        [CX.BASELINE.67] = [CX.CURRENTAMT.800.8]
    End If

    If [1838] = "CEMA NY" Then 
        [CX.BASELINE.68] = [CX.CURRENTAMT.800.9]
    End If

    If [1841] = "CEMA NY" Then 
        [CX.BASELINE.69] = [CX.CURRENTAMT.800.10]
    End If

    If [NEWHUD.X732] = "CEMA NY" Then 
        [CX.BASELINE.70] = [CX.CURRENTAMT.800.11]
    End If

    If [NEWHUD.X1235] = "CEMA NY" Then 
        [CX.BASELINE.71] = [CX.CURRENTAMT.800.12]
    End If

    If [NEWHUD.X1243] = "CEMA NY" Then 
        [CX.BASELINE.72] = [CX.CURRENTAMT.800.13]
    End If

    If [NEWHUD.X1251] = "CEMA NY" Then 
        [CX.BASELINE.73] = [CX.CURRENTAMT.800.14]
    End If

    If [NEWHUD.X1259] = "CEMA NY" Then 
        [CX.BASELINE.74] = [CX.CURRENTAMT.800.15]
    End If

    If [NEWHUD.X1267] = "CEMA NY" Then 
        [CX.BASELINE.75] = [CX.CURRENTAMT.800.16]
    End If

    If [NEWHUD.X1275] = "CEMA NY" Then 
        [CX.BASELINE.76] = [CX.CURRENTAMT.800.17]
    End If

    If [NEWHUD.X1283] = "CEMA NY" Then 
        [CX.BASELINE.77] = [CX.CURRENTAMT.800.18]
    End If

    'Additional 800 Section Fees
    If [NEWHUD2.X7] = "CEMA NY" Then 
        [CX.BASELINE.81] = [CX.CURRENTAMT.800.19]
    End If

    If [NEWHUD.X126] = "CEMA NY" Then 
        [CX.BASELINE.86] = [CX.CURRENTAMT.800.24]
    End If

    If [NEWHUD.X127] = "CEMA NY" Then 
        [CX.BASELINE.87] = [CX.CURRENTAMT.800.25]
    End If

    If [NEWHUD.X128] = "CEMA NY" Then 
        [CX.BASELINE.88] = [CX.CURRENTAMT.800.26]
    End If

    If [NEWHUD.X129] = "CEMA NY" Then 
        [CX.BASELINE.89] = [CX.CURRENTAMT.800.27]
    End If

    If [NEWHUD.X130] = "CEMA NY" Then 
        [CX.BASELINE.90] = [CX.CURRENTAMT.800.28]
    End If

    If [369] = "CEMA NY" Then 
        [CX.BASELINE.91] = [CX.CURRENTAMT.800.29]
    End If

    If [371] = "CEMA NY" Then 
        [CX.BASELINE.92] = [CX.CURRENTAMT.800.30]
    End If

    If [348] = "CEMA NY" Then 
        [CX.BASELINE.93] = [CX.CURRENTAMT.800.31]
    End If

    If [931] = "CEMA NY" Then 
        [CX.BASELINE.94] = [CX.CURRENTAMT.800.32]
    End If

    If [1390] = "CEMA NY" Then 
        [CX.BASELINE.95] = [CX.CURRENTAMT.800.33]
    End If

    If [NEWHUD.X1291] = "CEMA NY" Then 
        [CX.BASELINE.96] = [CX.CURRENTAMT.800.34]
    End If

    If [NEWHUD.X1299] = "CEMA NY" Then 
        [CX.BASELINE.97] = [CX.CURRENTAMT.800.35]
    End If

    If [NEWHUD.X1307] = "CEMA NY" Then 
        [CX.BASELINE.98] = [CX.CURRENTAMT.800.36]
    End If

    If [NEWHUD.X1315] = "CEMA NY" Then 
        [CX.BASELINE.99] = [CX.CURRENTAMT.800.37]
    End If

    If [NEWHUD.X1323] = "CEMA NY" Then 
        [CX.BASELINE.100] = [CX.CURRENTAMT.800.38]
    End If

    If [NEWHUD.X1331] = "CEMA NY" Then 
        [CX.BASELINE.101] = [CX.CURRENTAMT.800.39]
    End If

    If [NEWHUD.X1339] = "CEMA NY" Then 
        [CX.BASELINE.102] = [CX.CURRENTAMT.800.40]
    End If

    If [NEWHUD.X1347] = "CEMA NY" Then 
        [CX.BASELINE.103] = [CX.CURRENTAMT.800.41]
    End If

    If [NEWHUD.X1355] = "CEMA NY" Then 
        [CX.BASELINE.104] = [CX.CURRENTAMT.800.42]
    End If

    If [NEWHUD.X1363] = "CEMA NY" Then 
        [CX.BASELINE.105] = [CX.CURRENTAMT.800.43]
    End If

    If [NEWHUD.X1371] = "CEMA NY" Then 
        [CX.BASELINE.106] = [CX.CURRENTAMT.800.44]
    End If

    If [NEWHUD.X1379] = "CEMA NY" Then 
        [CX.BASELINE.107] = [CX.CURRENTAMT.800.45]
    End If

    If [NEWHUD.X1387] = "CEMA NY" Then 
        [CX.BASELINE.108] = [CX.CURRENTAMT.800.46]
    End If

    If [NEWHUD.X1395] = "CEMA NY" Then 
        [CX.BASELINE.109] = [CX.CURRENTAMT.800.47]
    End If

    If [NEWHUD.X1403] = "CEMA NY" Then 
        [CX.BASELINE.110] = [CX.CURRENTAMT.800.48]
    End If

    If [NEWHUD.X1411] = "CEMA NY" Then 
        [CX.BASELINE.111] = [CX.CURRENTAMT.800.49]
    End If

    If [410] = "CEMA NY" Then 
        [CX.BASELINE.112] = [CX.CURRENTAMT.800.50]
    End If

    If [NEWHUD.X656] = "CEMA NY" Then 
        [CX.BASELINE.113] = [CX.CURRENTAMT.800.51]
    End If

    'Title Fees - Section 1100
    If [NEWHUD.X951] = "CEMA NY" Then 
        [CX.BASELINE.20] = [CX.CURRENTAMT.1100.1]
    End If

    If [NEWHUD.X960] = "CEMA NY" Then 
        [CX.BASELINE.21] = [CX.CURRENTAMT.1100.2]
    End If

    If [NEWHUD.X969] = "CEMA NY" Then 
        [CX.BASELINE.22] = [CX.CURRENTAMT.1100.3]
    End If

    If [NEWHUD.X978] = "CEMA NY" Then 
        [CX.BASELINE.23] = [CX.CURRENTAMT.1100.4]
    End If

    If [NEWHUD.X987] = "CEMA NY" Then 
        [CX.BASELINE.24] = [CX.CURRENTAMT.1100.5]
    End If

    If [NEWHUD.X996] = "CEMA NY" Then 
        [CX.BASELINE.25] = [CX.CURRENTAMT.1100.6]
    End If

    If [NEWHUD.X809] = "CEMA NY" Then 
        [CX.BASELINE.29] = [CX.CURRENTAMT.1100.10]
    End If

    If [NEWHUD.X811] = "CEMA NY" Then 
        [CX.BASELINE.30] = [CX.CURRENTAMT.1100.11]
    End If

    If [NEWHUD.X813] = "CEMA NY" Then 
        [CX.BASELINE.31] = [CX.CURRENTAMT.1100.12]
    End If

    If [NEWHUD.X815] = "CEMA NY" Then 
        [CX.BASELINE.32] = [CX.CURRENTAMT.1100.13]
    End If

    If [NEWHUD.X817] = "CEMA NY" Then 
        [CX.BASELINE.33] = [CX.CURRENTAMT.1100.14]
    End If

    If [NEWHUD.X208] = "CEMA NY" Then 
        [CX.BASELINE.38] = [CX.CURRENTAMT.1100.19]
    End If

    If [NEWHUD.X209] = "CEMA NY" Then 
        [CX.BASELINE.39] = [CX.CURRENTAMT.1100.20]
    End If

    If [1762] = "CEMA NY" Then 
        [CX.BASELINE.40] = [CX.CURRENTAMT.1100.21]
    End If

    If [1767] = "CEMA NY" Then 
        [CX.BASELINE.41] = [CX.CURRENTAMT.1100.22]
    End If

    If [1772] = "CEMA NY" Then 
        [CX.BASELINE.42] = [CX.CURRENTAMT.1100.23]
    End If

    If [1777] = "CEMA NY" Then 
        [CX.BASELINE.43] = [CX.CURRENTAMT.1100.24]
    End If

    If [NEWHUD.X1602] = "CEMA NY" Then 
        [CX.BASELINE.44] = [CX.CURRENTAMT.1100.25]
    End If

    If [NEWHUD.X1610] = "CEMA NY" Then 
        [CX.BASELINE.45] = [CX.CURRENTAMT.1100.26]
    End If

    'Government = 1200 Section
    [CX.BASELINE.50] = [#CX.CURRENTAMT.1200.1]
    [CX.BASELINE.51] = [#CX.CURRENTAMT.1200.2]
    [CX.BASELINE.52] = [#CX.CURRENTAMT.1200.3]
    [CX.BASELINE.53] = [#CX.CURRENTAMT.1200.4]
    [CX.BASELINE.54] = [#CX.CURRENTAMT.1200.5]
    [CX.BASELINE.55] = [#CX.CURRENTAMT.1200.6]
    [CX.BASELINE.56] = [#CX.CURRENTAMT.1200.7]
    [CX.BASELINE.57] = [#CX.CURRENTAMT.1200.8]
    [CX.BASELINE.58] = [#CX.CURRENTAMT.1200.9]
    
End If

'UFMIP change
'Updated with MLD-10270 (PJA)
If [CX.COC.DUPLICATE].Contains("Loan Type") Or [CX.COC.DUPLICATE].Contains("Loan Type, Term, or Program Change") Or ([CX.COC.DUPLICATE].Contains("Loan Amount Change") And [#969] > [#CX.BASELINE.201]) Then
    [CX.BASELINE.201] = [#969]
End If

'Update Broker Fees/Comp with Loan Amount Increase on locked loans // MLD-10270 (PJA)
If [CX.COC.DUPLICATE].Contains("Loan Amount Change") And [@761] <> DateTime.MinValue Then
    If [#389] <> 0 Then
        If [#439] > [#CX.BASELINE.64] Then
            [CX.BASELINE.64] = [#439]
        End If
    End If
    
    If [#NEWHUD.X223] <> 0 Then
        If [#NEWHUD.X225] > [#CX.BASELINE.65] Then
            [CX.BASELINE.65] = [#NEWHUD.X225]
        End If
    End If
End If

'Reset Baselines when changing from LPC to BPC
If [CX.COC.DUPLICATE].Contains("Broker Compensation Type")Then
    [CX.BASELINE.65] = 0
    [CX.BASELINE.64] = [#439]
End If

'subordinate change
If [CX.COC.DUPLICATE].Contains("Sub") Then
    If [NEWHUD2.X7].Contains("Sub") Then        
        [CX.BASELINE.81] = [#CX.CURRENTAMT.800.19]
    End If   
    
    If [NEWHUD.X126].Contains("Sub") Then
        [CX.BASELINE.86] = [#CX.CURRENTAMT.800.24]
    End If
    
    If [NEWHUD.X127].Contains("Sub") Then
        [CX.BASELINE.87] = [#CX.CURRENTAMT.800.25]
    End If
    
    If [NEWHUD.X128].Contains("Sub") Then
        [CX.BASELINE.88] = [#CX.CURRENTAMT.800.26]
    End If
    
    If [NEWHUD.X129].Contains("Sub") Then
        [CX.BASELINE.89] = [#CX.CURRENTAMT.800.27]
    End If
    
    If [NEWHUD.X130].Contains("Sub") Then
        [CX.BASELINE.90] = [#CX.CURRENTAMT.800.28]
    End If
    
    If [369].Contains("Sub") Then
        [CX.BASELINE.91] = [#CX.CURRENTAMT.800.29]
    End If
    
    If [371].Contains("Sub") Then
        [CX.BASELINE.92] = [#CX.CURRENTAMT.800.30]
    End If
    
    If [348].Contains("Sub") Then
        [CX.BASELINE.93] = [#CX.CURRENTAMT.800.31]
    End If
    
    If [931].Contains("Sub")  Then
        [CX.BASELINE.94] = [#CX.CURRENTAMT.800.32]
    End If
    
    If [1390].Contains("Sub")  Then
        [CX.BASELINE.95] = [#CX.CURRENTAMT.800.33]
    End If
    
    If [NEWHUD.X1291].Contains("Sub") Then
        [CX.BASELINE.96] = [#CX.CURRENTAMT.800.34]
    End If
    
    If [NEWHUD.X1299].Contains("Sub") Then
        [CX.BASELINE.97] = [#CX.CURRENTAMT.800.35]
    End If
    
    If [NEWHUD.X1307].Contains("Sub") Then
        [CX.BASELINE.98] = [#CX.CURRENTAMT.800.36]
    End If
    
    If [NEWHUD.X1315].Contains("Sub") Then
        [CX.BASELINE.99] = [#CX.CURRENTAMT.800.37]
    End If
    
    If [NEWHUD.X1323].Contains("Sub") Then
        [CX.BASELINE.100] = [#CX.CURRENTAMT.800.38]
    End If
    
    If [NEWHUD.X1331].Contains("Sub") Then
        [CX.BASELINE.101] = [#CX.CURRENTAMT.800.39]
    End If
    
    If [NEWHUD.X1339].Contains("Sub") Then
        [CX.BASELINE.102] = [#CX.CURRENTAMT.800.40]
    End If
    
    If [NEWHUD.X1347].Contains("Sub") Then
        [CX.BASELINE.103] = [#CX.CURRENTAMT.800.41]
    End If
    
    If [NEWHUD.X1355].Contains("Sub") Then
        [CX.BASELINE.104] = [#CX.CURRENTAMT.800.42]
    End If
    
    If [NEWHUD.X1363].Contains("Sub") Then
        [CX.BASELINE.105] = [#CX.CURRENTAMT.800.43]
    End If
    
    If [NEWHUD.X1371].Contains("Sub") Then
        [CX.BASELINE.106] = [#CX.CURRENTAMT.800.44]
    End If
    
    If [NEWHUD.X1379].Contains("Sub") Then
        [CX.BASELINE.107] = [#CX.CURRENTAMT.800.45]
    End If
    
    If [NEWHUD.X1387].Contains("Sub") Then
        [CX.BASELINE.108] = [#CX.CURRENTAMT.800.46]
    End If
    
    If [NEWHUD.X1395].Contains("Sub") Then
        [CX.BASELINE.109] = [#CX.CURRENTAMT.800.47]
    End If
    
    If [NEWHUD.X1403].Contains("Sub") Then
        [CX.BASELINE.110] = [#CX.CURRENTAMT.800.48]
    End If
    
    If [NEWHUD.X1411].Contains("Sub") Then
        [CX.BASELINE.111] = [#CX.CURRENTAMT.800.49]
    End If
    
    If [410].Contains("Sub") Then
        [CX.BASELINE.112] = [#CX.CURRENTAMT.800.50]
    End If
    
    If [NEWHUD.X656].Contains("Sub") Then
        [CX.BASELINE.113] = [#CX.CURRENTAMT.800.51]
    End If
    
    
    If [NEWHUD.X951].Contains("Sub") Then
        [CX.BASELINE.20] = [#CX.CURRENTAMT.1100.1]
    End If
    
    If [NEWHUD.X960].Contains("Sub") Then
        [CX.BASELINE.21] = [#CX.CURRENTAMT.1100.2]
    End If
    
    If [NEWHUD.X969].Contains("Sub") Then
        [CX.BASELINE.22] = [#CX.CURRENTAMT.1100.3]
    End If
    
    If [NEWHUD.X978].Contains("Sub") Then
        [CX.BASELINE.23] = [#CX.CURRENTAMT.1100.4]
    End If
    
    If [NEWHUD.X987].Contains("Sub") Then
        [CX.BASELINE.24] = [#CX.CURRENTAMT.1100.5]
    End If
    
    If [NEWHUD.X996].Contains("Sub") Then
        [CX.BASELINE.25] = [#CX.CURRENTAMT.1100.6]
    End If
    
    If [NEWHUD.X809].Contains("Sub") Then
        [CX.BASELINE.29]= [#CX.CURRENTAMT.1100.10]
    End If
    
    If [NEWHUD.X811].Contains("Sub") Then
        [CX.BASELINE.30]= [#CX.CURRENTAMT.1100.11]
    End If
    
    If [NEWHUD.X813].Contains("Sub") Then
        [CX.BASELINE.31]= [#CX.CURRENTAMT.1100.12]
    End If
    
    If [NEWHUD.X815].Contains("Sub") Then
        [CX.BASELINE.32]= [#CX.CURRENTAMT.1100.13]
    End If
    
    If [NEWHUD.X817].Contains("Sub") Then
        [CX.BASELINE.33]= [#CX.CURRENTAMT.1100.14]
    End If
    
    If [NEWHUD.X208].Contains("Sub") Then
        [CX.BASELINE.38]= [#CX.CURRENTAMT.1100.19]
    End If
    
    If [NEWHUD.X209].Contains("Sub") Then
        [CX.BASELINE.39]= [#CX.CURRENTAMT.1100.20]
    End If
    
    If [1762].Contains("Sub") Then
        [CX.BASELINE.40]= [#CX.CURRENTAMT.1100.21]
    End If
    
    If [1767].Contains("Sub") Then
        [CX.BASELINE.41]= [#CX.CURRENTAMT.1100.22]
    End If
    
    If [1772].Contains("Sub") Then
        [CX.BASELINE.42]= [#CX.CURRENTAMT.1100.23]
    End If
    
    If [1777].Contains("Sub") Then
        [CX.BASELINE.43]= [#CX.CURRENTAMT.1100.24]
    End If
    
    If [NEWHUD.X1602].Contains("Sub") Then
        [CX.BASELINE.44]= [#CX.CURRENTAMT.1100.25]
    End If
    
    If [NEWHUD.X1610].Contains("Sub") Then
        [CX.BASELINE.45]= [#CX.CURRENTAMT.1100.26]
    End If
    
    
    If [373].Contains("Sub") Then
        [CX.BASELINE.54] = [#CX.CURRENTAMT.1200.5]
    End If
    
    If [1640].Contains("Sub") Then
        [CX.BASELINE.55] = [#CX.CURRENTAMT.1200.6]
    End If
    
    If [1643].Contains("Sub") Then
        [CX.BASELINE.56] = [#CX.CURRENTAMT.1200.7]
    End If
    
    If [NEWHUD.X1618].Contains("Sub") Then
        [CX.BASELINE.57] = [#CX.CURRENTAMT.1200.8]
    End If
    
    If [NEWHUD.X1625].Contains("Sub") Then
        [CX.BASELINE.58] = [#CX.CURRENTAMT.1200.9]
    End If
    
End If