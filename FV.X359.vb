'Baseline Updates
IgnoreValidationErrors

'Uncheck coc box
If [3168] = "Y" Then
    [3168] = "N"
End If

'Update 800 baselines based on fee change reason - UW requested
'801 section
If [CX.BASELINE.CHANGE1] = "UW requested" Then
    [CX.BASELINE.60] = [#454]
End If
If [CX.BASELINE.CHANGE2] = "UW requested" Then
    [CX.BASELINE.61] = [#L228]
End If
If [CX.BASELINE.CHANGE3] = "UW requested" Then
    [CX.BASELINE.62] = [#1621]
End If
If [CX.BASELINE.CHANGE4] = "UW requested" Then
    [CX.BASELINE.63] = [#367]
    [CX.BASELINE.CHANGE4] = ""
End If
If [CX.BASELINE.CHANGE7] = "UW requested" Then
    [CX.BASELINE.66] = [#155]
End If
If [CX.BASELINE.CHANGE8] = "UW requested" Then
    [CX.BASELINE.67] = [#1625]
End If
If [CX.BASELINE.CHANGE9] = "UW requested" Then
    [CX.BASELINE.68] = [#1839]
End If
If [CX.BASELINE.CHANGE10] = "UW requested" Then
    [CX.BASELINE.69] = [#1842]
End If
If [CX.BASELINE.CHANGE11] = "UW requested" Then
    [CX.BASELINE.70] = [#NEWHUD.x733]
End If
If [CX.BASELINE.CHANGE12] = "UW requested" Then
    [CX.BASELINE.71] = [#NEWHUD.x1237]
End If
If [CX.BASELINE.CHANGE13] = "UW requested" Then
    [CX.BASELINE.72] = [#NEWHUD.x1245]
End If
If [CX.BASELINE.CHANGE14] = "UW requested" Then
    [CX.BASELINE.73] = [#NEWHUD.x1253]
End If
If [CX.BASELINE.CHANGE15] = "UW requested" Then
    [CX.BASELINE.74] = [#NEWHUD.x1261]
End If
If [CX.BASELINE.CHANGE16] = "UW requested" Then
    [CX.BASELINE.75] = [#NEWHUD.x1269]
End If
If [CX.BASELINE.CHANGE17] = "UW requested" Then
    [CX.BASELINE.76] = [#NEWHUD.x1277]
End If
If [CX.BASELINE.CHANGE18] = "UW requested" Then
    [CX.BASELINE.77] = [#NEWHUD.x1285]
End If

'800 - 3rd section
If [CX.BASELINE.CHANGE19] = "UW requested" Then
    [CX.BASELINE.81] = [#NEWHUD2.x9]
End If
If [CX.BASELINE.CHANGE20] = "UW requested" Then
    [CX.BASELINE.82] = [#641]
    [CX.BASELINE.CHANGE20] = ""
End If
If [CX.BASELINE.CHANGE21] = "UW requested" Then
    [CX.BASELINE.83] = [#640]
End If
If [CX.BASELINE.CHANGE22] = "UW requested" Then
    [CX.BASELINE.84] = [#336]
End If
If [CX.BASELINE.CHANGE23] = "UW requested" Then
    [CX.BASELINE.85] = [#NEWHUD.x400]
End If
If [CX.BASELINE.CHANGE24] = "UW requested" Then
    [CX.BASELINE.86] = [#NEWHUD.x136]
End If
If [CX.BASELINE.CHANGE25] = "UW requested" Then
    [CX.BASELINE.87] = [#NEWHUD.x137]
End If
If [CX.BASELINE.CHANGE26] = "UW requested" Then
    [CX.BASELINE.88] = [#NEWHUD.x138]
End If
If [CX.BASELINE.CHANGE27] = "UW requested" Then
    [CX.BASELINE.89] = [#NEWHUD.x139]
End If
If [CX.BASELINE.CHANGE28] = "UW requested" Then
    [CX.BASELINE.90] = [#NEWHUD.x140]
End If
If [CX.BASELINE.CHANGE29] = "UW requested" Then
    [CX.BASELINE.91] = [#370]
End If
If [CX.BASELINE.CHANGE30] = "UW requested" Then
    [CX.BASELINE.92] = [#372]
End If
If [CX.BASELINE.CHANGE31] = "UW requested" Then
    [CX.BASELINE.93] = [#349]
End If
If [CX.BASELINE.CHANGE32] = "UW requested" Then
    [CX.BASELINE.94] = [#932]
End If
If [CX.BASELINE.CHANGE33] = "UW requested" Then
    [CX.BASELINE.95] = [#1009]
End If
If [CX.BASELINE.CHANGE34] = "UW requested" Then
    [CX.BASELINE.96] = [#NEWHUD.x1293]
End If
If [CX.BASELINE.CHANGE35] = "UW requested" Then
    [CX.BASELINE.97] = [#NEWHUD.x1301]
End If
If [CX.BASELINE.CHANGE36] = "UW requested" Then
    [CX.BASELINE.98] = [#NEWHUD.x1309]
End If
If [CX.BASELINE.CHANGE37] = "UW requested" Then
    [CX.BASELINE.99] = [#NEWHUD.x1317]
End If
If [CX.BASELINE.CHANGE38] = "UW requested" Then
    [CX.BASELINE.100] = [#NEWHUD.x1325]
End If
If [CX.BASELINE.CHANGE39] = "UW requested" Then
    [CX.BASELINE.101] = [#NEWHUD.x1333]
End If
If [CX.BASELINE.CHANGE40] = "UW requested" Then
    [CX.BASELINE.102] = [#NEWHUD.x1341]
End If
If [CX.BASELINE.CHANGE41] = "UW requested" Then
    [CX.BASELINE.103] = [#NEWHUD.x1349]
End If
If [CX.BASELINE.CHANGE42] = "UW requested" Then
    [CX.BASELINE.104] = [#NEWHUD.x1357]
End If
If [CX.BASELINE.CHANGE43] = "UW requested" Then
    [CX.BASELINE.105] = [#NEWHUD.x1365]
End If
If [CX.BASELINE.CHANGE44] = "UW requested" Then
    [CX.BASELINE.106] = [#NEWHUD.x1373]
End If
If [CX.BASELINE.CHANGE45] = "UW requested" Then
    [CX.BASELINE.107] = [#NEWHUD.x1381]
End If
If [CX.BASELINE.CHANGE46] = "UW requested" Then
    [CX.BASELINE.108] = [#NEWHUD.x1389]
End If
If [CX.BASELINE.CHANGE47] = "UW requested" Then
    [CX.BASELINE.109] = [#NEWHUD.x1397]
End If
If [CX.BASELINE.CHANGE48] = "UW requested" Then
    [CX.BASELINE.110] = [#NEWHUD.x1405]
End If
If [CX.BASELINE.CHANGE49] = "UW requested" Then
    [CX.BASELINE.111] = [#NEWHUD.x1413]
    [CX.BASELINE.CHANGE49] = ""
End If
If [CX.BASELINE.CHANGE50] = "UW requested" Then
    [CX.BASELINE.112] = [#554]
End If
If [CX.BASELINE.CHANGE51] = "UW requested" Then
    [CX.BASELINE.113] = [#NEWHUD.x657]
End If

'800 section: If current amount is lower than baseline update baseline
'801 section
If [#454] < [#CX.BASELINE.60] Then
    [CX.BASELINE.60] = [#454]
End If
If [#L228] < [#CX.BASELINE.61] Then
    [CX.BASELINE.61] = [#L228]
End If
If [#1621] < [#CX.BASELINE.62] Then
    [CX.BASELINE.62] = [#1621]
End If
If [#367] < [#CX.BASELINE.63] Then
    [CX.BASELINE.63] = [#367]
End If

'
If [#439] <= [#CX.BASELINE.64] Then
    [CX.BASELINE.64] = [#439]
End If

If [#NEWHUD.x225] <= [#CX.BASELINE.65] Then
    [CX.BASELINE.65] = [#NEWHUD.x225]
End If
'

If [#155] < [#CX.BASELINE.66] Then
    [CX.BASELINE.66] = [#155]
End If
If [#1625] < [#CX.BASELINE.67] Then
    [CX.BASELINE.67] = [#1625]
End If
If [#1839] < [#CX.BASELINE.68] Then
    [CX.BASELINE.68] = [#1839]
End If
If [#1842] < [#CX.BASELINE.69] Then
    [CX.BASELINE.69] = [#1842]
End If
If [#NEWHUD.x733] < [#CX.BASELINE.70] Then
    [CX.BASELINE.70] = [#NEWHUD.x733]
End If
If [#NEWHUD.x1237] < [#CX.BASELINE.71] Then
    [CX.BASELINE.71] = [#NEWHUD.x1237]
End If
If [#NEWHUD.x1245] < [#CX.BASELINE.72] Then
    [CX.BASELINE.72] = [#NEWHUD.x1245]
End If
If [#NEWHUD.x1253] < [#CX.BASELINE.73] Then
    [CX.BASELINE.73] = [#NEWHUD.x1253]
End If
If [#NEWHUD.x1261] < [#CX.BASELINE.74] Then
    [CX.BASELINE.74] = [#NEWHUD.x1261]
End If
If [#NEWHUD.x1269] < [#CX.BASELINE.75] Then
    [CX.BASELINE.75] = [#NEWHUD.x1269]
End If
If [#NEWHUD.x1277] < [#CX.BASELINE.76] Then
    [CX.BASELINE.76] = [#NEWHUD.x1277]
End If
If [#NEWHUD.x1285] < [#CX.BASELINE.77] Then
    [CX.BASELINE.77] = [#NEWHUD.x1285]
End If

'800 - 3rd section
If [#NEWHUD2.x9] < [#CX.BASELINE.81] Then
    [CX.BASELINE.81] = [#NEWHUD2.x9]
End If
If [#641] < [#CX.BASELINE.82] Then
    [CX.BASELINE.82] = [#641]
End If
If [#640] < [#CX.BASELINE.83] Then
    [CX.BASELINE.83] = [#640]
End If
If [#336] < [#CX.BASELINE.84] Then
    [CX.BASELINE.84] = [#336]
End If
If [#NEWHUD.x400] < [#CX.BASELINE.85] Then
    [CX.BASELINE.85] = [#NEWHUD.x400]
End If
If [#NEWHUD.x136] < [#CX.BASELINE.86] Then
    [CX.BASELINE.86] = [#NEWHUD.x136]
End If
If [#NEWHUD.x137] < [#CX.BASELINE.87] Then
    [CX.BASELINE.87] = [#NEWHUD.x137]
End If
If [#NEWHUD.x138] < [#CX.BASELINE.88] Then
    [CX.BASELINE.88] = [#NEWHUD.x138]
End If
If [#NEWHUD.x139] < [#CX.BASELINE.89] Then
    [CX.BASELINE.89] = [#NEWHUD.x139]
End If
If [#NEWHUD.x140] < [#CX.BASELINE.90] Then
    [CX.BASELINE.90] = [#NEWHUD.x140]
End If
If [#370] < [#CX.BASELINE.91] Then
    [CX.BASELINE.91] = [#370]
End If
If [#372] < [#CX.BASELINE.92] Then
    [CX.BASELINE.92] = [#372]
End If
If [#349] < [#CX.BASELINE.93] Then
    [CX.BASELINE.93] = [#349]
End If
If [#932] < [#CX.BASELINE.94] Then
    [CX.BASELINE.94] = [#932]
End If
If [#1009] < [#CX.BASELINE.95] Then
    [CX.BASELINE.95] = [#1009]
End If
If [#NEWHUD.x1293] < [#CX.BASELINE.96] Then
    [CX.BASELINE.96] = [#NEWHUD.x1293]
End If
If [#NEWHUD.x1301] < [#CX.BASELINE.97] Then
    [CX.BASELINE.97] = [#NEWHUD.x1301]
End If
If [#NEWHUD.x1309] < [#CX.BASELINE.98] Then
    [CX.BASELINE.98] = [#NEWHUD.x1309]
End If
If [#NEWHUD.x1317] < [#CX.BASELINE.99] Then
    [CX.BASELINE.99] = [#NEWHUD.x1317]
End If
If [#NEWHUD.x1325] < [#CX.BASELINE.100] Then
    [CX.BASELINE.100] = [#NEWHUD.x1325]
End If
If [#NEWHUD.x1333] < [#CX.BASELINE.101] Then
    [CX.BASELINE.101] = [#NEWHUD.x1333]
End If
If [#NEWHUD.x1341] < [#CX.BASELINE.102] Then
    [CX.BASELINE.102] = [#NEWHUD.x1341]
End If
If [#NEWHUD.x1349] < [#CX.BASELINE.103] Then
    [CX.BASELINE.103] = [#NEWHUD.x1349]
End If
If [#NEWHUD.x1357] < [#CX.BASELINE.104] Then
    [CX.BASELINE.104] = [#NEWHUD.x1357]
End If
If [#NEWHUD.x1365] < [#CX.BASELINE.105] Then
    [CX.BASELINE.105] = [#NEWHUD.x1365]
End If
If [#NEWHUD.x1373] < [#CX.BASELINE.106] Then
    [CX.BASELINE.106] = [#NEWHUD.x1373]
End If
If [#NEWHUD.x1381] < [#CX.BASELINE.107] Then
    [CX.BASELINE.107] = [#NEWHUD.x1381]
End If
If [#NEWHUD.x1389] < [#CX.BASELINE.108] Then
    [CX.BASELINE.108] = [#NEWHUD.x1389]
End If
If [#NEWHUD.x1397] < [#CX.BASELINE.109] Then
    [CX.BASELINE.109] = [#NEWHUD.x1397]
End If
If [#NEWHUD.x1405] < [#CX.BASELINE.110] Then
    [CX.BASELINE.110] = [#NEWHUD.x1405]
End If
If [#NEWHUD.x1413] < [#CX.BASELINE.111] Then
    [CX.BASELINE.111] = [#NEWHUD.x1413]
End If
If [#554] < [#CX.BASELINE.112] Then
    [CX.BASELINE.112] = [#554]
End If
If [#NEWHUD.x657] < [#CX.BASELINE.113] Then
    [CX.BASELINE.113] = [#NEWHUD.x657]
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

'Loan Type, Term, or Program Change / NY CEMA
 If [CX.COC.DUPLICATE].Contains("Loan Type, Term, or Program Change") Then

    '1200 Fees
    If [#CX.CURRENTAMT.1200.2] > [#CX.BASELINE.51] Then
        [CX.BASELINE.51] = [#CX.CURRENTAMT.1200.2] 
    ElseIf [#CX.CURRENTAMT.1200.2] = 0 Then
        [CX.BASELINE.51] = 0
    End If

    If [#CX.CURRENTAMT.1200.3] > [#CX.BASELINE.52] Then
        [CX.BASELINE.52] = [#CX.CURRENTAMT.1200.3]
    ElseIf [#CX.CURRENTAMT.1200.3] = 0 Then
        [CX.BASELINE.52] = 0
    End If

    If [#CX.CURRENTAMT.1200.4] > [#CX.BASELINE.53] Then
        [CX.BASELINE.53] = [#CX.CURRENTAMT.1200.4]
    ElseIf [#CX.CURRENTAMT.1200.4] = 0 Then
        [CX.BASELINE.53] = 0
    End If
    
    '800 Fees
    If [154] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.7] > [#CX.BASELINE.66] Then
            [CX.BASELINE.66] = [#CX.CURRENTAMT.800.7]
        End If
    End If

    If [1627] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.8] > [#CX.BASELINE.67] Then
            [CX.BASELINE.67] = [#CX.CURRENTAMT.800.8]
        End If
    End If

    If [1838] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.9] > [#CX.BASELINE.68] Then
            [CX.BASELINE.68] = [#CX.CURRENTAMT.800.9]
        End If
    End If

    If [1841] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.10] > [#CX.BASELINE.69] Then
            [CX.BASELINE.69] = [#CX.CURRENTAMT.800.10]
        End If
    End If

    If [NEWHUD.X732] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.11] > [#CX.BASELINE.70] Then
            [CX.BASELINE.70] = [#CX.CURRENTAMT.800.11]
        End If
    End If

    If [NEWHUD.X1235] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.12] > [#CX.BASELINE.71] Then
            [CX.BASELINE.71] = [#CX.CURRENTAMT.800.12]
        End If
    End If

    If [NEWHUD.X1243] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.13] > [#CX.BASELINE.72] Then
            [CX.BASELINE.72] = [#CX.CURRENTAMT.800.13]
        End If
    End If

    If [NEWHUD.X1251] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.14] > [#CX.BASELINE.73] Then
            [CX.BASELINE.73] = [#CX.CURRENTAMT.800.14]
        End If
    End If

    If [NEWHUD.X1259] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.15] > [#CX.BASELINE.74] Then
            [CX.BASELINE.74] = [#CX.CURRENTAMT.800.15]
        End If
    End If

    If [NEWHUD.X1267] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.16] > [#CX.BASELINE.75] Then
            [CX.BASELINE.75] = [#CX.CURRENTAMT.800.16]
        End If
    End If

    If [NEWHUD.X1275] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.17] > [#CX.BASELINE.76] Then
            [CX.BASELINE.76] = [#CX.CURRENTAMT.800.17]
        End If
    End If

    If [NEWHUD.X1283] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.18] > [#CX.BASELINE.77] Then
            [CX.BASELINE.77] = [#CX.CURRENTAMT.800.18]
        End If
    End If

    If [NEWHUD2.X7] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.19] > [#CX.BASELINE.81] Then
            [CX.BASELINE.81] = [#CX.CURRENTAMT.800.19]
        End If
    End If

    If [NEWHUD.X126] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.24] > [#CX.BASELINE.86] Then
            [CX.BASELINE.86] = [#CX.CURRENTAMT.800.24]
        End If
    End If

    If [NEWHUD.X127] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.25] > [#CX.BASELINE.87] Then
            [CX.BASELINE.87] = [#CX.CURRENTAMT.800.25]
        End If
    End If

    If [NEWHUD.X128] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.26] > [#CX.BASELINE.88] Then
            [CX.BASELINE.88] = [#CX.CURRENTAMT.800.26]
        End If
    End If

    If [NEWHUD.X129] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.27] > [#CX.BASELINE.89] Then
            [CX.BASELINE.89] = [#CX.CURRENTAMT.800.27]
        End If
    End If

    If [NEWHUD.X130] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.28] > [#CX.BASELINE.90] Then
            [CX.BASELINE.90] = [#CX.CURRENTAMT.800.28]
        End If
    End If

    If [369] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.29] > [#CX.BASELINE.91] Then
            [CX.BASELINE.91] = [#CX.CURRENTAMT.800.29]
        End If
    End If

    If [371] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.30] > [#CX.BASELINE.92] Then
            [CX.BASELINE.92] = [#CX.CURRENTAMT.800.30]
        End If
    End If

    If [348] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.31] > [#CX.BASELINE.93] Then
            [CX.BASELINE.93] = [#CX.CURRENTAMT.800.31]
        End If
    End If

    If [931] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.32] > [#CX.BASELINE.94] Then
            [CX.BASELINE.94] = [#CX.CURRENTAMT.800.32]
        End If
    End If

    If [1390] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.33] > [#CX.BASELINE.95] Then
            [CX.BASELINE.95] = [#CX.CURRENTAMT.800.33]
        End If
    End If

    If [NEWHUD.X1291] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.34] > [#CX.BASELINE.96] Then
            [CX.BASELINE.96] = [#CX.CURRENTAMT.800.34]
        End If
    End If

    If [NEWHUD.X1299] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.35] > [#CX.BASELINE.97] Then
            [CX.BASELINE.97] = [#CX.CURRENTAMT.800.35]
        End If
    End If

    If [NEWHUD.X1307] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.36] > [#CX.BASELINE.98] Then
            [CX.BASELINE.98] = [#CX.CURRENTAMT.800.36]
        End If
    End If

    If [NEWHUD.X1315] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.37] > [#CX.BASELINE.99] Then
            [CX.BASELINE.99] = [#CX.CURRENTAMT.800.37]
        End If
    End If

    If [NEWHUD.X1323] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.38] > [#CX.BASELINE.100] Then
            [CX.BASELINE.100] = [#CX.CURRENTAMT.800.38]
        End If
    End If

    If [NEWHUD.X1331] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.39] > [#CX.BASELINE.101] Then
            [CX.BASELINE.101] = [#CX.CURRENTAMT.800.39]
        End If
    End If

    If [NEWHUD.X1339] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.40] > [#CX.BASELINE.102] Then
            [CX.BASELINE.102] = [#CX.CURRENTAMT.800.40]
        End If
    End If

    If [NEWHUD.X1347] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.41] > [#CX.BASELINE.103] Then
            [CX.BASELINE.103] = [#CX.CURRENTAMT.800.41]
        End If
    End If

    If [NEWHUD.X1355] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.42] > [#CX.BASELINE.104] Then
            [CX.BASELINE.104] = [#CX.CURRENTAMT.800.42]
        End If
    End If

    If [NEWHUD.X1363] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.43] > [#CX.BASELINE.105] Then
            [CX.BASELINE.105] = [#CX.CURRENTAMT.800.43]
        End If
    End If

    If [NEWHUD.X1371] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.44] > [#CX.BASELINE.106] Then
            [CX.BASELINE.106] = [#CX.CURRENTAMT.800.44]
        End If
    End If

    If [NEWHUD.X1379] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.45] > [#CX.BASELINE.107] Then
            [CX.BASELINE.107] = [#CX.CURRENTAMT.800.45]
        End If
    End If

    If [NEWHUD.X1387] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.46] > [#CX.BASELINE.108] Then
            [CX.BASELINE.108] = [#CX.CURRENTAMT.800.46]
        End If
    End If

    If [NEWHUD.X1395] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.47] > [#CX.BASELINE.109] Then
            [CX.BASELINE.109] = [#CX.CURRENTAMT.800.47]
        End If
    End If

    If [NEWHUD.X1403] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.48] > [#CX.BASELINE.110] Then
            [CX.BASELINE.110] = [#CX.CURRENTAMT.800.48]
        End If
    End If

    If [NEWHUD.X1411] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.49] > [#CX.BASELINE.111] Then
            [CX.BASELINE.111] = [#CX.CURRENTAMT.800.49]
        End If
    End If

    If [410] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.50] > [#CX.BASELINE.112] Then
            [CX.BASELINE.112] = [#CX.CURRENTAMT.800.50]
        End If
    End If

    If [NEWHUD.X656] = "CEMA NY" Then
        If [#CX.CURRENTAMT.800.51] > [#CX.BASELINE.113] Then
            [CX.BASELINE.113] = [#CX.CURRENTAMT.800.51]
        End If
    End If

End If

'UFMIP change
If [CX.COC.DUPLICATE].Contains("Loan Type") Or [CX.COC.DUPLICATE].Contains("Loan Type, Term, or Program Change") Or ([CX.COC.DUPLICATE].Contains("Loan Amount Change") And [#969] > [#CX.BASELINE.201]) Then
    [CX.BASELINE.201] = [#969]
End If

'Update Broker Fees/Comp with Loan Amount Increase on locked loans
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