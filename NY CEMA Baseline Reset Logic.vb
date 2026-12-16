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