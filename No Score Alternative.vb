Dim highWageEarner = [CX.HIGHEST.WAGE.EARNER]
Dim Message
Dim Ineligible
Dim IneligibleCredit

If highWageEarner <> "" Then
    Dim whichPair = GetChar(highWageEarner,5)
    Dim whichBorr = GetChar(highWageEarner,7)
    Dim score1 As Integer
    Dim score2 As Integer
    Dim score3 As Integer
    
    If whichBorr = "B" Then
        score1 = Fields("#67#" & whichPair.ToString)
        score2 = Fields("#1414#" & whichPair.ToString)
        score3 = Fields("#1450#" & whichPair.ToString)
    Else If whichBorr = "C" Then
        score1 = Fields("#60#" & whichPair.ToString)
        score2 = Fields("#1415#" & whichPair.ToString)
        score3 = Fields("#1452#" & whichPair.ToString)
    End If
    
    If Max(score1,score2,score3) = Sum(score1,score2,score3) Or (([4000]<>"" And [#CX.PAIR1.BORROWER.FICO]=0) Or ([4004]<>"" And [#CX.PAIR1.COBORROWER.FICO]=0) Or _
        ([4000#2]<>"" And [#CX.PAIR2.BORROWER.FICO]=0) Or ([4004#2]<>"" And [#CX.PAIR2.COBORROWER.FICO]=0) Or _
        ([4000#3]<>"" And [#CX.PAIR3.BORROWER.FICO]=0) Or ([4004#3]<>"" And [#CX.PAIR3.COBORROWER.FICO]=0) Or _
        ([4000#4]<>"" And [#CX.PAIR4.BORROWER.FICO]=0) Or ([4004#4]<>"" And [#CX.PAIR4.COBORROWER.FICO]=0) Or _
        ([4000#5]<>"" And [#CX.PAIR5.BORROWER.FICO]=0) Or ([4004#5]<>"" And [#CX.PAIR5.COBORROWER.FICO]=0) Or _
        ([4000#6]<>"" And [#CX.PAIR6.BORROWER.FICO]=0) Or ([4004#6]<>"" And [#CX.PAIR6.COBORROWER.FICO]=0)) Then
        Message = Message & "Message: No Score Alternative guidelines must be met: 24-month housing rating required, Full Doc income only, and no 0x60 or greater lates, new collections, or new charge-offs in the past 24 months" & CHR(13)
        
        If Sum([2559],[2560],[2561]) > 0 Then
            Ineligible = Ineligible & "Ineligible Credit: Mortgage lates do not comply with No Score Alternative requirements of 0x60x12." & CHR(13)
            IneligibleCredit = IneligibleCredit + 1
        End If
        
        If [CX.MUS.UNVERIF.HOUSING]="Y" Or [CX.RENTFREE]="Yes-w/Other" Then
            Ineligible = Ineligible & "Ineligible Credit: No Score Alternative does not permit Unverified Housing or Rent Free." & CHR(13)
            IneligibleCredit = IneligibleCredit + 1            
        End If
        
        If [CX.MUS.INCTYPE]<>"" Then
            Ineligible = Ineligible & "Ineligible Credit: Alt Doc income types are not permitted under the No Score Alternative guidelines." & CHR(13)
            IneligibleCredit = IneligibleCredit + 1            
        End If
        
        If Convert.ToDouble([#1484])<550 Then
            Ineligible = Ineligible & "Ineligible Credit: No Score Alternative does not permit only one fico < 550." & CHR(13)
            IneligibleCredit = IneligibleCredit + 1            
        End If
        
        If ([4004]<>"" And Convert.ToDouble([#1502])<500) Or _
            ([4000#2]<>"" And Convert.ToDouble([#1484#2])<500) Or ([4004#2]<>"" And Convert.ToDouble([#1502#2])<500) Or _
            ([4000#3]<>"" And Convert.ToDouble([#1484#3])<500) Or ([4004#3]<>"" And Convert.ToDouble([#1502#3])<500) Or _
            ([4000#4]<>"" And Convert.ToDouble([#1484#4])<500) Or ([4004#4]<>"" And Convert.ToDouble([#1502#4])<500) Or _
            ([4000#5]<>"" And Convert.ToDouble([#1484#5])<500) Or ([4004#5]<>"" And Convert.ToDouble([#1502#5])<500) Or _
            ([4000#6]<>"" And Convert.ToDouble([#1484#6])<500) Or ([4004#6]<>"" And Convert.ToDouble([#1502#6])<500) Then
            Ineligible = Ineligible & "Ineligible Credit: No Score Alternative does not permit fico < 500." & CHR(13)
            IneligibleCredit = IneligibleCredit + 1            
        End If

        If MaxLTV > 65 Then
            [PREQUAL.X209] = 65
        End If

        [CX.CREDITSCORENOTUSED] = "Y"
        
    End If
End If

[CX.MUS.RESULTS] = Ineligible
