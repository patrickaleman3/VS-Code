IgnoreValidationErrors

Dim HighWage As Decimal = Max([#910#1],[#911#1],[#910#2],[#911#2],[#910#3],[#911#3],[#910#4],[#911#4],[#910#5],[#911#5],[#910#6],[#911#6])
Dim FICO As Integer = -1
Dim result


If [#910#1] = HighWage Then
    FICO = [#CX.PAIR1.BORROWER.FICO]
    result = "PAIR1.BORROWER"
End If

If [#911#1] = HighWage Then
    If [#CX.PAIR1.COBORROWER.FICO] > FICO Then
        result = "PAIR1.COBORROWER"
        FICO = [#CX.PAIR1.COBORROWER.FICO]
    End If
End If

If [#910#2] = HighWage Then
    If [#CX.PAIR2.BORROWER.FICO] > FICO Then
        result = "PAIR2.BORROWER"
        FICO = [#CX.PAIR2.BORROWER.FICO]
    End If
End If

If [#911#2] = HighWage Then
    If [#CX.PAIR2.COBORROWER.FICO] > FICO Then
        result = "PAIR2.COBORROWER"
        FICO = [#CX.PAIR2.COBORROWER.FICO]
    End If
End If

If [#910#3] = HighWage Then
    If [#CX.PAIR3.BORROWER.FICO] > FICO Then
        result = "PAIR3.BORROWER"
        FICO = [#CX.PAIR3.BORROWER.FICO]
    End If
End If

If [#911#3] = HighWage Then
    If [#CX.PAIR3.COBORROWER.FICO] > FICO Then
        result = "PAIR3.COBORROWER"
        FICO = [#CX.PAIR3.COBORROWER.FICO]
    End If
End If

If [#910#4] = HighWage Then
    If [#CX.PAIR4.BORROWER.FICO] > FICO Then
        result = "PAIR4.BORROWER"
        FICO = [#CX.PAIR4.BORROWER.FICO]
    End If
End If

If [#911#4] = HighWage Then
    If [#CX.PAIR4.COBORROWER.FICO] > FICO Then
        result = "PAIR4.COBORROWER"
        FICO = [#CX.PAIR4.COBORROWER.FICO]
    End If
End If

If [#910#5] = HighWage Then
    If [#CX.PAIR5.BORROWER.FICO] > FICO Then
        result = "PAIR5.BORROWER"
        FICO = [#CX.PAIR5.BORROWER.FICO]
    End If
End If

If [#911#5] = HighWage Then
    If [#CX.PAIR5.COBORROWER.FICO] > FICO Then
        result = "PAIR5.COBORROWER"
        FICO = [#CX.PAIR5.COBORROWER.FICO]
    End If
End If

If [#910#6] = HighWage Then
    If [#CX.PAIR6.BORROWER.FICO] > FICO Then
        result = "PAIR6.BORROWER"
        FICO = [#CX.PAIR6.BORROWER.FICO]
    End If
End If

If [#911#6] = HighWage Then
    If [#CX.PAIR6.COBORROWER.FICO] > FICO Then
        result = "PAIR6.COBORROWER"
        FICO = [#CX.PAIR6.COBORROWER.FICO]
    End If
End If

[CX.HIGHEST.WAGE.EARNER] = result