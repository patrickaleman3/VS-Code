IgnoreValidationErrors

'Calculate FICO score based on primary (Highest) wage earner -- just evaluated first 6 borrower pairs
Dim HighWage as Decimal
Dim FICO as Integer

'Find max income for each borrower pair for both borr and coborr
HighWage = Max([#910#1],[#911#1],[#910#2],[#911#2],[#910#3],[#911#3],[#910#4],[#911#4],[#910#5],[#911#5],[#910#6],[#911#6])

'Match the highest wage against all the borrower/coborrower incomes and pick the corresponding score
FICO = Pick(Match(HighWage,[#910#1],[#911#1],[#910#2],[#911#2],[#910#3],[#911#3],[#910#4],[#911#4],[#910#5],[#911#5],[#910#6],[#911#6]),[CX.PAIR1.BORROWER.FICO], [CX.PAIR1.COBORROWER.FICO], _
    [CX.PAIR2.BORROWER.FICO], [CX.PAIR2.COBORROWER.FICO], [CX.PAIR3.BORROWER.FICO], [CX.PAIR3.COBORROWER.FICO], [CX.PAIR4.BORROWER.FICO], [CX.PAIR4.COBORROWER.FICO], [CX.PAIR5.BORROWER.FICO], _
    [CX.PAIR5.COBORROWER.FICO], [CX.PAIR6.BORROWER.FICO], [CX.PAIR6.COBORROWER.FICO])
[VASUMM.X23] = FICO
