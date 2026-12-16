IgnoreValidationErrors
' This functionality will automatically move loan folders based on loan progression/field data
' Previous layout was inefficient and ineffective, with various errors, current structure encourages
' - not setting CX.LOAN.FOLDER.MOVE unless a move is necessary, should speed up loan Save time when movement isn't needed
' - ensuring the logical structure only results in ONE valid move result, not potentially having multiple valid results overriding one another
' - MLD-9991 PJA - Update made to logic per requirements; the final result will trigger a Workflow Rule to run and update the Loan Folder, if applicable

'define folderMove for only one final loan folder movement operation after all logic has been evaluated
Dim folderMove As String = ""

'repeatedly used field values stored for fewer database calls (performance improvement)
Dim loanStatus = [1393]
Dim loanChannel = [2626]
Dim tpoSubmitDt As DateTime = [@TPO.X4]
Dim appDate As DateTime = [@3142]
Dim purpose = [19]

'define list of folders that will no longer be automatically moved - "final destination folders"
'removed "Adverse" because of scenario where loans sometimes get un-adversed
Dim finalDestFolders As String() = New String() {"Employee Loans", "Training", "Completed", "Expired Inquiry-Lead", "Active in DataTrac", "Adversed in DataTrac", _
"Completed in DataTrac", "Broker Submissions Rejected", "Completed – To Archive", "Correspondent Completed", "Correspondent Not Purchased", "Incomplete Applications", "My Pipeline"}
Dim currentFolder As String = [CX.LOAN.FOLDER.CURRENT]
Dim moveEligible As Boolean = Array.IndexOf(finalDestFolders, currentFolder) = -1

'if loan is not in finalDestFolders list, movement is eligible and logic should be run
If moveEligible Then
    'logic for movement to final destination folders
    If [CX.EMPLOYEELOAN] = "Y" Then
        folderMove = "Employee Loans"
    Else If Not (loanStatus = "" Or loanStatus = "Loan Originated" Or loanStatus = "Loan purchased by your institution") Then
        folderMove = "Adverse"
    Else If [MS.STATUS] = "Completed" Then
        folderMove = "Completed"
    Else If [CX.ASSUMPTION] = "Y" Then
        If [CX.PROSPECT.MOVE] = "X" And appDate = DateTime.MinValue Then
            folderMove = "Expired Inquiry-Lead"
        Else
            folderMove = "Assumptions"
        End If
    Else If currentFolder = "Prospects" And appDate = DateTime.MinValue And _
        ([CX.PROSPECT.MOVE] = "X" Or _
        (loanChannel.Contains("Retail") And (currentFolder <> "Active" And currentFolder <> "Active PreApproval") _
        And (purpose = "NoCash-Out Refinance" Or purpose = "Cash-Out Refinance") _
        And Date.Today >= DateAdd("d", 15, [@MS.START])) Or _
        (loanChannel.Contains("Retail") And (currentFolder <> "Active" And currentFolder <> "Active PreApproval") _
        And purpose = "Purchase" _
        And Date.Today >= DateAdd("d", 120, [@MS.START]))) Then
        folderMove = "Expired Inquiry-Lead"
        'Channel Specific movement
    Else
        'Retail and Wholesale Pre-Approval specific movement
        If (loanChannel.Contains("Wholesale") Or loanChannel.Contains("Retail")) And [HMDA.X12] = "Preapproval was requested" Then
            If [CX.PREAPPROVAL.PROPSELECTED] <> "Y" And appDate <> DateTime.MinValue Then
                folderMove = "Active PreApproval"
            Else If appDate <> DateTime.MinValue And [CX.PREAPPROVAL.PROPSELECTED] = "Y" Then
                folderMove = "Active"
            End If
            'Wholesale specific movement
        Else If loanChannel.Contains("Wholesale") Then
            If [@CX.DATE.SUBMISSION.REJECT] <> DateTime.MinValue Then
                folderMove = "Broker Submissions Rejected"
            Else If tpoSubmitDt = DateTime.MinValue Then
                folderMove = "Broker Pre-Submission"
            Else If tpoSubmitDt <> DateTime.MinValue Then
                folderMove = "Active"
            End If
            'Correspondent specific movement
        Else If loanChannel = "Correspondent" Then
            If tpoSubmitDt <> DateTime.MinValue Then
                folderMove = "Active"
            End If
        Else
            If appDate <> DateTime.MinValue Then
                folderMove = "Active"
            End If
        End If
    End If
End If

'[CX.LOAN.FOLDER.MOVE] = folderMove

If folderMove <> "" And (folderMove <> currentFolder) Then
    [CX.LOANFOLDER.CALC] = folderMove
End If
