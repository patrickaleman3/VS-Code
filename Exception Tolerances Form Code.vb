'Require Approved Comp Factors or Denial Reason
If GF("CX.UWEXCEPTCREDITDECISION") = "Approved" And GF("CX.UWEXCEPTCOMP1") = "" And GF("Log.MS.Date.Funding") = "" Then
    Macro.Alert("At least 1 Approval Compensating Factor required for Approval of UW Exception.")
    Macro.SetField("CX.UWEXCEPTCREDITDECISION", "")
    Macro.SetField("CX.UWEXCEPTCREDITAUTHBY", "")
    Macro.SetField("CX.UWEXCEPTCREDITAUTHDT", "")
ElseIf GF("CX.UWEXCEPTCREDITDECISION") = "Declined" And GF("CX.UWEXCEPTDENIAL") = "" Then
    Macro.Alert("Denial Reason required for Decline of UW Exception.")
    Macro.SetField("CX.UWEXCEPTCREDITDECISION", "")
    Macro.SetField("CX.UWEXCEPTCREDITAUTHBY", "")
    Macro.SetField("CX.UWEXCEPTCREDITAUTHDT", "")
ElseIf GF("CX.UWEXCEPTCREDITDECISION") = "Declined" Or GF("CX.UWEXCEPTCREDITDECISION") = "Pending" Then
    'Set Snapshot to blank if Declined or Pending
    Macro.SetField("CX.UWX.SNAP.FICO", "")
    Macro.SetField("CX.UWX.SNAP.LOANAMOUNT", "")
    Macro.SetField("CX.UWX.SNAP.LTV", "")
    Macro.SetField("CX.UWX.SNAP.CLTV", "")
    Macro.SetField("CX.UWX.SNAP.DTI", "")
    Macro.SetField("CX.UWX.SNAP.RESERVES", "")
    Macro.SetField("CX.UWX.SNAP.RESIDUALINCOME", "")
    Macro.SetField("CX.UWX.SNAP.TRADELINES", "")
    Macro.SetField("CX.UWX.SNAP.DSR", "")
ElseIf GF("CX.UWEXCEPTCREDITDECISION") = "Approved" And GF("CX.UWEXCEPTCCM") = "" And GF("1401").StartsWith("N") And GF("Log.MS.Date.Funding") = "" And GF("CX.UWEXCEPTCREDIT1") <> "Loan Amount" And GF("CX.UWEXCEPTCREDIT1") <> "Residual Income" And GF("CX.UWEXCEPTCREDIT1") <> "Reserve Months" And GF("CX.UWEXCEPTCREDIT1") <> "Reserves from Cash Out" Then
    'For Non-Prime loans, credit exceptions only valid for Loan Amount, Residual Income, and Reserves
    Macro.Alert("Non-Prime Credit Exception Type must be indicated and can only be applied to Reserves, Residual Income, or Loan Amount exception types.")
    Macro.SetField("CX.UWEXCEPTCREDITDECISION", "")
    Macro.SetField("CX.UWEXCEPTCREDITAUTHBY", "")
    Macro.SetField("CX.UWEXCEPTCREDITAUTHDT", "")
ElseIf Macro.Eval("[CX.UWEXCEPTCREDITDECISION] = ""Approved"" And isempty([CX.UWEXCEPTCREDIT1])") Then
    Macro.Alert("Credit Exception Type must be indicated prior to Approval.")
    Macro.SetField("CX.UWEXCEPTCREDITDECISION", "")
    Macro.SetField("CX.UWEXCEPTCREDITAUTHBY", "")
    Macro.SetField("CX.UWEXCEPTCREDITAUTHDT", "")
Else
    'MLD-3707 / MLD-2965 Jean 12/30/19
    If GF("CX.UWEXCEPTCREDITDECISION") = "Approved" Then
        Macro.SetFieldEval("CX.UWEXCEPTCREDITAUTHBY", "Username")
        Macro.SetFieldEval("CX.UWEXCEPTCREDITAUTHDT", "Today")

        'Always copy current loan data to snapshot fields when a credit exception is approved
        Macro.CopyField("VASUMM.X23", "CX.UWX.SNAP.FICO")
        Macro.CopyField("2", "CX.UWX.SNAP.LOANAMOUNT")
        Macro.CopyField("353", "CX.UWX.SNAP.LTV")
        Macro.CopyField("976", "CX.UWX.SNAP.CLTV")
        Macro.CopyField("742", "CX.UWX.SNAP.DTI")
        Macro.CopyField("1548", "CX.UWX.SNAP.RESERVES")
        Macro.CopyField("1325", "CX.UWX.SNAP.RESIDUALINCOME")
        Macro.CopyField("2564", "CX.UWX.SNAP.TRADELINES")
        Macro.CopyField("CX.MUS.DSR", "CX.UWX.SNAP.DSR")

    ElseIf GF("CX.UWEXCEPTCREDITDECISION") = "Declined" Then
        Macro.SetFieldEval("CX.UWEXCEPTCREDITAUTHBY", "Username")
        Macro.SetFieldEval("CX.UWEXCEPTCREDITAUTHDT", "Today")
    End If
End If

'Reserves - CCM Approval needed to approve credit decision on reserves
If GF("CX.UWEXCEPTCREDITDECISION") = "Approved" And GF("CX.UWEXCEPTCCM") = "//" And ((GF("CX.UWEXCEPTCREDIT1") = "Reserve Months" Or GF("CX.UWEXCEPTCREDIT1") = "Reserves from Cash Out" Or GF("CX.UWEXCEPTCREDIT1") = "Residency") Or _
    (GF("CX.UWEXCEPTCREDIT2") = "Reserve Months" Or GF("CX.UWEXCEPTCREDIT2") = "Reserves from Cash Out" Or GF("CX.UWEXCEPTCREDIT2") = "Residency")) Then
    Macro.Alert("Prior to approving the exception of reserves, CCM approval is required.")
    Macro.SetField("CX.UWEXCEPTCREDITDECISION", "")
    Macro.SetField("CX.UWEXCEPTCREDITAUTHBY", "")
    Macro.SetField("CX.UWEXCEPTCREDITAUTHDT", "")
ElseIf GF("CX.UWEXCEPTCREDITDECISION") = "Approved" And GF("CX.UWEXCEPTCCM") <> "//" And ((GF("CX.UWEXCEPTCREDIT1") = "Reserve Months" Or GF("CX.UWEXCEPTCREDIT1") = "Reserves from Cash Out" Or GF("CX.UWEXCEPTCREDIT1") = "Residency") Or _
    (GF("CX.UWEXCEPTCREDIT2") = "Reserve Months" Or GF("CX.UWEXCEPTCREDIT2") = "Reserves from Cash Out" Or GF("CX.UWEXCEPTCREDIT2") = "Residency")) Then
    Macro.SetFieldEval("CX.UWEXCEPTCREDITAUTHBY", "Username")
    Macro.SetFieldEval("CX.UWEXCEPTCREDITAUTHDT", "Today")
End If

'Pending to still set Status Date
If GF("CX.UWEXCEPTCREDITDECISION") = "Pending" Then
    Macro.SetFieldEval("CX.UWCREDITPENDING", "Today")
ElseIf GF("CX.UWEXCEPTCREDITDECISION") = "" Then
    Macro.SetField("CX.UWCREDITPENDING", "")
End If