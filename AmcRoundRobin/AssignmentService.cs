// AssignmentService.cs
// The decision logic for ONE loan. Both the webhook and the sweep call ProcessLoanAsync.
// It is safe to call repeatedly for the same loan: if there is nothing to do, it does nothing.

using Microsoft.Extensions.Logging;

namespace AmcRoundRobin;

/// <summary>
/// Core logic for ONE loan. Safe to call repeatedly.
/// The field triggers own every fixed-AMC case (and clear CX.AMC.COMPANY for ROUND ROBIN loans).
/// This service ONLY fills CX.AMC.COMPANY when the rule is ROUND ROBIN and the company is blank.
/// It never clears or overwrites anything.
/// </summary>
public class AssignmentService
{
    private readonly EncompassClient _encompass; // talks to Encompass
    private readonly RotationStore _store;       // holds the rotation list and pointer
    private readonly ILogger<AssignmentService> _log;

    public AssignmentService(EncompassClient encompass, RotationStore store, ILogger<AssignmentService> log)
    {
        _encompass = encompass; _store = store; _log = log;
    }

    public async Task ProcessLoanAsync(string loanId)
    {
        // Step 1: read the three fields that decide what to do.
        var f = await _encompass.ReadFieldsAsync(loanId, Fields.Rule, Fields.Company, Fields.AppraisalOrdered);
        var rule = f.GetValueOrDefault(Fields.Rule, "").Trim();
        var current = f.GetValueOrDefault(Fields.Company, "").Trim();
        var ordered = f.GetValueOrDefault(Fields.AppraisalOrdered, "").Trim();

        // Step 2: not a round-robin loan? The Encompass triggers handle it. Do nothing.
        if (!rule.Equals(Fields.RoundRobinToken, StringComparison.OrdinalIgnoreCase))
        {
            _log.LogInformation("Loan {LoanId}: rule is '{Rule}', not round robin. Ignored (triggers own this case).", loanId, rule);
            return;
        }

        // Step 3: appraisal already ordered (field 2352 filled)? Leave the loan alone.
        if (ordered.Length > 0)
        {
            _log.LogInformation("Loan {LoanId}: appraisal already ordered ({Field} not empty). Ignored.", loanId, Fields.AppraisalOrdered);
            return;
        }

        // Step 4: company already filled? Nothing to do. This also stops an endless loop,
        // because our own update triggers another webhook that lands here.
        if (current.Length > 0)
        {
            _log.LogInformation("Loan {LoanId}: already has '{Value}'. Nothing to do.", loanId, current);
            return;
        }

        // Step 5: get this loan's AMC. A loan that was assigned before gets the same AMC back;
        // a new loan gets the next AMC in the strict rotation.
        var amc = await _store.GetOrAssignAsync(loanId);

        // Step 6: write it to CX.AMC.COMPANY in Encompass.
        await _encompass.SetCustomFieldAsync(loanId, Fields.Company, amc);
        _log.LogInformation("Loan {LoanId}: {Field} set to '{Amc}'.", loanId, Fields.Company, amc);
    }
}
