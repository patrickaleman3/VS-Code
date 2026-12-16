# AMC Round Robin (Azure Function, C# / .NET 8 isolated)

Fills `CX.AMC.COMPANY` with a **strict round robin** for loans whose `CX.AMC.RULE` is `ROUND ROBIN`. Every other case is handled instantly by the Encompass field triggers, with no Azure dependency.

```
Trigger 1 -> CX.AMC.RULE    = "ROUND ROBIN" or ""
Trigger 2 -> CX.AMC.COMPANY = fixed AMC name, or "" (VA, no match, or ROUND ROBIN loan)
Both triggers stop (keep current value) when [2352] is not empty (appraisal ordered).

Webhook (any loan update) -> Azure Function
   rule is not ROUND ROBIN      : ignored
   [2352] not empty             : ignored
   company already filled       : ignored
   otherwise                    : COMPANY = next AMC (Table Storage, atomic; same AMC if the loan was assigned before)
Timer (every 15 min) -> sweep finds ROUND ROBIN loans with empty COMPANY and empty [2352]
```

The service never clears or overwrites a value.

## Files
- `../AMC_Company_Trigger.txt` – both trigger calculations
- `Functions.cs` – webhook endpoint + 15-minute sweep timer
- `AssignmentService.cs` – per-loan logic (idempotent)
- `RotationStore.cs` – Azure Table Storage rotation (pointer + per-loan claim in one transaction)
- `EncompassClient.cs` – OAuth token, Field Reader, loan PATCH, pipeline query
- `local.settings.sample.json` – copy to `local.settings.json` and fill in

See the runbook artifact for the full step-by-step setup. Key points:
- Subscribe the webhook to **any loan update**. Do NOT filter on `CX.AMC.RULE` only: when trigger 2 clears the company on a loan whose rule already reads ROUND ROBIN, only the company changes.
- To add/remove/pause an AMC, edit the `amc:<name>` rows in the `AmcRotation` table (`Order`, `Active`). Keep the names identical to the exact output strings.
- A loan keeps the AMC it was first given (claim row `loan:<guid>`), even if its state changes and changes back before the appraisal is ordered.

## Verify before go-live (not tested against a live tenant)
- `dotnet build` succeeds (package versions in the `.csproj` may need bumping).
- Token request, webhook payload/signature (`Elli-Signature`), loan PATCH body for custom fields, and the pipeline filter (`isEmpty`).
- Triggers can read their own target field (the "keep current value" lines) and [2352] is empty until the appraisal is ordered.
- Test several loans and confirm the order across at least two full rotations.
