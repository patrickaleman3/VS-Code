// Functions.cs
// The two entry points Azure runs:
//   1. EncompassWebhook - Encompass calls this every time a loan is updated.
//   2. UnassignedSweep  - a timer that catches any loans the webhook missed.
// Both hand the real work to AssignmentService.

using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Http;
using Microsoft.Extensions.Logging;

namespace AmcRoundRobin;

public class Functions
{
    private readonly AssignmentService _assign;
    private readonly EncompassClient _encompass;
    private readonly ILogger<Functions> _log;

    // Azure supplies these objects automatically (see Program.cs).
    public Functions(AssignmentService assign, EncompassClient encompass, ILogger<Functions> log)
    {
        _assign = assign; _encompass = encompass; _log = log;
    }

    /// <summary>Encompass webhook endpoint (loan "update" events).</summary>
    [Function("EncompassWebhook")]
    public async Task<HttpResponseData> Webhook([HttpTrigger(AuthorizationLevel.Function, "post")] HttpRequestData req)
    {
        // Read the raw message body. We need the exact text to check the signature.
        var body = await new StreamReader(req.Body).ReadToEndAsync();

        // Reject anything that was not signed by Encompass with our shared key.
        if (!SignatureValid(req, body))
        {
            _log.LogWarning("Webhook rejected: bad signature.");
            return req.CreateResponse(System.Net.HttpStatusCode.Unauthorized);
        }

        try
        {
            // The webhook message tells us which loan changed: meta.resourceId is the loan GUID.
            using var doc = JsonDocument.Parse(body);
            var meta = doc.RootElement.GetProperty("meta");
            var loanId = meta.GetProperty("resourceId").GetString();

            // Do the actual work (read the loan, decide, maybe assign an AMC).
            if (!string.IsNullOrEmpty(loanId))
                await _assign.ProcessLoanAsync(loanId);
        }
        catch (Exception ex)
        {
            _log.LogError(ex, "Webhook processing failed.");
            // A 500 tells Encompass to retry later. The sweep below is the second safety net.
            return req.CreateResponse(System.Net.HttpStatusCode.InternalServerError);
        }

        // 200 = "got it". Encompass will not resend this event.
        return req.CreateResponse(System.Net.HttpStatusCode.OK);
    }

    /// <summary>Backstop: picks up any ROUND ROBIN loans the webhook missed.</summary>
    [Function("UnassignedSweep")]
    // The schedule comes from the Rotation__SweepSchedule setting (default every 15 minutes).
    public async Task Sweep([TimerTrigger("%Rotation__SweepSchedule%")] TimerInfo timer)
    {
        // Ask Encompass for loans that are ROUND ROBIN, have no company yet, and no appraisal ordered.
        var ids = await _encompass.FindUnassignedRoundRobinLoansAsync();
        _log.LogInformation("Sweep found {Count} unassigned round-robin loan(s).", ids.Count);

        foreach (var id in ids)
        {
            // One bad loan must not stop the rest, so catch and log each failure separately.
            try { await _assign.ProcessLoanAsync(id); }
            catch (Exception ex) { _log.LogError(ex, "Sweep failed for loan {LoanId}", id); }
        }
    }

    // Encompass signs the raw body with HMAC-SHA256 using the subscription's signing key
    // (Elli-Signature header, Base64). We recompute the signature and compare.
    private static bool SignatureValid(HttpRequestData req, string body)
    {
        var key = Settings.WebhookSigningKey;
        if (string.IsNullOrEmpty(key)) return true; // not configured: skip (set the key in production)
        if (!req.Headers.TryGetValues("Elli-Signature", out var values)) return false; // header missing

        using var hmac = new HMACSHA256(Encoding.UTF8.GetBytes(key));
        var expected = Convert.ToBase64String(hmac.ComputeHash(Encoding.UTF8.GetBytes(body)));

        // FixedTimeEquals compares without leaking timing information (a standard security practice).
        return CryptographicOperations.FixedTimeEquals(Encoding.UTF8.GetBytes(expected), Encoding.UTF8.GetBytes(values.First()));
    }
}
