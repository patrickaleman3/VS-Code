// EncompassClient.cs
// Everything that talks to the Encompass API (Developer Connect): sign in, read fields,
// write a field, and search for loans. The rest of the code never builds HTTP requests itself.

using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;

namespace AmcRoundRobin;

/// <summary>Minimal Encompass Developer Connect client (token, read fields, write field, pipeline query).</summary>
public class EncompassClient
{
    private readonly HttpClient _http;
    private string? _token;                                // the current access token (reused until it expires)
    private DateTime _tokenExpiresUtc = DateTime.MinValue;
    private readonly SemaphoreSlim _tokenLock = new(1, 1); // stops two calls from requesting a token at once

    public EncompassClient(HttpClient http) => _http = http;

    // Returns a valid access token, requesting a new one only when the old one is about to expire.
    private async Task<string> GetTokenAsync()
    {
        if (_token is not null && DateTime.UtcNow < _tokenExpiresUtc) return _token;
        await _tokenLock.WaitAsync();
        try
        {
            if (_token is not null && DateTime.UtcNow < _tokenExpiresUtc) return _token;

            // Sign in with the API client (ID + secret) and the Encompass API user.
            var req = new HttpRequestMessage(HttpMethod.Post, $"{Settings.BaseUrl}/oauth2/v1/token");
            req.Headers.Authorization = new AuthenticationHeaderValue("Basic",
                Convert.ToBase64String(Encoding.UTF8.GetBytes($"{Settings.ClientId}:{Settings.ClientSecret}")));
            req.Content = new FormUrlEncodedContent(new Dictionary<string, string>
            {
                ["grant_type"] = "password",
                ["username"] = $"{Settings.ApiUserName}@encompass:{Settings.InstanceId}", // user@encompass:instance
                ["password"] = Settings.ApiUserPassword,
                ["scope"] = "lp"
            });
            var resp = await _http.SendAsync(req);
            var body = await resp.Content.ReadAsStringAsync();
            resp.EnsureSuccessStatusCode(); // throws if sign-in failed

            using var doc = JsonDocument.Parse(body);
            _token = doc.RootElement.GetProperty("access_token").GetString();
            var seconds = doc.RootElement.TryGetProperty("expires_in", out var ei) && ei.TryGetInt32(out var s) ? s : 1800;
            _tokenExpiresUtc = DateTime.UtcNow.AddSeconds(Math.Max(60, seconds - 120)); // renew 2 minutes early
            return _token!;
        }
        finally { _tokenLock.Release(); }
    }

    // Sends one API request with the Bearer token attached. Optionally includes a JSON body.
    private async Task<HttpResponseMessage> SendAsync(HttpMethod method, string path, object? body = null)
    {
        var req = new HttpRequestMessage(method, Settings.BaseUrl + path);
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await GetTokenAsync());
        if (body is not null)
            req.Content = new StringContent(JsonSerializer.Serialize(body), Encoding.UTF8, "application/json");
        return await _http.SendAsync(req);
    }

    /// <summary>Reads field values via the Field Reader API. Missing/empty fields come back as "".</summary>
    public async Task<Dictionary<string, string>> ReadFieldsAsync(string loanId, params string[] fieldIds)
    {
        // Send the list of field IDs we want; Encompass returns an id/value pair for each.
        var resp = await SendAsync(HttpMethod.Post, $"/encompass/v1/loans/{loanId}/fieldReader", fieldIds);
        var json = await resp.Content.ReadAsStringAsync();
        resp.EnsureSuccessStatusCode();

        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        using var doc = JsonDocument.Parse(json);
        foreach (var item in doc.RootElement.EnumerateArray())
        {
            var id = item.GetProperty("fieldId").GetString() ?? "";
            var val = item.TryGetProperty("value", out var v) && v.ValueKind != JsonValueKind.Null ? v.ToString() : "";
            result[id] = val;
        }
        return result;
    }

    /// <summary>Writes one custom field with the v3 loan PATCH.</summary>
    public async Task SetCustomFieldAsync(string loanId, string fieldName, string value)
    {
        // PATCH changes only the field we send and leaves the rest of the loan untouched.
        var body = new { customFields = new[] { new { fieldName, stringValue = value } } };
        var resp = await SendAsync(HttpMethod.Patch, $"/encompass/v3/loans/{loanId}?view=entity", body);
        if (!resp.IsSuccessStatusCode)
            throw new HttpRequestException($"PATCH loan {loanId} failed: {(int)resp.StatusCode} {await resp.Content.ReadAsStringAsync()}");
    }

    /// <summary>Pipeline query: ROUND ROBIN loans with an empty company and no appraisal ordered yet.</summary>
    public async Task<List<string>> FindUnassignedRoundRobinLoansAsync()
    {
        // Search filter: rule = ROUND ROBIN AND company is empty AND field 2352 is empty.
        var body = new
        {
            filter = new
            {
                @operator = "and",
                terms = new object[]
                {
                    new { canonicalName = "Fields." + Fields.Rule,    value = Fields.RoundRobinToken, matchType = "exact" },
                    new { canonicalName = "Fields." + Fields.Company, matchType = "isEmpty" },
                    new { canonicalName = "Fields." + Fields.AppraisalOrdered, matchType = "isEmpty" }
                }
            },
            fields = new[] { "Loan.GUID" } // we only need the loan IDs back
        };
        var resp = await SendAsync(HttpMethod.Post, "/encompass/v1/loanPipeline?limit=500", body); // up to 500 loans per sweep
        var json = await resp.Content.ReadAsStringAsync();
        resp.EnsureSuccessStatusCode();

        var ids = new List<string>();
        using var doc = JsonDocument.Parse(json);
        foreach (var item in doc.RootElement.EnumerateArray())
            if (item.TryGetProperty("loanId", out var id) && id.GetString() is { } s) ids.Add(s);
        return ids;
    }
}
