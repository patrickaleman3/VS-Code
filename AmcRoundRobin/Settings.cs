// Settings.cs
// Central place for configuration values and Encompass field IDs.
// Nothing secret is stored in code: every value comes from Azure "Environment variables"
// (or local.settings.json when running on your computer).

namespace AmcRoundRobin;

/// <summary>Reads app settings (Azure app settings / local.settings.json "Values").</summary>
public static class Settings
{
    // Reads one setting by name. If it is missing and no fallback is given, it throws a clear
    // error so a misconfigured app fails loudly instead of running with blank values.
    public static string Get(string name, string? fallback = null) =>
        Environment.GetEnvironmentVariable(name)
        ?? fallback
        ?? throw new InvalidOperationException($"Missing app setting '{name}'.");

    // --- Encompass connection ---
    public static string BaseUrl => Get("Encompass__BaseUrl", "https://api.elliemae.com").TrimEnd('/'); // API address
    public static string InstanceId => Get("Encompass__InstanceId");           // your Encompass instance, e.g. BE12345678
    public static string ClientId => Get("Encompass__ClientId");               // Developer Connect API client ID
    public static string ClientSecret => Get("Encompass__ClientSecret");       // Developer Connect API client secret
    public static string ApiUserName => Get("Encompass__ApiUserName");         // Encompass user the service signs in as
    public static string ApiUserPassword => Get("Encompass__ApiUserPassword"); // that user's password

    // Key used to confirm a webhook really came from Encompass. Optional: if it is not set,
    // signature checking is skipped (fine for early testing, not for production).
    public static string? WebhookSigningKey => Environment.GetEnvironmentVariable("Encompass__WebhookSigningKey");

    // --- Rotation table ---
    public static string StorageConnection => Get("Rotation__StorageConnection");   // Azure storage account connection string
    public static string SeedAmcs => Get("Rotation__SeedAmcs", "Accurate Group,Think Lattice,ServiceLink"); // starting list, used only when the table is empty
}

/// <summary>Encompass field IDs used by the solution.</summary>
public static class Fields
{
    public const string Rule = "CX.AMC.RULE";       // written by field trigger 1 (ROUND ROBIN or blank)
    public const string Company = "CX.AMC.COMPANY"; // fixed AMCs: field trigger 2; ROUND ROBIN loans: this service
    public const string AppraisalOrdered = "2352";  // non-empty once the appraisal is ordered: stop touching the loan
    public const string RoundRobinToken = "ROUND ROBIN"; // the exact text trigger 1 writes for round-robin loans
}
