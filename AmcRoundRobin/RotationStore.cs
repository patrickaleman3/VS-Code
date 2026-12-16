// RotationStore.cs
// Keeps the round-robin state in Azure Table Storage: the AMC list, the "last used" pointer,
// and a saved assignment per loan. Its job is to make the rotation STRICT even when several
// loans are processed at the same moment.

using Azure;
using Azure.Data.Tables;

namespace AmcRoundRobin;

/// <summary>
/// Azure Table Storage state for the strict rotation. Everything lives in ONE partition ("RR") so the
/// "advance the pointer" + "record this loan's AMC" writes happen in a single atomic transaction.
///   RowKey "_state"      -> LastOrder (pointer to the AMC used last)
///   RowKey "amc:{name}"  -> Order, Active   (edit in Storage Explorer to add/remove/pause an AMC)
///   RowKey "loan:{guid}" -> Amc             (claim: a loan is assigned once and keeps its AMC)
/// </summary>
public class RotationStore
{
    private const string Partition = "RR";   // every row uses this partition so one transaction can cover them all
    private const string StateKey = "_state"; // the row that holds the pointer
    private readonly TableClient _table;
    private bool _initialized;
    private readonly SemaphoreSlim _initLock = new(1, 1); // makes sure setup runs only once at a time

    public RotationStore()
    {
        // Connects to the table named "AmcRotation" in the storage account.
        _table = new TableClient(Settings.StorageConnection, "AmcRotation");
    }

    // One-time setup: create the table, seed the AMC list if it is empty, and create the pointer row.
    private async Task InitAsync()
    {
        if (_initialized) return;
        await _initLock.WaitAsync();
        try
        {
            if (_initialized) return;
            await _table.CreateIfNotExistsAsync();

            // Seed the starting AMC list only when no AMC rows exist yet.
            if (!await HasAnyAmcAsync())
            {
                var order = 1;
                foreach (var name in Settings.SeedAmcs.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                {
                    await _table.UpsertEntityAsync(new TableEntity(Partition, "amc:" + name)
                    {
                        ["Order"] = order++,
                        ["Active"] = true
                    });
                }
            }

            // Create the pointer row (LastOrder = 0 means "nothing used yet"). If it already exists, ignore the error.
            try { await _table.AddEntityAsync(new TableEntity(Partition, StateKey) { ["LastOrder"] = 0 }); }
            catch (RequestFailedException ex) when (ex.Status == 409) { }
            _initialized = true;
        }
        finally { _initLock.Release(); }
    }

    // True if at least one "amc:..." row exists. The RowKey range "amc:" to "amc;" matches every key starting with "amc:".
    private async Task<bool> HasAnyAmcAsync()
    {
        await foreach (var _ in _table.QueryAsync<TableEntity>(e => e.PartitionKey == Partition && e.RowKey.CompareTo("amc:") >= 0 && e.RowKey.CompareTo("amc;") < 0, maxPerPage: 1))
            return true;
        return false;
    }

    /// <summary>All AMC names in the table (active or not). Used for the "already assigned" check.</summary>
    public async Task<HashSet<string>> GetAllAmcNamesAsync()
    {
        await InitAsync();
        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        await foreach (var e in _table.QueryAsync<TableEntity>(x => x.PartitionKey == Partition && x.RowKey.CompareTo("amc:") >= 0 && x.RowKey.CompareTo("amc;") < 0))
            set.Add(e.RowKey["amc:".Length..]); // strip the "amc:" prefix to get the name
        return set;
    }

    /// <summary>
    /// Returns the AMC for this loan. If the loan already has a claim, returns that AMC.
    /// Otherwise atomically advances the rotation pointer and records the claim.
    /// </summary>
    public async Task<string> GetOrAssignAsync(string loanId)
    {
        await InitAsync();
        var claimKey = "loan:" + loanId; // this loan's saved assignment

        // Retry loop: if another worker changes the pointer between our read and write,
        // our write is rejected and we simply start over with fresh data.
        for (var attempt = 0; attempt < 10; attempt++)
        {
            // 1. Already assigned? Reuse that AMC. The rotation does not advance.
            var existing = await _table.GetEntityIfExistsAsync<TableEntity>(Partition, claimKey);
            if (existing.HasValue) return existing.Value!.GetString("Amc");

            // 2. Read the pointer. Its ETag (version stamp) lets us detect if someone else changed it.
            var state = (await _table.GetEntityAsync<TableEntity>(Partition, StateKey)).Value;
            var lastOrder = state.GetInt32("LastOrder") ?? 0;

            // 3. Read the AMC list fresh from the table (so new, paused or removed AMCs apply immediately).
            var active = new List<(int Order, string Name)>();
            await foreach (var e in _table.QueryAsync<TableEntity>(x => x.PartitionKey == Partition && x.RowKey.CompareTo("amc:") >= 0 && x.RowKey.CompareTo("amc;") < 0))
                if (e.GetBoolean("Active") == true) // paused AMCs (Active = false) are skipped
                    active.Add((e.GetInt32("Order") ?? 0, e.RowKey["amc:".Length..]));

            if (active.Count == 0)
                throw new InvalidOperationException("No active AMCs in the rotation table.");

            // 4. Pick the next one: the first active AMC after the pointer; wrap to the first when at the end.
            active.Sort((a, b) => a.Order.CompareTo(b.Order));
            var next = active.FirstOrDefault(a => a.Order > lastOrder);
            if (next.Name is null) next = active[0];

            // 5. Prepare the two changes: move the pointer, and save this loan's claim.
            state["LastOrder"] = next.Order;
            var claim = new TableEntity(Partition, claimKey) { ["Amc"] = next.Name, ["AssignedUtc"] = DateTime.UtcNow };

            var batch = new List<TableTransactionAction>
            {
                new(TableTransactionActionType.UpdateReplace, state, state.ETag), // fails (412) if another worker advanced first
                new(TableTransactionActionType.Add, claim)                        // fails (409) if this loan was claimed meanwhile
            };
            try
            {
                // 6. Save both changes together: either both happen or neither does. This is what keeps the rotation strict.
                await _table.SubmitTransactionAsync(batch);
                return next.Name;
            }
            catch (TableTransactionFailedException ex) when (ex.Status is 409 or 412)
            {
                await Task.Delay(Random.Shared.Next(25, 150)); // lost the race; wait a moment, re-read and retry
            }
        }
        throw new InvalidOperationException($"Could not assign an AMC to loan {loanId} after repeated contention.");
    }
}
