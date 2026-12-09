using OLS.Protocol;

public static partial class Program
{
    public sealed class PolicyHello
    {
        public int LabelPolicyVersion { get; set; }
    }

    public sealed class Policy
    {
        public long Epoch { get; set; }
        public bool CanIndex { get; set; }
        public string Fingerprint { get; set; } = "";
    }

    private static async Task VerifyPolicyCursorFence(string executable)
    {
        const string store = "policy-cursor-fixture";
        string profile = Guid.NewGuid().ToString("N");
        string directory = Path.Combine(Path.GetDirectoryName(executable)!, "fixtures", profile);
        Directory.CreateDirectory(directory);
        string policyPath = Path.Combine(directory, "label-policy.json");
        File.WriteAllText(policyPath, "{\"Allowed\":[]}");
        using var worker = Start(executable, profile + " " + Environment.ProcessId + " --synthetic");
        var client = Client(profile, worker.Id);
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var token = timeout.Token;
        var hello = await client.CallAsync<Arguments,PolicyHello>("Handshake", new(), token);
        if (hello.LabelPolicyVersion != 1) throw new Exception("Policy protocol capability missing.");
        var policy = await client.CallAsync<Arguments,Policy>("GetLabelPolicyState", new(), token);
        if (!policy.CanIndex || policy.Epoch <= 0) throw new Exception("Live synthetic policy not established.");
        Record First(string id) => new() { StoreId = store, EntryId = id, PolicyFingerprint = policy.Fingerprint };
        var batch = new Arguments { Messages = new[] { First("first"), First("second") } };
        await client.CallAsync<Arguments,bool>("IngestBatch", batch, token);
        var search = new Arguments { SearchId = "policy-epoch-cursor", Request = new RequestData
            { StoreIds = new[] { store }, PageSize = 1 } };
        if ((await client.CallAsync<Arguments,Card[]>("Search", search, token)).Length != 1)
            throw new Exception("No current-policy row to establish a cursor.");

        File.WriteAllText(policyPath, "{\"Allowed\":[],\"Restricted\":[{\"TenantId\":\"12345678-1234-1234-1234-123456789011\",\"LabelId\":\"12345678-1234-1234-1234-123456789012\"}]}");
        await Reject("stale_search", () => client.CallAsync<Arguments,Card[]>("ReadNextPage", search, token));
        await Reject("label_policy_changed", () => client.CallAsync<Arguments,bool>("IngestBatch", batch, token));
        if ((await client.CallAsync<Arguments,Card[]>("Search", search, token)).Length != 0)
            throw new Exception("Current-policy query exposed old rows.");
        File.Delete(policyPath); // This test owns the generated synthetic policy file.
        await Reject("label_policy_unavailable", () => client.CallAsync<Arguments,Card[]>("Search", search, token));
        await client.CallAsync<Arguments,bool>("Shutdown", new(), token);
        if (!worker.WaitForExit(1500) || worker.ExitCode != 0) throw new Exception("Policy fixture failed clean shutdown.");
        Console.WriteLine("PASS Worker policy refresh fences an open cursor, stale writes, and missing configured file");
    }

    private static async Task Reject<T>(string code, Func<Task<T>> call)
    {
        try { await call(); }
        catch (PipeRpcException error) when (error.Message == code) { return; }
        throw new Exception("Policy RPC did not fail closed: " + code);
    }
}
