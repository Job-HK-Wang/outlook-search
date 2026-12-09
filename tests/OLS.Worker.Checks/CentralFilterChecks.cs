using OLS.Protocol;

public static partial class Program
{
    public sealed class CentralImportRequest
    {
        public RequestData Request { get; set; } = new();
        public int Limit { get; set; }
        public bool StopAfterLimit { get; set; }
    }

    public sealed class CentralImportResult
    {
        public CentralImportItem[] Items { get; set; } = Array.Empty<CentralImportItem>();
        public long TotalCount { get; set; }
        public bool HasMore { get; set; }
    }

    public sealed class CentralImportItem
    {
        public string StoreId { get; set; } = "";
        public string EntryId { get; set; } = "";
        public string? InternetMessageId { get; set; }
        public long ReceivedUtc { get; set; }
        public string Subject { get; set; } = "";
    }

    private static async Task VerifyCentralFilter(PipeMailSearchClient client)
    {
        const string store = "central-fixture";
        const string folder = "Inbox";
        const string token = "candidateproof 訊凱";
        const int messageCount = 190;
        var messages = Enumerable.Range(1, messageCount).Select(i => new Record
        {
            StoreId = store, FolderPath = folder, EntryId = i.ToString(),
            Subject = i == messageCount ? token : "synthetic title",
            BodyTop = i < messageCount && i % 2 == 0 ? token : "",
            BodyQuoted = i % 2 != 0 ? token : "",
            ReceivedUtc = i,
            InternetMessageId = "<central-" + i + "@example.test>"
        }).Append(new Record { StoreId = store, FolderPath = folder + "/Child", EntryId = "other-folder", Subject = token })
          .Append(new Record { StoreId = "other-central-store", FolderPath = folder, EntryId = "other-store", Subject = token })
          .Append(new Record { StoreId = store, FolderPath = folder, EntryId = "protected", Subject = token, ClassificationState = "RESTRICTED" });
        foreach (var batch in messages.Chunk(25))
            await client.CallAsync<Arguments, bool>("IngestBatch", new() { Messages = batch }, default);

        var pane = new Arguments { SearchId = "central-unrelated-pane", Request = new RequestData
        {
            Query = token, StoreIds = new[] { store }, SortOrder = "oldest", PageSize = 1
        } };
        var shown = await client.CallAsync<Arguments, Card[]>("Search", pane, default);
        var import = new CentralImportRequest { Limit = 3, Request = new RequestData
        {
            Query = token, StoreId = store, StoreIds = new[] { store, "other-central-store" },
            FolderPathExact = folder, SortOrder = "oldest"
        } };
        var first = await client.CallAsync<CentralImportRequest, CentralImportResult>("GetCentralFilterMatches", import, default);
        if (first.TotalCount != 95 || !first.HasMore || !first.Items.Select(item => item.EntryId).SequenceEqual(new[] { "190", "188", "186" }) ||
            first.Items.Any(item => item.StoreId != store) || first.Items[0].ReceivedUtc != messageCount ||
            first.Items[0].InternetMessageId != "<central-190@example.test>" || first.Items[0].Subject != token)
            throw new Exception("Central identity projection lost the exact folder, ordering or indexed match semantics.");

        import.Request.IncludeQuoted = true;
        var withQuotes = await client.CallAsync<CentralImportRequest, CentralImportResult>("GetCentralFilterMatches", import, default);
        if (withQuotes.TotalCount != messageCount || !withQuotes.Items.Select(item => item.EntryId).SequenceEqual(new[] { "190", "189", "188" }))
            throw new Exception("Central identity projection did not count confirmed quoted matches beyond the cap.");

        import.Limit = 50;
        import.StopAfterLimit = true;
        foreach (int expected in new[] { 0, 19, 50, 51, messageCount })
        {
            import.Request.DateFromUtc = messageCount + 1 - expected;
            var limited = await client.CallAsync<CentralImportRequest, CentralImportResult>("GetCentralFilterMatches", import, default);
            long exact = await client.CallAsync<CentralImportRequest, long>("CountCentralFilterMatches", import, default);
            if (limited.HasMore != (expected > import.Limit) || limited.TotalCount != Math.Min(expected, import.Limit + 1) ||
                exact != expected || !limited.Items.Select(item => item.ReceivedUtc)
                    .SequenceEqual(Enumerable.Range(0, Math.Min(expected, import.Limit)).Select(i => (long)messageCount - i)))
                throw new Exception("Central fast projection did not preserve capped newest matches and deferred exact counts.");
        }
        import.Request.DateFromUtc = null;
        import.Request.IncludeQuoted = false;
        var noQuotes = await client.CallAsync<CentralImportRequest, CentralImportResult>("GetCentralFilterMatches", import, default);
        if (noQuotes.TotalCount != 51 || noQuotes.Items.Any(item => item.ReceivedUtc % 2 != 0) ||
            await client.CallAsync<CentralImportRequest, long>("CountCentralFilterMatches", import, default) != 95)
            throw new Exception("Central capped and count-only paths disagreed on unquoted text.");

        var next = await client.CallAsync<Arguments, Card[]>("ReadNextPage", pane, default);
        if (shown.Length != 1 || next.Length != 1 || shown[0].EntryId == next[0].EntryId)
            throw new Exception("Central projection disturbed the unrelated pane cursor.");

        import.Request.Query = "";
        import.Limit = 3;
        import.StopAfterLimit = false;
        var unfiltered = await client.CallAsync<CentralImportRequest, CentralImportResult>("GetCentralFilterMatches", import, default);
        if (unfiltered.TotalCount != messageCount || !unfiltered.Items.Select(item => item.EntryId).SequenceEqual(new[] { "190", "189", "188" }) ||
            await client.CallAsync<CentralImportRequest, long>("CountCentralFilterMatches", import, default) != messageCount)
            throw new Exception("A cleared keyword lost the exact source and folder restrictions.");

        import.Request.StoreIds = new[] { "other-central-store" };
        try
        {
            await client.CallAsync<CentralImportRequest, CentralImportResult>("GetCentralFilterMatches", import, default);
            throw new Exception("Central projection accepted a store outside the selected source set.");
        }
        catch (PipeRpcException error) when (error.Message == "invalid_arguments") { }
        try
        {
            await client.CallAsync<CentralImportRequest, long>("CountCentralFilterMatches", import, default);
            throw new Exception("Central count accepted a store outside the selected source set.");
        }
        catch (PipeRpcException error) when (error.Message == "invalid_arguments") { }
        Console.WriteLine("PASS central import exact text and folder, newest cap with early overflow, deferred count and independent pane cursor");
    }
}
