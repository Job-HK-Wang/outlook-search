using OLS.Protocol;

public static partial class Program
{
    public sealed class ManualPayload
    {
        public string OperationId { get; set; } = Guid.NewGuid().ToString("N");
        public string StoreId { get; set; } = "manual-fixture";
        public bool Detailed { get; set; } = true;
        public Record[] Messages { get; set; } = Array.Empty<Record>();
        public Card[] Locations { get; set; } = Array.Empty<Card>();
    }

    public sealed class ManualState
    {
        public bool ReceiptConfirmed { get; set; }
        public bool FolderMatches { get; set; }
        public string? ManualAllowFingerprint { get; set; }
        public string? DecisionVersion { get; set; }
        public string? ClassificationState { get; set; }
    }

    public sealed class IngestOutcome
    {
        public Card[] StaleEntries { get; set; } = Array.Empty<Card>();
        public int? ChangedCount { get; set; }
    }

    static async Task VerifyManualMail(PipeMailSearchClient client)
    {
        var request=new ManualPayload();
        var mail=new Record { StoreId=request.StoreId, EntryId="sample", Subject="manual-fixture",
            ManualAllowFingerprint="v1:"+new string('a',64) };
        request.Messages=new[]{mail};
        request.Locations=new[]{new Card { StoreId=mail.StoreId,EntryId=mail.EntryId,FolderPath=mail.FolderPath }};
        // Ignore the write response. Only a status read with the same operation ID proves the write.
        await client.CallAsync<ManualPayload,IngestOutcome>("CommitManualAllowBatch",request,default);
        async Task<ManualState> Status() => (await client.CallAsync<ManualPayload,ManualState[]>("GetMailIndexStatus",request,default)).Single();
        var granted=await Status();
        if(!granted.ReceiptConfirmed || !granted.FolderMatches || granted.ClassificationState!="ALLOWED" ||
            granted.ManualAllowFingerprint!=mail.ManualAllowFingerprint) throw new Exception("Manual commit readback failed.");
        request.OperationId=Guid.NewGuid().ToString("N");
        if((await Status()).ReceiptConfirmed)throw new Exception("Old state returned as a new receipt.");
        request.Messages=new[]{new Record { StoreId=mail.StoreId,EntryId=mail.EntryId,Subject="",ClassificationState="PENDING",
            DecisionVersion=granted.DecisionVersion! }};
        await client.CallAsync<ManualPayload,IngestOutcome>("RevokeManualAllowBatch",request,default);
        mail.DecisionVersion=granted.DecisionVersion!;
        request.Messages=new[]{mail};
        var stale=await client.CallAsync<ManualPayload,IngestOutcome>("IngestBatch",request,default);
        var final=await Status();
        if(stale.StaleEntries.Single().EntryId!=mail.EntryId || stale.ChangedCount!=0 || !final.ReceiptConfirmed ||
            final.ClassificationState!="PENDING" || final.ManualAllowFingerprint!=null)throw new Exception("Revoked mail resurfaced.");
        Console.WriteLine("PASS manual grant, uncertain acknowledgement readback and stale queued write after revocation");

        const string replayStore = "noop-rpc-fixture";
        request.Messages = new[] { new Record { StoreId = replayStore, EntryId = "sample" } };
        var submitted = await client.CallAsync<ManualPayload,IngestOutcome>("IngestBatch",request,default);
        var replayed = await client.CallAsync<ManualPayload,IngestOutcome>("IngestBatch",request,default);
        if (submitted.ChangedCount != 1 || replayed.ChangedCount != 0)
            throw new InvalidOperationException("Detailed ingest receipts did not distinguish a committed change from a replay.");
        request.Detailed = false;
        if (!await client.CallAsync<ManualPayload,bool>("IngestBatch",request,default))
            throw new InvalidOperationException("Legacy ingest acknowledgements must still return a boolean.");
        await client.CallAsync<Arguments,bool>("ClearStore",new Arguments {StoreId = replayStore},default);
        Console.WriteLine("PASS committed ingest counts, no-op replay and legacy acknowledgement");
    }
}
