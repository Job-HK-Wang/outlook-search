using OLS.Protocol;

public static partial class Program
{
    public sealed class ReconcileRequest
    {
        public string StoreId = "", EntryId = "", FolderEntryId = "", FolderPath = "", ReconcileId = "";
        public int Sequence, Offset, Batches, Total;
        public long WatermarkUtc;
        public long? LastFullReconcileUtc;
        public bool Complete, ReverseReconciled, ConfirmingRemovals;
        public string[] EntryIds = Array.Empty<string>();
        public ReconciliationMessage[] Messages = Array.Empty<ReconciliationMessage>();
    }

    public sealed class ReconciliationMessage
    {
        public string StoreId = "", EntryId = "", FolderPath = "", Subject = "reversefixture";
        public string ClassificationState = "ALLOWED", IndexStatus = "OK";
        public string? InternetMessageId, PreviousStoreId, PreviousEntryId;
    }

    public sealed class ReconcilePlan
    {
        public int Missing, RemovalCandidates;
    }

    public sealed class ReconcileState
    {
        public long? WatermarkUtc, LastFullReconcileUtc;
        public bool ReverseReconciled;
    }

    public sealed class DeletedContentReceipt
    {
        public int Cleared;
        public bool Complete;
    }

    private static async Task VerifyReverseReconciliation(PipeMailSearchClient client)
    {
        const string source = "reconcile-source", destination = "reconcile-destination";
        const string inbox = "Inbox", archive = "Archive";
        Task<T> Call<T>(string method, ReconcileRequest args) => client.CallAsync<ReconcileRequest,T>(method,args,default);
        Task<Card[]> Search(string store, string folder) => client.CallAsync<Arguments,Card[]>("Search",new()
        {
            Request = new() { Query = "reversefixture", StoreIds = new[] {store}, FolderPathPrefix = folder }
        },default);
        ReconciliationMessage Message(string id, string store = source, string folder = inbox) => new()
        {
            StoreId = store, EntryId = id, FolderPath = folder
        };

        async Task<ReconcilePlan> Prepare(ReconcileRequest args, string[] entries)
        {
            args.ReconcileId = await Call<string>("BeginReconcileFolder",args);
            args.Sequence = 0;
            foreach (var chunk in entries.Chunk(2000))
            {
                args.EntryIds = chunk;
                await Call<bool>("AddReconcileEntryIds",args);
                args.Sequence++;
            }
            args.EntryIds = Array.Empty<string>();
            args.Complete = true;
            args.Batches = args.Sequence;
            args.Total = entries.Length;
            args.Sequence = 0;
            return await Call<ReconcilePlan>("PrepareReconcileFolder",args);
        }

        var old = new ReconcileRequest { StoreId = source, FolderPath = inbox, FolderEntryId = "old-folder", WatermarkUtc = 1234 };
        var sameStore = new ReconcileRequest { StoreId = source, FolderPath = archive, FolderEntryId = "sibling-folder" };
        var otherStore = new ReconcileRequest { StoreId = destination, FolderPath = archive, FolderEntryId = "destination-folder" };
        var removed = Message("removed");
        var shifted = Message("same-entry-after-move");
        var changed = Message("old-entry-before-move");
        changed.InternetMessageId = "<fixture-move@example.test>";
        var restricted = Message("restricted");
        restricted.ClassificationState = "RESTRICTED";
        var unreadable = Message("unreadable");
        unreadable.ClassificationState = "PENDING";
        unreadable.IndexStatus = "UNREADABLE";
        var destinationTombstone = Message("new-entry-after-move",destination,archive);
        await Call<bool>("IngestBatch",new() { Messages = new[] { removed, shifted, changed, restricted, unreadable, destinationTombstone } });
        await Call<bool>("DeleteMail",new() { StoreId = destination, EntryId = destinationTombstone.EntryId });
        await Call<bool>("SaveSyncState",old);
        var initial = (await Search(source,inbox)).ToDictionary(card => card.EntryId,card => card.DocId);

        string[] existing = { "restricted", "unreadable" };
        string[] largeDiff = Enumerable.Range(0,2003).Select(index => $"missing-{index:D5}").ToArray();
        var plan = await Prepare(old,existing.Concat(largeDiff).ToArray());
        if (plan.Missing != largeDiff.Length || plan.RemovalCandidates != 3 || (await Search(source,inbox)).Length != 3)
            throw new Exception("Preparing a two-sided diff changed its authorization, scope or results.");
        var first = await Call<string[]>("ReadReconcileMissing",old);
        if (first.Length != 2000 || !(await Call<string[]>("ReadReconcileMissing",old)).SequenceEqual(first))
            throw new Exception("The missing-ID receipt cannot replay the first frame.");
        old.Offset = 2000;
        if (!first.Concat(await Call<string[]>("ReadReconcileMissing",old)).SequenceEqual(largeDiff))
            throw new Exception("Missing-ID paging lost or repeated entries.");
        await Call<bool>("EndReconcilePass",new());
        if ((await Search(source,inbox)).Length != 3 || (await Call<ReconcileState>("GetSyncState",old)).LastFullReconcileUtc.HasValue)
            throw new Exception("An abandoned pass deleted mail or advanced its watermark.");

        old.Offset = 0;
        plan = await Prepare(old,existing.Concat(new[] { "old-mail-without-recent-modification" }).ToArray());
        if (plan.Missing != 1 || plan.RemovalCandidates != 3)
            throw new Exception("Reconciliation did not detect an old mail omitted by the incremental scan.");
        if ((await Prepare(sameStore,new[] { shifted.EntryId })).Missing != 1 ||
            (await Prepare(otherStore,new[] { "new-entry-after-move" })).Missing != 1)
            throw new Exception("An existing but incorrectly located entry was not marked for repair.");

        shifted.FolderPath = archive;
        var moved = Message("new-entry-after-move",destination,archive);
        moved.InternetMessageId = changed.InternetMessageId;
        moved.PreviousStoreId = source;
        moved.PreviousEntryId = changed.EntryId;
        await Call<bool>("IngestBatch",new()
        {
            Messages = new[] { Message("old-mail-without-recent-modification"), shifted, moved }
        });
        if ((await Call<ReconcileState>("GetSyncState",old)).LastFullReconcileUtc.HasValue)
            throw new Exception("A repair batch advanced the reconciliation watermark before acknowledgement.");

        old.EntryIds = await Call<string[]>("ReadReconcileRemovalCandidates",old);
        var deleted = await Call<string[]>("DeletePreparedReconcileEntries",old);
        if (!deleted.SequenceEqual(new[] { removed.EntryId }) ||
            !(await Call<string[]>("DeletePreparedReconcileEntries",old)).SequenceEqual(deleted))
            throw new Exception("Deletion touched a repaired location or dropped the transactional batch receipt.");
        if ((await Search(source,inbox)).Single().EntryId != "old-mail-without-recent-modification" ||
            (await Search(source,archive)).Single().DocId != initial[shifted.EntryId] ||
            (await Search(destination,archive)).Single().DocId != initial[changed.EntryId])
            throw new Exception("Reverse repair lost an old mail or reassigned the doc_id of a confirmed move.");

        old.LastFullReconcileUtc = 2000;
        old.ReverseReconciled = true;
        await Call<bool>("SaveSyncState",old);
        var state = await Call<ReconcileState>("GetSyncState",old);
        if (state.WatermarkUtc != 1234 || state.LastFullReconcileUtc != 2000 || !state.ReverseReconciled)
            throw new Exception("The completed reconciliation acknowledgement did not survive.");
        await Call<bool>("EndReconcilePass",new());
        var strict = new ReconcileRequest { StoreId=source, FolderPath=inbox, FolderEntryId="old-folder", ConfirmingRemovals=true };
        var firstAbsent = Message("confirmation-absent-1");
        var secondAbsent = Message("confirmation-absent-2");
        var replaced = Message("confirmation-replaced");
        var stableEntries = existing.Concat(new[] { "old-mail-without-recent-modification" }).ToArray();
        await Call<bool>("IngestBatch",new() {Messages=new[] {firstAbsent,secondAbsent,replaced}});
        await Prepare(strict,stableEntries);
        strict.EntryIds = new[] {replaced.EntryId};
        var updated = Message(replaced.EntryId);
        updated.Subject = "reversefixture changed";
        await Call<bool>("IngestBatch",new() {Messages=new[] {updated}});
        try
        {
            await Call<string[]>("DeletePreparedReconcileEntries",strict);
            throw new Exception("A mail write did not invalidate prior confirmation.");
        }
        catch (PipeRpcException error) when (error.Message=="reconcile_evidence_stale") { }
        if (!(await Search(source,inbox)).Any(hit=>hit.EntryId==replaced.EntryId))
            throw new Exception("Stale confirmation deleted a reindexed mail at the same location.");

        await Prepare(strict,stableEntries.Concat(new[] {replaced.EntryId}).ToArray());
        strict.EntryIds = new[] {firstAbsent.EntryId};
        if (!(await Call<string[]>("DeletePreparedReconcileEntries",strict)).SequenceEqual(strict.EntryIds) ||
            !(await Call<string[]>("DeletePreparedReconcileEntries",strict)).SequenceEqual(strict.EntryIds))
            throw new Exception("Confirmed batch lost its replay receipt.");
        strict.Sequence++;
        strict.EntryIds = new[] {secondAbsent.EntryId};
        if (!(await Call<string[]>("DeletePreparedReconcileEntries",strict)).SequenceEqual(strict.EntryIds))
            throw new Exception("The confirmation's first deletion invalidated its own following batch.");
        await Call<bool>("EndReconcilePass",new());
        bool cleanupComplete = false;
        for (int i=0; i<100 && !cleanupComplete; i++)
        {
            var cleanup = await Call<DeletedContentReceipt>("ScrubDeletedContent",new());
            if (cleanup.Cleared!=0) throw new Exception("New tombstones retained content for the legacy scrub.");
            cleanupComplete = cleanup.Complete;
        }
        if (!cleanupComplete) throw new Exception("Deleted-content maintenance did not finish.");
        Console.WriteLine("PASS reverse-repaired old mail, bounded and replayable diffs, cancelled pass and pre-delete location revalidation");
        Console.WriteLine("PASS confirmation snapshots reject concurrent writes, replay receipts and preserve other batches");
    }
}
