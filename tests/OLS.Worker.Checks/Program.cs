using System.Diagnostics;
using System.Security.Principal;
using OLS.Protocol;

public static partial class Program
{
    public sealed class Arguments
    {
        public string ReconcileId="",StoreId="archive",FolderPath="Inbox",Fragment="Amy";
        public string RelocationId="",OldFolderPath="";
        public string[]? StoreIds;
        public string[] EntryIds=Array.Empty<string>();
        public int Sequence,Batches,Total;
        public bool Complete,Envelope,ReturnDeleted;
        public bool Excluded,ExcludedSubtree;
        public int Offset;
        public string SearchId { get; set; } = "test";
        public Record[] Messages { get; set; } = Array.Empty<Record>();
        public RequestData Request { get; set; } = new();
    }
    public sealed class ClearRequest
    {
        public string StoreId { get; set; } = "clear-receipt-check";
        public string OperationId { get; set; } = Guid.NewGuid().ToString("N");
    }
    public sealed class Record
    {
        public string StoreId { get; set; } = "synthetic";
        public string EntryId { get; set; } = "1";
        public string Subject { get; set; } = "M402-X90";
        public string FolderPath { get; set; } = "Inbox";
        public string ClassificationState { get; set; } = "ALLOWED";
        public string IndexStatus { get; set; } = "OK";
        public string? PolicyFingerprint { get; set; }
        public string? ManualAllowFingerprint { get; set; }
        public string DecisionVersion { get; set; } = "";
        public string BodyTop { get; set; } = "";
        public string BodyQuoted { get; set; } = "";
        public long ReceivedUtc { get; set; }
        public string? InternetMessageId { get; set; }
        public Person[] People { get; set; } = Array.Empty<Person>();
        public string[] Attachments { get; set; } = Array.Empty<string>();
    }
    public sealed class RequestData
    {
        public string[]? StoreIds;
        public string? StoreId { get; set; }
        public string? FolderPathExact { get; set; }
        public string? FolderPathPrefix { get; set; }
        public long? DateFromUtc { get; set; }
        public bool IncludeQuoted { get; set; }
        public int PageSize { get; set; } = 20;
        public int? InitialCount {get;set;}
        public string? SortOrder {get;set;}
        public string Query { get; set; } = "M402-X90";
    }
    public sealed class Person {public string SmtpAddress="amy@example.test", DisplayName="Amy",Role="CC";}
    public sealed class Page {public Card[] Items=Array.Empty<Card>(); public bool HasMore;}
    public sealed class Card
    {
        public long DocId { get; set; }
        public string EntryId { get; set; } = "";
        public string StoreId { get; set; } = "";
        public string FolderPath { get; set; } = "";
    }
    public sealed class RelocationReceipt { public int Updated { get; set; } public int Removed { get; set; } }
    public sealed class Handshake
    {
        public long CacheTrimPasses { get; set; }
        public int OutlookPid { get; set; }
        public string Runtime { get; set; } = "";
        public string ResourceMode { get; set; } = "";
        public int ReaderCacheKiB { get; set; }
        public int ConfiguredIdleReaderCacheKiB { get; set; }
        public long IdleGcRequests { get; set; }
        public long IdleWorkingSetTrims { get; set; }
        public int IdleSqliteError { get; set; }
        public string IdleMemoryMode { get; set; } = "";
    }
    public sealed class StoreStat { public long Count { get; set; } }

    static Process Start(string exe,string arguments)
    {
        return Process.Start(new ProcessStartInfo(exe,arguments){UseShellExecute=false,CreateNoWindow=true})!;
    }

    static void PrepareIdleTrial(string executable,string profile,string mode,int idleCacheMiB=4)
    {
        if (mode == "caches" && idleCacheMiB == 4) return;
        string directory = Path.Combine(Path.GetDirectoryName(executable)!, "fixtures", profile);
        Directory.CreateDirectory(directory);
        if (mode != "caches") File.WriteAllText(Path.Combine(directory,"idle-memory-trial.txt"),mode);
        if (idleCacheMiB != 4)
            File.WriteAllText(Path.Combine(directory,"idle-reader-cache-trial.txt"),
                idleCacheMiB.ToString(System.Globalization.CultureInfo.InvariantCulture));
    }

    static async Task CheckIdleTrim(PipeMailSearchClient client,Process worker,string mode,int idleCacheMiB=4)
    {
        const string store = "idle-cache-fixture";
        await client.CallAsync<Arguments,bool>("IngestBatch",new() { Messages = new[] {
            new Record { StoreId = store, EntryId = "first" }, new Record { StoreId = store, EntryId = "second" }
        } },default);
        var search = new Arguments { SearchId = "idle-snapshot", Request = new RequestData {
            StoreIds = new[] { store }, PageSize = 1, SortOrder = "newest" } };
        var first = await client.CallAsync<Arguments,Card[]>("Search",search,default);
        var before = await client.CallAsync<Arguments,Handshake>("Handshake",new(),default);
        if (before.ResourceMode != "Interactive" || before.ReaderCacheKiB != 65536 ||
            before.ConfiguredIdleReaderCacheKiB != idleCacheMiB * 1024)
            throw new Exception("Search did not select the interactive resource mode and expected idle trial size.");
        worker.Refresh();
        long beforeBytes = worker.WorkingSet64;
        await Task.Delay(TimeSpan.FromSeconds(92));
        var after = await client.CallAsync<Arguments,Handshake>("Handshake",new(),default);
        var settle = Stopwatch.StartNew();
        while (after.CacheTrimPasses == before.CacheTrimPasses && settle.ElapsedMilliseconds < 5000)
        {
            await Task.Delay(200);
            after = await client.CallAsync<Arguments,Handshake>("Handshake",new(),default);
        }
        worker.Refresh();
        long idleBytes = worker.WorkingSet64;
        var wake = Stopwatch.StartNew();
        var next = await client.CallAsync<Arguments,Card[]>("ReadNextPage",search,default);
        wake.Stop();
        var awake = await client.CallAsync<Arguments,Handshake>("Handshake",new(),default);
        if (after.CacheTrimPasses != before.CacheTrimPasses + 1 ||
            after.ResourceMode != "Idle" || after.ReaderCacheKiB != idleCacheMiB * 1024 ||
            awake.ResourceMode != "Interactive" || awake.ReaderCacheKiB != 65536 ||
            first.Single().EntryId == next.Single().EntryId || next[0].StoreId != store ||
            after.IdleWorkingSetTrims != before.IdleWorkingSetTrims + (mode is "working_set" or "both" ? 1 : 0) ||
            after.IdleGcRequests != before.IdleGcRequests + (mode is "gc" or "both" ? 1 : 0) ||
            wake.ElapsedMilliseconds > 500)
            throw new Exception(FormattableString.Invariant(
                $"Idle cache trial failed: mode={after.ResourceMode}, option={after.IdleMemoryMode}, cache={after.ReaderCacheKiB}, cacheTrims={after.CacheTrimPasses - before.CacheTrimPasses}, gcRequests={after.IdleGcRequests - before.IdleGcRequests}, workingSetTrims={after.IdleWorkingSetTrims - before.IdleWorkingSetTrims}, sqliteError={after.IdleSqliteError}, awake={awake.ResourceMode}, awakeCache={awake.ReaderCacheKiB}, wakeMs={wake.Elapsed.TotalMilliseconds:F3}."));
        await client.CallAsync<Arguments,bool>("CancelSearch",search,default);
        // Later protocol checks expect their own source set.
        await client.CallAsync<Arguments,bool>("ClearStore",new Arguments { StoreId = store },default);
        Console.WriteLine("PASS 90-second idle cache reduction, interactive wake and retained cursor");
        Console.WriteLine(FormattableString.Invariant(
            $"PASS isolated idle trial mode={after.IdleMemoryMode} idle_reader_cache_mib={idleCacheMiB} working_set_before_bytes={beforeBytes} working_set_idle_bytes={idleBytes} wake_ms={wake.Elapsed.TotalMilliseconds:F3}"));
    }

    static async Task CheckRecoveryHandshake()
    {
        string name = "OLS_recovery_check_" + Guid.NewGuid().ToString("N");
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var request = new PipeMailSearchClient(name,Environment.ProcessId)
            .CallAsync<Arguments,Handshake>("Handshake",new(),timeout.Token);
        await Task.Delay(4500,timeout.Token);
        using var server = new System.IO.Pipes.NamedPipeServerStream(name,System.IO.Pipes.PipeDirection.InOut,1,
            System.IO.Pipes.PipeTransmissionMode.Byte,System.IO.Pipes.PipeOptions.Asynchronous | System.IO.Pipes.PipeOptions.CurrentUserOnly);
        await server.WaitForConnectionAsync(timeout.Token);
        using var json=System.Text.Json.JsonDocument.Parse(await Frames.ReadAsync(server,timeout.Token));
        var reply=new {jsonrpc="2.0",id=json.RootElement.GetProperty("id").GetString(),result=new {OutlookPid=Environment.ProcessId}};
        await Frames.WriteAsync(server,System.Text.Json.JsonSerializer.SerializeToUtf8Bytes(reply),timeout.Token);
        if((await request).OutlookPid!=Environment.ProcessId)throw new Exception("Recovery handshake failed");
        Console.WriteLine("PASS delayed recovery handshake");
    }

    static async Task<int> Main(string[] args)
    {
        try { return await Run(args); }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 10; }
    }

    static async Task<int> Run(string[] args)
    {
        if (args is ["--writer-wait-host"])
        {
            await Task.Delay(Timeout.Infinite);
            return 0;
        }
        if (args is ["--writer-handoff", var executable])
        {
            await CheckWriterHandoff(Path.GetFullPath(executable));
            return 0;
        }
        if (args.Length == 2 && args[0] == "--central-filter")
        {
            string profileId = Guid.NewGuid().ToString("N");
            using var fixture = Start(Path.GetFullPath(args[1]), profileId + " " + Environment.ProcessId + " --synthetic");
            var connection = Client(profileId, fixture.Id);
            await connection.CallAsync<Arguments, Handshake>("Handshake", new(), default);
            await VerifyCentralFilter(connection);
            await connection.CallAsync<Arguments, bool>("Shutdown", new(), default);
            if (!fixture.WaitForExit(1500) || fixture.ExitCode != 0) throw new Exception("Central-filter fixture did not exit cleanly.");
            return 0;
        }
        if ((args.Length == 3 || args.Length == 4) && args[0] == "--idle-trial")
        {
            string trialWorker = Path.GetFullPath(args[1]);
            string mode = args[2];
            if (mode is not ("caches" or "gc" or "working_set" or "both")) throw new ArgumentException("Invalid idle trial mode.");
            int idleCacheMiB = args.Length == 4 ? args[3] switch {
                "4" => 4, "8" => 8, "12" => 12, _ => throw new ArgumentException("Invalid idle reader cache trial size.")
            } : 4;
            string trialProfile = Guid.NewGuid().ToString("N");
            PrepareIdleTrial(trialWorker,trialProfile,mode,idleCacheMiB);
            using var trial = Start(trialWorker,trialProfile+" "+Environment.ProcessId+" --synthetic");
            var client = Client(trialProfile,trial.Id);
            await client.CallAsync<Arguments,Handshake>("Handshake",new(),default);
            await CheckIdleTrim(client,trial,mode,idleCacheMiB);
            await client.CallAsync<Arguments,bool>("Shutdown",new(),default);
            if (!trial.WaitForExit(1500) || trial.ExitCode != 0) throw new Exception("Idle trial did not exit cleanly.");
            return 0;
        }
        if (args.Length == 3 && args[0] == "--host")
        {
            using var child = Start(args[1],args[2]+" "+Environment.ProcessId+" --synthetic");
            var client = Client(args[2],child.Id);
            await client.CallAsync<Arguments,Handshake>("Handshake",new(),default);
            Console.WriteLine(child.Id);
            Console.Out.Flush();
            await Task.Delay(Timeout.Infinite);
        }
        try { PipeMailSearchClient.VerifyPeer(false,0,1,6); return 9; }
        catch (UnauthorizedAccessException ex) when (ex.Message == "pipe_server_pid_unavailable:6") { }
        string worker = Path.GetFullPath(args[0]);
        await CheckWriterHandoff(worker);
        await CheckRecoveryHandshake();
        await VerifyMetadataDeadline(worker);
        await VerifyPolicyCursorFence(worker);
        await VerifyPipeReceipts(worker);
        await CheckBusyShutdown(worker);
        await CheckLostShutdownReply(worker);
        await CheckLostShutdownReply(worker,replaceTimeout: true);
        string profile = Guid.NewGuid().ToString("N");
        string idleMode = args[1] == "10.0.15" ? "both" : "working_set";
        PrepareIdleTrial(worker,profile,idleMode);
        using (var process = Start(worker,profile+" "+Environment.ProcessId+" --synthetic"))
        {
            var client = Client(profile,process.Id);
            var hello = await client.CallAsync<Arguments,Handshake>("Handshake",new(),default);
            if (hello.Runtime != args[1] || Environment.Version.ToString() != args[1])
                throw new Exception("Unexpected runtime: " + hello.Runtime);
            var wrong = new PipeMailSearchClient(PipeNames.ForWorker(WindowsIdentity.GetCurrent().User!.Value,
                Process.GetCurrentProcess().SessionId,profile,process.Id),Environment.ProcessId);
            try { await wrong.CallAsync<Arguments,Handshake>("Handshake",new(),default); return 9; }
            catch (UnauthorizedAccessException ex) when (ex.Message == "worker_pid_mismatch") { }
            if (hello.OutlookPid != Environment.ProcessId)
                throw new Exception("Handshake failed.");
            await VerifyClearStoreReceipt(client);
            await VerifyManualMail(client);
            if (!await client.CallAsync<Arguments,bool>("IngestBatch",new(){Messages=new[]{new Record()}},default)) return 1;
            if ((await client.CallAsync<Arguments,Card[]>("Search",new(),default)).Single().EntryId != "1") return 2;
            await client.CallAsync<Arguments,bool>("CancelSearch",new(),default);
            await CheckIdleTrim(client,process,idleMode);
            await VerifyMetadataFreshness(client);
            await VerifyCentralFilter(client);
            await VerifySourceScope(client);
            await VerifyReverseReconciliation(client);
            await VerifyFolderRelocation(client);
            var end = Stopwatch.StartNew();
            await client.CallAsync<Arguments,bool>("Shutdown",new(),default);
            if (!process.WaitForExit(1500) || process.ExitCode != 0 || end.ElapsedMilliseconds > 1500) return 3;
        }
        int repeats = args.Length > 2 ? int.Parse(args[2]) : 10;
        for (int round = 1; round <= repeats; round++)
        {
            var info = new ProcessStartInfo(Environment.ProcessPath!){UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true};
            foreach (var arg in new[]{"--host",worker,profile}) info.ArgumentList.Add(arg);
            using var host = Process.Start(info)!;
            using var orphan = Process.GetProcessById(int.Parse((await host.StandardOutput.ReadLineAsync().WaitAsync(TimeSpan.FromSeconds(10)))!));
            _ = orphan.Handle; // Retain a handle to query the exit code after its parent disappears.
            var exited = orphan.WaitForExitAsync();
            var deadline = Task.WhenAny(exited, Task.Delay(1500));
            var hostEnd = DateTime.UtcNow;
            host.Kill(); // Our synthetic host process, never Outlook.
            var firstSearch = Stopwatch.StartNew();
            using var next = Start(worker,profile+" "+Environment.ProcessId+" --synthetic");
            var restarted = Client(profile,next.Id);
            var hits = await restarted.CallAsync<Arguments,Card[]>("Search",new(),default);
            firstSearch.Stop();
            if (hits is not [{ EntryId: "1", StoreId: "synthetic" }]) return 4;
            if (await deadline != exited || orphan.ExitCode != 0) return 5;
            double previousExitMs = (orphan.ExitTime.ToUniversalTime() - hostEnd).TotalMilliseconds;
            var shutdown = Stopwatch.StartNew();
            await restarted.CallAsync<Arguments,bool>("Shutdown",new(),default);
            if (!next.WaitForExit(1500) || next.ExitCode != 0 || shutdown.Elapsed.TotalMilliseconds > 1500) return 6;
            shutdown.Stop();
            var dir = Path.Combine(Path.GetDirectoryName(worker)!,"fixtures",profile);
            if (new FileInfo(Path.Combine(dir,"index.db-wal")).Length != 0) return 7;
            Console.WriteLine("HANDOFF " + System.Text.Json.JsonSerializer.Serialize(new {
                round, firstSearchMs = firstSearch.Elapsed.TotalMilliseconds, hits = hits.Length,
                previousExitMs, previousExitCode = orphan.ExitCode, oldWithin1500Ms = true,
                nextExitMs = shutdown.Elapsed.TotalMilliseconds, nextExitCode = next.ExitCode, walBytes = 0 }));
            Console.WriteLine($"PASS restart {round} WAL=0");
        }
        Console.WriteLine("PASS worker IPC, indexing, search, cancellation, checkpoint, host termination and immediate restart");
        return 0;
    }

    static async Task VerifyClearStoreReceipt(PipeMailSearchClient client)
    {
        var request = new ClearRequest();
        if (await client.CallAsync<ClearRequest, bool>("GetClearStoreReceipt", request, default))
            throw new Exception("Unknown clear operation had a receipt.");
        var ingest = new Arguments { Messages = new[] { new Record
            { StoreId = request.StoreId, EntryId = "clear-case", Subject = "clearreceiptfixture" } } };
        await client.CallAsync<Arguments, bool>("IngestBatch", ingest, default);
        await client.CallAsync<ClearRequest, bool>("ClearStore", request, default);
        if (!await client.CallAsync<ClearRequest, bool>("GetClearStoreReceipt", request, default))
            throw new Exception("Clear transaction did not publish its receipt.");
        await client.CallAsync<Arguments, bool>("IngestBatch", ingest, default);
        await client.CallAsync<ClearRequest, bool>("ClearStore", request, default);
        var search = new Arguments { Request = new RequestData { Query = "clearreceiptfixture" } };
        if (!(await client.CallAsync<Arguments, Card[]>("Search", search, default)).Any(card => card.EntryId == "clear-case"))
            throw new Exception("Clear replay deleted a newly ingested item.");
    }

    static async Task CheckBusyShutdown(string executable)
    {
        string profile = Guid.NewGuid().ToString("N");
        using var process = Start(executable,profile+" "+Environment.ProcessId+" --synthetic");
        var client = Client(profile,process.Id);
        await client.CallAsync<Arguments,Handshake>("Handshake",new(),default);
        await client.CallAsync<Arguments,bool>("IngestBatch",new(){Messages=new[]{new Record()}},default);
        await client.CallAsync<Arguments,Card[]>("Search",new(),default);
        // Keep a reader snapshot open, and spill enough dirty pages for the WAL to grow
        // before the second transaction commits.
        string wal = Path.Combine(Path.GetDirectoryName(executable)!,"fixtures",profile,"index.db-wal");
        long startBytes = new FileInfo(wal).Length;
        string body = string.Concat(Enumerable.Repeat("synthetic outlook attachment search 安規 ",2500));
        var batch = Enumerable.Range(0,50).Select(i=>new Record { EntryId="large-"+i,BodyTop=body }).ToArray();
        var writing = client.CallAsync<Arguments,bool>("IngestBatch",new(){Messages=batch},default);
        var wait = Stopwatch.StartNew();
        while(!writing.IsCompleted && new FileInfo(wal).Length <= startBytes && wait.ElapsedMilliseconds < 5000)
            await Task.Delay(10);
        if(writing.IsCompleted || new FileInfo(wal).Length <= startBytes)
            throw new Exception("Could not observe an active synthetic WAL transaction.");
        using var readDeadline = new CancellationTokenSource(TimeSpan.FromMilliseconds(750));
        var status = client.CallAsync<Arguments,StoreStat[]>("GetStatus",new(),readDeadline.Token);
        var metadata = client.CallAsync<SyncSnapshotRequest,SyncSnapshotReply>("GetSyncState",new(),readDeadline.Token);
        var decisions = client.CallAsync<Arguments,RpcManualDecision[]>("GetManualAllows",new(),readDeadline.Token);
        await Task.WhenAll(status,metadata,decisions);
        if (status.Result.Single().Count != 1 || metadata.Result.WatermarkUtc.HasValue || decisions.Result.Length != 0)
            throw new Exception("Status or fresh metadata waited for the outstanding writer transaction.");
        await client.CallAsync<Arguments,bool>("Shutdown",new(),default);
        if(!process.WaitForExit(1500) || process.ExitCode != 0 || new FileInfo(wal).Length != 0)
            throw new Exception("Active ingestion shutdown failed.");
        try { await writing; } catch(IOException) { } catch(InvalidOperationException) { }
        string receipt = Path.Combine(Path.GetDirectoryName(wal)!,"worker-shutdown.json");
        using var shutdown = System.Text.Json.JsonDocument.Parse(File.ReadAllText(receipt));
        if (!shutdown.RootElement.GetProperty("Committed").GetBoolean() ||
            !shutdown.RootElement.GetProperty("CheckpointMs").TryGetDouble(out _))
            throw new Exception("Worker clean publication was not measured.");
        Console.WriteLine("PASS status and metadata during an active writer and interrupted ingestion shutdown WAL=0");
    }

    static async Task VerifyMetadataFreshness(PipeMailSearchClient client)
    {
        const string store = "metadata-snapshot";
        var scope = new[] { store };
        var search = new Arguments
        {
            StoreIds = scope, SearchId = "metadata", Fragment = "fresh-contact",
            Request = new RequestData { StoreIds = scope, PageSize = 1 }
        };
        var messages = new Arguments { Messages = new[]
        {
            new Record { StoreId = store, EntryId = "initial-1" },
            new Record { StoreId = store, EntryId = "initial-2" }
        }};
        await client.CallAsync<Arguments,bool>("IngestBatch",messages,default);
        var first = await client.CallAsync<Arguments,Card[]>("Search",search,default);
        var status = await client.CallAsync<Arguments,StoreStat[]>("GetStatus",search,default);
        var next = await client.CallAsync<Arguments,Card[]>("ReadNextPage",search,default);
        if (status.Single().Count != 2 || first.Single().EntryId == next.Single().EntryId)
            throw new Exception("Metadata query discarded a current cursor.");

        await client.CallAsync<Arguments,Card[]>("Search",search,default);
        messages.Messages = new[] { new Record
        {
            StoreId = store, EntryId = "newer", People = new[] { new Person
            { SmtpAddress = "fresh-contact@example.test", DisplayName = "Fresh Contact" } }
        }};
        await client.CallAsync<Arguments,bool>("IngestBatch",messages,default);
        var people = await client.CallAsync<Arguments,Person[]>("ResolvePeople",search,default);
        status = await client.CallAsync<Arguments,StoreStat[]>("GetStatus",search,default);
        if (people.Single().SmtpAddress != "fresh-contact@example.test" || status.Single().Count != 3)
            throw new Exception("Metadata query reused an obsolete cursor snapshot.");
        try
        {
            await client.CallAsync<Arguments,Card[]>("ReadNextPage",search,default);
            throw new Exception("Obsolete metadata snapshot continued serving pages.");
        }
        catch (InvalidOperationException error) when (error.Message == "unknown_cursor") { }
        await client.CallAsync<Arguments,bool>("ClearStore",new Arguments { StoreId = store },default);
        Console.WriteLine("PASS reader metadata freshness and current cursors");
    }

    static async Task CheckLostShutdownReply(string executable,bool replaceTimeout = false)
    {
        string profile = Guid.NewGuid().ToString("N");
        string directory = Path.Combine(Path.GetDirectoryName(executable)!,"fixtures",profile);
        Directory.CreateDirectory(directory);
        string previousTimeout = Path.Combine(directory,"shutdown-timeout.txt");
        File.WriteAllText(previousTimeout,"checkpoint");
        File.SetLastWriteTimeUtc(previousTimeout,DateTime.UtcNow.AddMinutes(-5));
        using var worker = Start(executable,profile+" "+Environment.ProcessId+" --synthetic");
        await Client(profile, worker.Id).CallAsync<Arguments,Handshake>("Handshake",new(),default);
        if (replaceTimeout) File.WriteAllText(previousTimeout,"current-run-timeout");
        string name = PipeNames.ForWorker(WindowsIdentity.GetCurrent().User!.Value,
            Process.GetCurrentProcess().SessionId, profile, worker.Id);
        using (var pipe = new System.IO.Pipes.NamedPipeClientStream(".",name,
            System.IO.Pipes.PipeDirection.InOut,System.IO.Pipes.PipeOptions.Asynchronous))
        {
            using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(4));
            await pipe.ConnectAsync(deadline.Token);
            var request = new { jsonrpc = "2.0", id = Guid.NewGuid().ToString("N"), method = "Shutdown", @params = new { } };
            await Frames.WriteAsync(pipe, System.Text.Json.JsonSerializer.SerializeToUtf8Bytes(request), deadline.Token);
        }
        string wal = Path.Combine(directory,"index.db-wal");
        if (!worker.WaitForExit(1500)) throw new Exception("Losing the shutdown response delayed Worker exit.");
        var walBytes = new FileInfo(wal).Length;
        bool markerPresent = File.Exists(previousTimeout);
        if (worker.ExitCode != 0 || walBytes != 0 || markerPresent != replaceTimeout)
            throw new Exception($"Unexpected shutdown outcome: exit={worker.ExitCode}, WAL={walBytes}, marker={markerPresent}, replacing={replaceTimeout}.");
        Console.WriteLine(replaceTimeout
            ? "PASS clean exit preserves timeout evidence replaced during the current run"
            : "PASS lost shutdown acknowledgement closes encrypted Worker WAL=0 and clears prior timeout evidence");
    }

    static async Task VerifySourceScope(PipeMailSearchClient client)
    {
        Task<T> Call<T>(string method,Arguments a) => client.CallAsync<Arguments,T>(method,a,default);
        var args=new Arguments {Messages=new[]{
            new Record{People=new[]{new Person()}},
            new Record{StoreId="archive",EntryId="2",People=new[]{new Person {DisplayName="Amy private alias"}}}
        }};
        await Call<bool>("IngestBatch",args);
        args.Request.StoreIds=Array.Empty<string>();
        if((await Call<Card[]>("Search",args)).Length!=0)throw new Exception("Empty source scope.");
        args.Request.StoreIds=new[]{"synthetic","archive"};
        if((await Call<Card[]>("Search",args)).Length!=2)throw new Exception("Merged sources.");
        args.StoreIds=new[]{"synthetic"};args.Fragment="private alias";
        if((await Call<Person[]>("ResolvePeople",args)).Length!=0)throw new Exception("Alias escaped source.");
        args.ReconcileId=await Call<string>("BeginReconcileFolder",args);
        args.EntryIds=Enumerable.Range(1,2000).Select(i=>i.ToString()).ToArray();
        await Call<bool>("AddReconcileEntryIds",args);
        await Call<bool>("AbortReconcileFolder",args);
        if((await Call<Card[]>("Search",args)).Length!=2)throw new Exception("Interrupted scan deleted mail.");
        args.ReconcileId=await Call<string>("BeginReconcileFolder",args);
        args.Total=1;args.Complete=true;
        try {await Call<int>("CommitReconcileFolder",args);throw new Exception("Incomplete enumeration accepted.");}
        catch(InvalidOperationException ex) when(ex.Message=="invalid_arguments") { }
        args.ReconcileId=await Call<string>("BeginReconcileFolder",args);
        args.Batches=0;args.Total=0;args.ReturnDeleted=true;
        if(await Call<int>("CommitReconcileFolder",args)!=1)throw new Exception("Complete empty folder.");
        if(!(await Call<string[]>("ReadReconcileDeleted",args)).SequenceEqual(new[]{"2"}))throw new Exception("Deleted location receipt.");
        args.Envelope=true;args.Sequence=2;args.SearchId="window-b";
        var page=await Call<Page>("Search",args);
        if(page.HasMore || page.Items.Length!=1)throw new Exception("Envelope EOF failed.");
        args.Sequence=1;args.SearchId="window-a";
        foreach(string op in new[]{"Search","CancelSearch","ReadNextPage"})
        {
            try {await Call<object>(op,args);throw new Exception("Stale request accepted.");}
            catch(InvalidOperationException ex) when(ex.Message=="stale_search") { }
        }
        var wide=new Arguments();
        const int count=220;
        string folder=new string('林',12000);
        for(int i=0;i<count;i+=20)
        {
            wide.Messages=Enumerable.Range(i,20).Select(n=>new Record { StoreId="wide",EntryId=n.ToString(),
                Subject="widepage",FolderPath=folder }).ToArray();
            await Call<bool>("IngestBatch",wide);
        }
        wide.Messages=Array.Empty<Record>();
        wide.Request=new RequestData {Query="widepage",StoreIds=new[]{"wide"},SortOrder="newest",InitialCount=count};
        wide.Envelope=true;wide.Sequence=3;wide.SearchId="large";
        var first=await Call<Page>("Search",wide);
        if(first.Items.Length>=count || !first.HasMore)throw new Exception("Byte budget did not split the response.");
        var received=first.Items.ToList();
        while(first.HasMore)
        {
            first=await Call<Page>("ReadNextPage",wide);
            received.AddRange(first.Items);
        }
        if(!received.Select(c=>c.EntryId).SequenceEqual(Enumerable.Range(0,count).Select(n=>n.ToString())))
            throw new Exception("Split frame cursor lost order.");
        Console.WriteLine("PASS bounded replay with escaped UTF-8 JSON and exact HasMore");
        Console.WriteLine("PASS multi-source search, scoped aliases, aborted and complete folder inventories");
    }

    static async Task VerifyFolderRelocation(PipeMailSearchClient client)
    {
        const string store = "relocate-exchange", otherStore = "relocate-pst";
        const string oldRoot = "Root/Project", newRoot = "Root/Renamed", subject = "relocationverify";
        Task<T> Call<T>(string method, Arguments args) => client.CallAsync<Arguments,T>(method,args,default);
        Task<Card[]> Search(string source, string? folder = null) => Call<Card[]>("Search",new()
        {
            Request = new() { StoreIds = new[] { source }, FolderPathPrefix = folder, Query = subject }
        });
        Record Mail(string entry, string path, string source = store) => new()
        {
            StoreId = source, EntryId = entry, FolderPath = path, Subject = subject,
            BodyTop = "Existing content", BodyQuoted = "Existing quoted content"
        };

        var live = Mail("live", oldRoot);
        live.People = new[] { new Person { SmtpAddress = "moved@example.test" } };
        var child = Mail("child", oldRoot + "/Child");
        var removed = Mail("excluded", oldRoot + "/Excluded");
        removed.People = new[] { new Person { DisplayName = "Excluded contact", SmtpAddress = "excluded@example.test" } };
        var restricted = Mail("restricted", oldRoot);
        restricted.ClassificationState = "RESTRICTED";
        await Call<bool>("IngestBatch", new()
        {
            Messages = new[] { live, child, removed, restricted, Mail("gone", oldRoot), Mail("sibling", oldRoot + "1"),
                Mail("moved-independently", "Another/Folder"), Mail("live", oldRoot, otherStore) }
        });

        var before = (await Search(store, oldRoot)).ToDictionary(card => card.EntryId, card => card.DocId);
        if (before.Count != 4) throw new Exception("Relocation fixture is wrong.");
        var move = new Arguments { StoreId = store, OldFolderPath = @"Root\Project\" };
        move.RelocationId = await Call<string>("BeginFolderRelocation", move);
        move.FolderPath = newRoot;
        move.EntryIds = new[] { "live" };
        await Call<bool>("AddFolderRelocationEntries", move);
        if ((await Search(store, oldRoot)).Length != 4 || (await Search(store, newRoot)).Length != 0)
            throw new Exception("Uncommitted changes leaked into a search snapshot.");
        await Call<bool>("AbortFolderRelocation", move);

        move.RelocationId = await Call<string>("BeginFolderRelocation", move);
        await Call<bool>("AddFolderRelocationEntries", move);
        move.Complete = true;
        move.Batches = 1;
        move.Total = 2;
        try { await Call<RelocationReceipt>("RelocateFolderEntries", move); throw new Exception("Incomplete relocation accepted."); }
        catch (InvalidOperationException error) when (error.Message == "invalid_arguments") { }
        if ((await Search(store, oldRoot)).Length != 4) throw new Exception("Incomplete relocation changed the index.");

        var inventory = new Arguments { StoreId = store, FolderPath = "Another/Folder" };
        inventory.ReconcileId = await Call<string>("BeginReconcileFolder", inventory);
        move.RelocationId = await Call<string>("BeginFolderRelocation", move);
        await Call<bool>("AbortReconcileFolder", inventory);

        move.EntryIds = Enumerable.Range(0, 1997).Select(i => "unknown-" + i)
            .Concat(new[] { "live", "restricted", "moved-independently" }).ToArray();
        await Call<bool>("AddFolderRelocationEntries", move);
        move.Sequence++;
        move.FolderPath = newRoot + "/Child";
        move.EntryIds = new[] { "child" };
        await Call<bool>("AddFolderRelocationEntries", move);
        move.Sequence++;
        move.FolderPath = newRoot + "/Excluded";
        move.EntryIds = new[] { "excluded" };
        move.Excluded = true;
        await Call<bool>("AddFolderRelocationEntries", move);
        move.Batches = 3;
        move.Total = 2002;

        var cursor = new Arguments { SearchId = "old-relocation-cursor", Sequence = 4, Envelope = true,
            Request = new() { StoreIds = new[] { store }, FolderPathPrefix = oldRoot, Query = subject, PageSize = 1 } };
        if (!(await Call<Page>("Search", cursor)).HasMore) throw new Exception("Old relocation cursor was not retained.");
        var receipt = await Call<RelocationReceipt>("RelocateFolderEntries", move);
        if (receipt.Updated != 3 || receipt.Removed != 2) throw new Exception("Incorrect relocation receipt.");
        try { await Call<Page>("ReadNextPage", cursor); throw new Exception("Relocation left an old snapshot open."); }
        catch (InvalidOperationException error) when (error.Message == "unknown_cursor") { }

        var after = (await Search(store, newRoot)).ToDictionary(card => card.EntryId);
        if (after.Count != 2 || after["live"].DocId != before["live"] || after["child"].DocId != before["child"] ||
            after["live"].FolderPath != newRoot || after["child"].FolderPath != newRoot + "/Child" ||
            (await Search(store, oldRoot)).Length != 0 || (await Search(store, oldRoot + "1")).Single().EntryId != "sibling" ||
            (await Search(store, "Another/Folder")).Single().EntryId != "moved-independently" ||
            (await Search(otherStore, oldRoot)).Single().EntryId != "live")
            throw new Exception("Relocation identity, hierarchy, or source isolation failed.");
        var contact = new Arguments { StoreIds = new[] { store }, Fragment = "excluded@example.test" };
        if ((await Call<Person[]>("ResolvePeople", contact)).Length != 0)
            throw new Exception("Excluded folder left a contact suggestion.");

        move.Sequence = 0;
        move.Excluded = false;
        move.FolderPath = newRoot;
        move.EntryIds = new[] { "live", "restricted" };
        move.RelocationId = await Call<string>("BeginFolderRelocation", move);
        await Call<bool>("AddFolderRelocationEntries", move);
        move.Sequence = 1;
        move.FolderPath = newRoot + "/Child";
        move.EntryIds = new[] { "child" };
        await Call<bool>("AddFolderRelocationEntries", move);
        move.Batches = 2;
        move.Total = 3;
        receipt = await Call<RelocationReceipt>("RelocateFolderEntries", move);
        if (receipt.Updated != 0 || receipt.Removed != 0) throw new Exception("Relocation replay was not idempotent.");

        move = new() { StoreId = store, OldFolderPath = newRoot, ExcludedSubtree = true, Complete = true };
        move.RelocationId = await Call<string>("BeginFolderRelocation", move);
        if ((await Search(store, newRoot)).Length != 2) throw new Exception("Exclusion changed data before commit.");
        receipt = await Call<RelocationReceipt>("RelocateFolderEntries", move);
        if (receipt.Updated != 0 || receipt.Removed != 3 || (await Search(store, newRoot)).Length != 0 ||
            (await Search(otherStore, oldRoot)).Single().EntryId != "live")
            throw new Exception("Whole-folder exclusion was not isolated.");
        Console.WriteLine("PASS transactional folder relocation, replay, preserved doc IDs, subtree exclusions, and cursor invalidation");
    }

    static PipeMailSearchClient Client(string profile,int worker) =>
        new(PipeNames.ForWorker(WindowsIdentity.GetCurrent().User!.Value,Process.GetCurrentProcess().SessionId,profile,worker),worker);
}
