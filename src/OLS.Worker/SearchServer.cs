using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Text.Json;
using System.Diagnostics;
using System.Globalization;
using Microsoft.Data.Sqlite;
using Microsoft.Win32.SafeHandles;
using OLS.Core;
using OLS.Protocol;
using OLS.Storage;

namespace OLS.Worker;

internal sealed class SearchServer : IDisposable
{
    private readonly MailIndexRepository _writer, _reader, _metadata;
    private string? _labelPolicyPath;
    private LabelPolicyState _labelPolicy = new();
    private long _searchPolicyEpoch;
    private readonly SqliteConnection _writerConnection, _readerConnection, _metadataConnection;
    private readonly Func<CancellationToken, SqliteConnection> _openCountConnection;
    private readonly IdleCacheMaintenance _idleCache;
    private long _cacheTrimPasses, _writeVersion, _searchVersion, _walWriteVersion, _checkpointVersion;
    private long _idleGcRequests, _idleWorkingSetTrims;
    private int _idleSqliteError;
    private long _committedMailVersion;
    private long _optimizedVersion;
    private readonly IdleMemoryMode _idleMemoryMode;
    private readonly int _idleReaderCacheKiB;
    private int _readerCacheKiB = 65536, _shutdownRequested;
    private readonly SemaphoreSlim _reads = new(1,1), _writes = new(1,1), _metadataReads = new(1,1);
    private readonly SemaphoreSlim _ordinaryRequests = new(8,8), _controlRequests = new(2,2), _countRequests = new(1,1), _statusRequests = new(1,1);
    private readonly object _tokens = new();
    private readonly CancellationTokenSource _stop;
    private readonly int _host;
    private readonly bool _benchmark;
    private MailSearchSession? _session;
    private CancellationTokenSource? _query;
    private string? _searchId;
    private long _sequence;
    private readonly Queue<MailSearchResult> _spill = new();
    private const int FrameBudget = 12 * 1024 * 1024;
    private sealed class SearchFault(string code) : Exception(code) { }
    private string? _deletedInventory;
    private IReadOnlyList<string> _deleted = Array.Empty<string>();

    // A single authenticated Outlook host issues each RPC on a fresh pipe.
    private sealed class FolderInventory(string store,string folder,long? confirmationVersion)
    {
        public string Store { get; } = store;
        public string Folder { get; } = folder;
        public HashSet<string> Entries { get; } = new(StringComparer.Ordinal);
        public int NextBatch { get; set; }
        public long? ConfirmationVersion { get; } = confirmationVersion;
    }
    private readonly Dictionary<string,FolderInventory> _inventories = new();

    private sealed class PreparedReconciliation(string store, string folder,
        IReadOnlyList<string> missing, IReadOnlyList<string> removals, long? confirmationVersion)
    {
        public string Store { get; } = store;
        public string Folder { get; } = folder;
        public IReadOnlyList<string> Missing { get; } = missing;
        public IReadOnlyList<string> Removals { get; } = removals;
        public HashSet<string> UncheckedRemovals { get; } = new(removals, StringComparer.Ordinal);
        public List<(string[] Entries, IReadOnlyList<string> Deleted)> Batches { get; } = new();
        public long? ConfirmationVersion { get; set; } = confirmationVersion;
    }

    private readonly Dictionary<string,PreparedReconciliation> _preparedReconciliations = new();

    private sealed class FolderRelocation(string id, string store, string oldPath, bool excluded)
    {
        public string Id { get; } = id;
        public string Store { get; } = store;
        public string OldPath { get; } = oldPath;
        public bool Excluded { get; } = excluded;
        public Dictionary<string, string?> Destinations { get; } = new(StringComparer.Ordinal);
        public int NextBatch { get; set; }
    }

    private FolderRelocation? _relocation;

    internal SearchServer(SqliteConnection writer,SqliteConnection reader,SqliteConnection metadata,
        Func<CancellationToken, SqliteConnection> openCountConnection,CancellationTokenSource stop,int host,
        bool benchmark=false,IdleMemoryMode idleMemoryMode=IdleMemoryMode.CachesOnly,
        int idleReaderCacheKiB=WorkerProcessPriority.DefaultIdleReaderCacheKiB)
    {
        _writerConnection = writer;
        _readerConnection = reader;
        _metadataConnection = metadata;
        _openCountConnection = openCountConnection;
        _writer = new(writer);
        _reader = new(reader);
        _metadata = new(metadata);
        _stop = stop;
        _host = host;
        _benchmark = benchmark;
        _idleMemoryMode = idleMemoryMode;
        _idleReaderCacheKiB = idleReaderCacheKiB;
        _idleCache = new IdleCacheMaintenance(MaintainIdleConnections);
    }

    internal void ConfigureLabelPolicy(string path)
    {
        _labelPolicy = _writer.UpdateLabelPolicy(MailLabelPolicySnapshot.Load(path));
        _labelPolicyPath = path;
    }

    private async Task<LabelPolicyState> RefreshLabelPolicy(CancellationToken token)
    {
        if (_labelPolicyPath == null) return Volatile.Read(ref _labelPolicy);
        var state = Volatile.Read(ref _labelPolicy);
        if (state.Matches(MailLabelPolicySnapshot.Load(_labelPolicyPath))) return state;

        await _writes.WaitAsync(token).ConfigureAwait(false);
        try
        {
            token.ThrowIfCancellationRequested();
            state = Volatile.Read(ref _labelPolicy);
            var snapshot = MailLabelPolicySnapshot.Load(_labelPolicyPath);
            if (state.Matches(snapshot)) return state;
            var updated = _writer.UpdateLabelPolicy(snapshot);
            Interlocked.Increment(ref _writeVersion); // Prior search snapshots can no longer reveal candidates.
            _walWriteVersion++;
            Volatile.Write(ref _labelPolicy, updated);
            return updated;
        }
        finally { _writes.Release(); }
    }

    private void MaintainIdleConnections()
    {
        bool StillIdle() => !_stop.IsCancellationRequested && _idleCache.Mode == WorkerResourceMode.Idle;
        bool trimmed = false;
        // Take locks in the same order as ClearStore and skip maintenance if work is active.
        if (!_writes.Wait(0)) return;
        try
        {
            if (!_reads.Wait(0)) return;
            try
            {
                if (!StillIdle()) return;
                Volatile.Write(ref _idleSqliteError, 0);
                using var writer = _writerConnection.CreateCommand();
                if (!_benchmark && _checkpointVersion != _walWriteVersion)
                {
                    try { OptimizeAfterChanges(writer); }
                    catch (SqliteException error)
                    {
                        Volatile.Write(ref _idleSqliteError, error.SqliteErrorCode);
                        writer.Parameters.Clear();
                    }
                    if (!StillIdle()) return;
                    writer.CommandText = "PRAGMA wal_checkpoint(PASSIVE)";
                    using var result = writer.ExecuteReader();
                    if (result.Read() && result.GetInt32(0) == 0 && result.GetInt32(1) == result.GetInt32(2))
                        _checkpointVersion = _walWriteVersion;
                }
                if (!StillIdle()) return;
                SetReaderCache();
                writer.CommandText = "PRAGMA shrink_memory";
                writer.ExecuteNonQuery();
                using var reader = _readerConnection.CreateCommand();
                reader.Transaction = _session?.Transaction;
                reader.CommandText = "PRAGMA shrink_memory";
                reader.ExecuteNonQuery();
                trimmed = true;
                if (StillIdle() && _metadataReads.Wait(0))
                {
                    try
                    {
                        using var metadata = _metadataConnection.CreateCommand();
                        metadata.CommandText = "PRAGMA shrink_memory";
                        metadata.ExecuteNonQuery();
                    }
                    finally { _metadataReads.Release(); }
                }
            }
            catch (SqliteException error) { Volatile.Write(ref _idleSqliteError, error.SqliteErrorCode); }
            finally { _reads.Release(); }
        }
        finally { _writes.Release(); }
        if (!trimmed) return;

        // Collect and trim outside the database locks so a wake request can enter immediately.
        if ((_idleMemoryMode & IdleMemoryMode.Gen2) != 0 && StillIdle())
        {
            GC.Collect(2, GCCollectionMode.Optimized, blocking: false);
            Interlocked.Increment(ref _idleGcRequests);
        }
        if ((_idleMemoryMode & IdleMemoryMode.WorkingSet) != 0 && StillIdle() && WorkerProcessPriority.TrimOwnWorkingSet())
            Interlocked.Increment(ref _idleWorkingSetTrims);
        Interlocked.Increment(ref _cacheTrimPasses);
    }

    private void OptimizeAfterChanges(SqliteCommand command)
    {
        if (_optimizedVersion == _committedMailVersion) return;
        _optimizedVersion = _committedMailVersion;
        long now = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
        command.CommandText = "SELECT value FROM index_meta WHERE key='last_idle_optimize_utc'";
        if (command.ExecuteScalar() is string lastValue &&
            long.TryParse(lastValue, NumberStyles.None, CultureInfo.InvariantCulture, out long last) &&
            (last > now || now - last < 86400)) return;
        command.CommandText = "PRAGMA optimize";
        command.ExecuteNonQuery();
        command.CommandText = @"INSERT INTO index_meta(key,value) VALUES('last_idle_optimize_utc',$time)
ON CONFLICT(key) DO UPDATE SET value=excluded.value";
        command.Parameters.AddWithValue("$time", now.ToString(CultureInfo.InvariantCulture));
        command.ExecuteNonQuery();
        command.Parameters.Clear();
    }

    private void SetReaderCache()
    {
        int size = _idleCache.Mode switch
        {
            WorkerResourceMode.Interactive => 65536,
            WorkerResourceMode.Throttled => 24576,
            WorkerResourceMode.Balanced => 32768,
            _ => _idleReaderCacheKiB
        };
        if (size == _readerCacheKiB) return;
        using var command = _readerConnection.CreateCommand();
        command.Transaction = _session?.Transaction;
        command.CommandText = "PRAGMA cache_size = -" + size.ToString(CultureInfo.InvariantCulture);
        command.ExecuteNonQuery();
        Volatile.Write(ref _readerCacheKiB, size);
    }

    [DllImport("kernel32.dll",SetLastError=true)]
    private static extern bool GetNamedPipeClientProcessId(SafePipeHandle pipe,out uint pid);

    internal async Task Run(string name)
    {
        const int pipeInstances = 12;
        using var connections = new SemaphoreSlim(pipeInstances,pipeInstances);
        var running = new HashSet<Task>();
        var handlersGate = new object();
        try
        {
            // Reserve capacity beyond the ordinary RPC lane and continuously repost two accepts.
            await Task.WhenAll(Listen(),Listen());
        }
        finally
        {
            Task[] remaining;
            lock (handlersGate) remaining = running.ToArray();
            await Task.WhenAll(remaining);
        }

        async Task Listen()
        {
            try
            {
                while (!_stop.IsCancellationRequested)
                {
                    await connections.WaitAsync(_stop.Token);
                    NamedPipeServerStream? pipe = null;
                    try
                    {
                        pipe = new NamedPipeServerStream(name,PipeDirection.InOut,pipeInstances,PipeTransmissionMode.Byte,
                            PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
                        await pipe.WaitForConnectionAsync(_stop.Token);
                    }
                    catch
                    {
                        pipe?.Dispose();
                        connections.Release();
                        throw;
                    }
                    var task = Task.Run(async () =>
                    {
                        try { await Serve(pipe); }
                        finally { connections.Release(); }
                    });
                    lock (handlersGate) running.Add(task);
                    _ = task.ContinueWith(completed =>
                    {
                        lock (handlersGate) running.Remove(completed);
                    }, CancellationToken.None, TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default);
                }
            }
            catch (OperationCanceledException) when (_stop.IsCancellationRequested) { }
            catch
            {
                _stop.Cancel();
                throw;
            }
        }
    }

    private async Task Serve(NamedPipeServerStream pipe)
    {
        using (pipe)
        {
            try
            {
                if (!GetNamedPipeClientProcessId(pipe.SafePipeHandle,out uint pid) || pid != _host) return;
                byte[] frame;
                using (var receive = CancellationTokenSource.CreateLinkedTokenSource(_stop.Token))
                {
                    receive.CancelAfter(TimeSpan.FromSeconds(5));
                    frame = await Frames.ReadAsync(pipe,receive.Token);
                }
                using var document = JsonDocument.Parse(frame);
                var root = document.RootElement;
                string? id = root.GetProperty("id").GetString();
                if (root.GetProperty("jsonrpc").GetString() != "2.0" || !Guid.TryParseExact(id,"N",out _)) return;
                string method = root.GetProperty("method").GetString() ?? "";
                if (method == "Shutdown")
                {
                    if (root.GetProperty("params").ValueKind != JsonValueKind.Object ||
                        Interlocked.Exchange(ref _shutdownRequested, 1) != 0) return;
                    _idleCache.Stop();
                    // Let the host read the acknowledgement even as the other requests cancel.
                    using var acknowledgement = new CancellationTokenSource(TimeSpan.FromMilliseconds(100));
                    _stop.Cancel();
                    await Frames.WriteAsync(pipe, JsonSerializer.SerializeToUtf8Bytes(new { jsonrpc = "2.0", id, result = true }),
                        acknowledgement.Token);
                    return;
                }
                if (Volatile.Read(ref _shutdownRequested) != 0) return;
                byte[] response;
                var admission = method switch
                {
                    "Handshake" or "CancelSearch" => _controlRequests,
                    "CountCentralFilterMatches" => _countRequests,
                    "GetStatus" => _statusRequests,
                    _ => _ordinaryRequests
                };
                if (!admission.Wait(0)) response = ErrorResponse(id,"server_busy","admission",0,0);
                else
                {
                    try
                    {
                        using var execution = CancellationTokenSource.CreateLinkedTokenSource(_stop.Token);
                        execution.CancelAfter(ExecutionBudget(method));
                        var timing = new DispatchTiming();
                        try
                        {
                            bool foreground = method is "Search" or "ReadNextPage" or "ResolvePeople" or "GetCentralFilterMatches";
                            bool activity = method != "Handshake";
                            using var finished = method is "GetCentralFilterMatches" or "CountCentralFilterMatches" or "GetStatus"
                                ? new CancellationTokenSource() : null;
                            var disconnect = finished == null ? null : CancelOnClientDisconnect(pipe, execution, finished.Token);
                            if (activity) _idleCache.Enter(foreground);
                            try
                            {
                                bool reveals = method is "Search" or "ReadNextPage" or "ResolvePeople" or "GetStatus"
                                    or "GetMailIndexStatus" or "GetCentralFilterMatches" or "CountCentralFilterMatches";
                                bool requiresValidPolicy = reveals && method is not ("GetStatus" or "GetMailIndexStatus") ||
                                    method is "IngestBatch" or "CommitManualAllowBatch" or "RevokeManualAllowBatch";
                                if (method == "IngestBatch") timing.Mark("policy");
                                var policy = _labelPolicyPath != null && (reveals || requiresValidPolicy || method == "SaveSyncState")
                                    ? await RefreshLabelPolicy(execution.Token) : null;
                                if (requiresValidPolicy && policy != null && !policy.CanIndex)
                                    throw new SearchFault("label_policy_unavailable");
                                object? result = await Dispatch(method,root.GetProperty("params"),frame.Length,execution.Token,timing);
                                // A completed commit still has a valid result at the deadline boundary.
                                response = JsonSerializer.SerializeToUtf8Bytes(new { jsonrpc="2.0",id,result });
                                if (reveals && policy != null &&
                                    (await RefreshLabelPolicy(execution.Token)).Epoch != policy.Epoch)
                                    throw new SearchFault("label_policy_changed");
                            }
                            finally
                            {
                                if (activity) _idleCache.Leave(foreground);
                                if (finished != null)
                                {
                                    finished.Cancel();
                                    await disconnect!;
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            string message = ex switch
                            {
                                SearchFault => ex.Message,
                                InvalidOperationException { Message: "ingest_receipt_mismatch" or "ingest_receipt_expired" or "label_policy_changed" } => ex.Message,
                                OperationCanceledException when execution.IsCancellationRequested => "deadline_exceeded",
                                SqliteException { SqliteErrorCode: 9 } when execution.IsCancellationRequested => "deadline_exceeded",
                                OperationCanceledException => "cancelled",
                                ArgumentException or KeyNotFoundException or JsonException => "invalid_arguments",
                                _ => "operation_failed"
                            };
                            response = ErrorResponse(id,message,timing.Phase,timing.QueueMilliseconds,timing.ExecutionMilliseconds,timing.Subphase,timing.SubphaseMs);
                        }
                    }
                    finally { admission.Release(); }
                }
                using var reply = CancellationTokenSource.CreateLinkedTokenSource(_stop.Token);
                reply.CancelAfter(TimeSpan.FromSeconds(2));
                await Frames.WriteAsync(pipe,response,reply.Token);
            }
            catch (Exception) { /* Broken connection, malformed frame or shutdown. Never log contents. */ }
        }
    }

    private static async Task CancelOnClientDisconnect(NamedPipeServerStream pipe,
        CancellationTokenSource execution, CancellationToken finished)
    {
        // Each request has its own pipe. An EOF while a read-only projection is
        // running means the pane cancelled it and abandoned the response.
        try { await pipe.ReadExactlyAsync(new byte[1], finished); }
        catch (OperationCanceledException) when (finished.IsCancellationRequested) { return; }
        catch (IOException) { }
        if (!finished.IsCancellationRequested) execution.Cancel();
    }

    private static byte[] ErrorResponse(string? id,string message,string phase,double queueMs,double executionMs,
        string? subphase = null, double? subphaseMs = null) =>
        JsonSerializer.SerializeToUtf8Bytes(new { jsonrpc="2.0",id,error=new {code=-32000,message,phase,queueMs,executionMs,subphase,subphaseMs} });

    private static TimeSpan ExecutionBudget(string method) => TimeSpan.FromSeconds(method switch
    {
        "Handshake" or "GetLabelPolicyState" or "GetManualAllows" or "GetMailIndexStatus" or "GetSyncState" or "GetClearStoreReceipt" or "GetIngestReceipt" => 4,
        "Search" or "ReadNextPage" or "ResolvePeople" or "CancelSearch" or "GetCentralFilterMatches" => 15,
        "GetStatus" => 3,
        "CountCentralFilterMatches" => 10,
        _ => 30
    });

    private readonly struct GateLease : IDisposable
    {
        private readonly SemaphoreSlim _gate;
        internal GateLease(SemaphoreSlim gate) => _gate = gate;
        public void Dispose() => _gate.Release();
    }

    private sealed class DispatchTiming
    {
        private readonly long _started = Stopwatch.GetTimestamp();
        private long _queued;
        private long _subphaseStarted;
        internal string? Subphase { get; private set; }
        internal double? SubphaseMs => Subphase == null ? null : Stopwatch.GetElapsedTime(_subphaseStarted).TotalMilliseconds;

        internal void Mark(string name)
        {
            Subphase = name;
            _subphaseStarted = Stopwatch.GetTimestamp();
        }
        internal string Phase { get; private set; } = "execute";
        internal double QueueMilliseconds => 1000d * _queued / Stopwatch.Frequency;
        internal double ExecutionMilliseconds => Math.Max(0,Stopwatch.GetElapsedTime(_started).TotalMilliseconds - QueueMilliseconds);

        internal async ValueTask<GateLease> EnterAsync(SemaphoreSlim gate,CancellationToken token)
        {
            Phase = "queue";
            long started = Stopwatch.GetTimestamp();
            try { await gate.WaitAsync(token); }
            finally { _queued += Stopwatch.GetTimestamp() - started; }
            Phase = "execute";
            return new GateLease(gate);
        }

        internal GateLease Enter(SemaphoreSlim gate,CancellationToken token)
        {
            Phase = "queue";
            long started = Stopwatch.GetTimestamp();
            try { gate.Wait(token); }
            finally { _queued += Stopwatch.GetTimestamp() - started; }
            Phase = "execute";
            return new GateLease(gate);
        }
    }

    private async Task<object?> Dispatch(string method,JsonElement args,int frameLength,CancellationToken token,DispatchTiming timing)
    {
        string[]? Stores() => args.TryGetProperty("StoreIds",out var values) ? Decode<string[]?>(values) : null;
        string Field(string name) => args.GetProperty(name).GetString() ?? throw new ArgumentException(name);
        bool envelope = args.TryGetProperty("Envelope",out var opted) && opted.GetBoolean();
        long sequence = envelope ? args.GetProperty("Sequence").GetInt64() : 0;
        switch (method)
        {
            case "Handshake": return new { Version=1, LabelPolicyVersion=MailLabelPolicySnapshot.ProtocolVersion,
                OutlookPid=_host, Runtime=Environment.Version.ToString(),
                CacheTrimPasses=Interlocked.Read(ref _cacheTrimPasses), ResourceMode=_idleCache.Mode.ToString(),
                ReaderCacheKiB=Volatile.Read(ref _readerCacheKiB), ConfiguredIdleReaderCacheKiB=_idleReaderCacheKiB,
                IdleMemoryMode=_idleMemoryMode.ToString(), IdleWorkingSetTrimRequested=(_idleMemoryMode & IdleMemoryMode.WorkingSet) != 0,
                IdleGcRequests=Interlocked.Read(ref _idleGcRequests), IdleWorkingSetTrims=Interlocked.Read(ref _idleWorkingSetTrims),
                IdleSqliteError=Volatile.Read(ref _idleSqliteError) };
            case "GetLabelPolicyState": return await RefreshLabelPolicy(token);
            case "OpenMailNotification": return true;
            case "CancelSearch":
                string cancelledId = Field("SearchId");
                lock (_tokens)
                {
                    if (envelope && sequence < _sequence) throw new SearchFault("stale_search");
                    if (envelope) _sequence = sequence;
                    if (_searchId == cancelledId) _query?.Cancel();
                }
                using (await timing.EnterAsync(_reads,token)) if (_searchId == cancelledId) DisposeSearch();
                return true;
            case "Search": case "ReadNextPage":
                long measureStarted = envelope && args.TryGetProperty("Measure", out var measure) && measure.ValueKind == JsonValueKind.True
                    ? Stopwatch.GetTimestamp() : 0;
                using (await timing.EnterAsync(_reads,token))
                {
                    token.ThrowIfCancellationRequested();
                    SetReaderCache();
                    string id = Field("SearchId");
                    int? initial = null;
                    if (method == "Search")
                    {
                        var request = Decode<MailSearchRequest>(args.GetProperty("Request"));
                        initial = request.InitialCount;
                        if (envelope && (sequence <= 0 || request.PageSize > 5000 ||
                            initial < request.PageSize || initial > 5000)) throw new ArgumentException("Invalid page.");
                        lock (_tokens)
                        {
                            if (envelope && sequence <= _sequence) throw new SearchFault("stale_search");
                            if (envelope) _sequence = sequence;
                        }
                        DisposeSearch();
                        _searchVersion = Interlocked.Read(ref _writeVersion);
                        _searchPolicyEpoch = Volatile.Read(ref _labelPolicy).Epoch;
                        _session = _reader.OpenSearch(request);
                        lock (_tokens) { _query = new(); _searchId = id; }
                    }
                    if (envelope && sequence < _sequence) throw new SearchFault("stale_search");
                    if (_session == null || id != _searchId) throw new SearchFault("unknown_cursor");
                    if (_searchPolicyEpoch != Volatile.Read(ref _labelPolicy).Epoch)
                    {
                        DisposeSearch();
                        throw new SearchFault("stale_search");
                    }
                    using var cancellation = CancellationTokenSource.CreateLinkedTokenSource(token,_query!.Token);
                    try
                    {
                        if (envelope) return ReadEnvelope(initial ?? _session.PageSize,cancellation.Token,measureStarted);
                        var rows = _session.ReadPage(cancellation.Token);
                        if (rows.Count == 0) DisposeSearch();
                        return rows;
                    }
                    catch { DisposeSearch(); throw; }
                }
            case "GetStatus":
            {
                using var connection = _openCountConnection(token);
                using var interrupt = token.Register(() => SQLitePCL.raw.sqlite3_interrupt(connection.Handle!));
                token.ThrowIfCancellationRequested();
                return new MailIndexRepository(connection).GetIndexStats(Stores())
                    .Select(s => new {s.StoreId,s.Count,s.EarliestUtc}).ToArray();
            }
            case "ResolvePeople":
                using (await timing.EnterAsync(_reads,token))
                {
                    token.ThrowIfCancellationRequested();
                    if (_session != null && _searchVersion != Interlocked.Read(ref _writeVersion))
                        DisposeSearch();
                    SetReaderCache();
                    using var interrupt = token.Register(() => SQLitePCL.raw.sqlite3_interrupt(_readerConnection.Handle!));
                    token.ThrowIfCancellationRequested();
                    return _reader.ResolvePeople(Field("Fragment"), Stores(), 10, _session?.Transaction);
                }
        }
        if (_benchmark) throw new ArgumentException("Benchmark is read-only.");
        switch (method)
        {
            case "CountCentralFilterMatches":
            {
                // An exact count may still read many bodies. Its connection is opened on
                // demand and closed before releasing this separate RPC admission slot.
                var request = Decode<CentralFilterRequest>(args);
                using var countConnection = _openCountConnection(token);
                return new MailIndexRepository(countConnection).CountCentralFilterMatches(request, token);
            }
            case "GetManualAllows":
            case "GetMailIndexStatus":
            case "GetSyncState":
            case "GetClearStoreReceipt":
            case "GetIngestReceipt":
            case "GetCentralFilterMatches":
                // This lane sees committed changes without sharing either the writer gate
                // or the pagination snapshot retained on the search connection.
                using (await timing.EnterAsync(_metadataReads,token))
                {
                    var handle = _metadataConnection.Handle!;
                    using var interrupt = token.Register(() => SQLitePCL.raw.sqlite3_interrupt(handle));
                    token.ThrowIfCancellationRequested();
                    return DispatchMetadata();
                }
        }
        using (await timing.EnterAsync(_writes,token))
        {
            // Interrupt long native statements as well as the managed loops between them.
            var handle = _writerConnection.Handle!;
            using var interrupt = token.Register(() => SQLitePCL.raw.sqlite3_interrupt(handle));
            token.ThrowIfCancellationRequested();
            var changes = SQLitePCL.raw.sqlite3_total_changes(handle);
            bool completed = false;
            try
            {
                var result = DispatchWriter();
                completed = true;
                return result;
            }
            finally
            {
                if (SQLitePCL.raw.sqlite3_total_changes(handle) != changes)
                {
                    _walWriteVersion++;
                    // An interrupted transaction may conservatively expire a reader snapshot.
                    // Only known successful mail writes make query statistics eligible for refresh.
                    if (method != "SaveSyncState" && method != "ScrubDeletedContent")
                    {
                        Interlocked.Increment(ref _writeVersion);
                        if (completed) _committedMailVersion++;
                    }
                }
            }
        }

        object? DispatchMetadata()
        {
            switch (method)
            {
                case "GetManualAllows": return _metadata.GetManualAllows(Field("StoreId"),
                    args.TryGetProperty("AfterEntry",out var after) ? after.GetString() : null,500);
                case "GetMailIndexStatus": return _metadata.GetMailIndexStatus(Decode<MailLocation[]>(args.GetProperty("Locations")),
                    args.TryGetProperty("OperationId",out var op) && op.ValueKind == JsonValueKind.String ? Guid.Parse(op.GetString()!) : null);
                case "GetSyncState":
                {
                    var state = _metadata.GetSyncSnapshot(Field("StoreId"),Field("FolderEntryId"));
                    return new { state.WatermarkUtc, state.LastFullReconcileUtc, state.BodyStripperVersion, state.ReverseReconciled,
                        state.PolicyEpoch };
                }
                case "GetClearStoreReceipt": return _metadata.HasClearStoreReceipt(Field("StoreId"), ParseClearOperation(Field("OperationId")));
                case "GetIngestReceipt": return _metadata.GetIngestReceipt(ParseIngestOperation(Field("OperationId")), Field("PayloadSha256"));
                case "GetCentralFilterMatches":
                {
                    var request = Decode<CentralFilterRequest>(args);
                    var matches = _metadata.GetCentralFilterMatches(request, token);
                    matches.WorkerQueueMs = timing.QueueMilliseconds;
                    // A JSON string can need six bytes per UTF-16 code unit in the pipe reply.
                    long worstCaseBytes = matches.Items.Sum(mail => 256L + 6L * (mail.StoreId.Length + (long)mail.EntryId.Length +
                        (mail.InternetMessageId?.Length ?? 0) + mail.Subject.Length));
                    if (worstCaseBytes > FrameBudget - 256) throw new SearchFault("result_too_large");
                    return matches;
                }
                default: throw new ArgumentException("Unknown metadata method.");
            }
        }

        object DispatchWriter()
        {
            switch (method)
            {
                case "IngestBatch":
                {
                    timing.Mark("decode");
                    JsonElement messages = args.GetProperty("Messages");
                    // Legacy manual preview/sync envelopes can already carry OperationId.
                    // The digest opts into the authenticated, immutable ingestion payload.
                    if (args.TryGetProperty("PayloadSha256",out _))
                    {
                        var operation = ParseIngestOperation(Field("OperationId"));
                        string expected = Field("PayloadSha256");
                        byte[] exact = Encoding.UTF8.GetBytes(messages.GetRawText());
                        string actual = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(exact));
                        if (!string.Equals(expected,actual,StringComparison.OrdinalIgnoreCase))
                            throw new SearchFault("ingest_receipt_mismatch");
                        token.ThrowIfCancellationRequested();
                        return _writer.IngestBatch(Decode<MailIndexRecord[]>(exact),token,operation,expected,timing.Mark);
                    }
                    var batch = Decode<MailIndexRecord[]>(messages);
                    timing.Mark("batch_write");
                    var result=_writer.IngestBatch(batch,token);
                    if (args.TryGetProperty("Detailed",out var detail) && detail.GetBoolean()) return result;
                    return result.StaleEntries.Length==0;
                }
                case "CommitManualAllowBatch":
                case "RevokeManualAllowBatch":
                    return _writer.CommitManualBatch(Guid.Parse(Field("OperationId")),Decode<MailIndexRecord[]>(args.GetProperty("Messages")),method=="RevokeManualAllowBatch",token);
                case "MoveMail":
                    if (_labelPolicyPath != null) throw new SearchFault("label_policy_changed");
                    return _writer.MoveByLocation(Field("StoreId"),Field("EntryId"),Field("NewStoreId"),Field("NewEntryId"),Field("NewFolderPath"));
                case "DeleteMail": _writer.DeleteByLocation(Field("StoreId"),Field("EntryId")); return true;
                case "SaveSyncState":
                    _writer.SaveSyncState(Field("StoreId"),Field("FolderEntryId"),args.GetProperty("WatermarkUtc").GetInt64(),
                        args.TryGetProperty("LastFullReconcileUtc",out var full) && full.ValueKind == JsonValueKind.Number ? full.GetInt64() : null,
                        args.TryGetProperty("BodyStripperVersion",out var version) && version.ValueKind == JsonValueKind.Number ? version.GetInt32() : null,
                        args.TryGetProperty("ReverseReconciled",out var reversed) && reversed.GetBoolean(),
                        args.TryGetProperty("PolicyEpoch",out var labelEpoch) && labelEpoch.ValueKind == JsonValueKind.Number
                            ? labelEpoch.GetInt64() : null);
                    return true;
                case "BeginReconcileFolder":
                {
                    string key = Guid.NewGuid().ToString("N");
                    _inventories.Clear(); // The Outlook scanner serializes complete folder enumerations.
                    bool confirmation = args.TryGetProperty("ConfirmingRemovals",out var confirm) && confirm.GetBoolean();
                    _inventories.Add(key,new(Field("StoreId"),Field("FolderPath"),confirmation ? _writeVersion : null));
                    return key;
                }
                case "AddReconcileEntryIds":
                {
                    string key = Field("ReconcileId");
                    var inventory = _inventories[key];
                    var entries = Decode<string[]>(args.GetProperty("EntryIds"));
                    if (frameLength > FrameBudget || entries.Length == 0 || entries.Length > 2000 ||
                        args.GetProperty("Sequence").GetInt32() != inventory.NextBatch ||
                        entries.Any(e => string.IsNullOrEmpty(e) || !inventory.Entries.Add(e)))
                    {
                        _inventories.Remove(key);
                        throw new ArgumentException("Invalid inventory batch.");
                    }
                    inventory.NextBatch++;
                    return true;
                }
                case "PrepareReconcileFolder":
                {
                    string id = Field("ReconcileId");
                    if (!_inventories.Remove(id, out var inventory) ||
                        !args.GetProperty("Complete").GetBoolean() ||
                        inventory.NextBatch != args.GetProperty("Batches").GetInt32() ||
                        inventory.Entries.Count != args.GetProperty("Total").GetInt32())
                        throw new ArgumentException("Incomplete inventory.");
                    if (inventory.ConfirmationVersion is long preparedVersion && preparedVersion != _writeVersion)
                        throw new SearchFault("reconcile_evidence_stale");
                    var (missing, removals) = _writer.CompareFolderSnapshot(inventory.Store, inventory.Folder, inventory.Entries, token);
                    _preparedReconciliations.Add(id,new(inventory.Store, inventory.Folder, missing, removals,inventory.ConfirmationVersion));
                    return new { Missing = missing.Count, RemovalCandidates = removals.Count };
                }
                case "ReadReconcileMissing":
                    return ReadEntryChunk(_preparedReconciliations[Field("ReconcileId")].Missing,args.GetProperty("Offset").GetInt32());
                case "ReadReconcileRemovalCandidates":
                    return ReadEntryChunk(_preparedReconciliations[Field("ReconcileId")].Removals,args.GetProperty("Offset").GetInt32());
                case "MarkReconcileLocationsPending":
                {
                    var prepared = _preparedReconciliations[Field("ReconcileId")];
                    var entries = Decode<string[]>(args.GetProperty("EntryIds"));
                    if (entries.Length == 0 || entries.Length > 50 || entries.Distinct(StringComparer.Ordinal).Count() != entries.Length ||
                        entries.Any(entry => !prepared.UncheckedRemovals.Contains(entry)))
                        throw new ArgumentException("Unknown reconciliation entry.");
                    return _writer.MarkLocationsPending(prepared.Store, prepared.Folder, entries, token);
                }
                case "DeletePreparedReconcileEntries":
                {
                    var prepared = _preparedReconciliations[Field("ReconcileId")];
                    int batch = args.GetProperty("Sequence").GetInt32();
                    var entries = Decode<string[]>(args.GetProperty("EntryIds"));
                    if (batch < 0 || batch > prepared.Batches.Count || entries.Length == 0 || entries.Length > 50)
                        throw new ArgumentException("Invalid reconciliation batch.");
                    if (batch < prepared.Batches.Count)
                    {
                        var previous = prepared.Batches[batch];
                        if (!entries.SequenceEqual(previous.Entries,StringComparer.Ordinal))
                            throw new ArgumentException("Reconciliation batch already used.");
                        return previous.Deleted;
                    }
                    if (entries.Distinct(StringComparer.Ordinal).Count() != entries.Length ||
                        entries.Any(entry => !prepared.UncheckedRemovals.Contains(entry)))
                        throw new ArgumentException("Unknown reconciliation entry.");
                    if (prepared.ConfirmationVersion is long preparedVersion && preparedVersion != _writeVersion)
                        throw new SearchFault("reconcile_evidence_stale");
                    var deleted = _writer.DeleteReconciledEntries(prepared.Store,prepared.Folder,entries,token);
                    // The writer dispatcher publishes one new version for a batch that changed rows.
                    if (prepared.ConfirmationVersion.HasValue && deleted.Count != 0)
                        prepared.ConfirmationVersion = _writeVersion + 1;
                    prepared.Batches.Add((entries,deleted));
                    prepared.UncheckedRemovals.ExceptWith(entries);
                    return deleted;
                }
                case "CommitReconcileFolder":
                {
                    if (!_inventories.Remove(Field("ReconcileId"),out var inventory) ||
                        inventory.ConfirmationVersion.HasValue ||
                        inventory.NextBatch != args.GetProperty("Batches").GetInt32() ||
                        inventory.Entries.Count != args.GetProperty("Total").GetInt32())
                        throw new ArgumentException("Incomplete inventory.");
                    var deleted = _writer.ReconcileDeleted(inventory.Store,inventory.Folder,inventory.Entries,args.GetProperty("Complete").GetBoolean(),token);
                    _deleted = args.TryGetProperty("ReturnDeleted",out var receipt) && receipt.GetBoolean() ? deleted : Array.Empty<string>();
                    _deletedInventory = Field("ReconcileId");
                    return deleted.Count;
                }
                case "ReadReconcileDeleted":
                {
                    int offset=args.GetProperty("Offset").GetInt32();
                    if (_deletedInventory != Field("ReconcileId"))
                        throw new ArgumentException("Unknown deletion batch.");
                    return ReadEntryChunk(_deleted,offset);
                }
                case "AbortReconcileFolder":
                {
                    string id = Field("ReconcileId");
                    return _inventories.Remove(id) || _preparedReconciliations.Remove(id);
                }
                case "EndReconcilePass":
                    _inventories.Clear();
                    _preparedReconciliations.Clear();
                    return true;
                case "ScrubDeletedContent":
                {
                    var (cleared, complete) = _writer.ScrubDeletedContent(token);
                    return new { Cleared = cleared, Complete = complete };
                }
                case "BeginFolderRelocation":
                {
                    string store = Field("StoreId");
                    string path = Field("OldFolderPath");
                    if (store.Length == 0 || path.TrimEnd('/', '\\').Length == 0)
                        throw new ArgumentException("Invalid relocation scope.");
                    string id = Guid.NewGuid().ToString("N");
                    bool excluded = args.TryGetProperty("ExcludedSubtree", out var value) && value.GetBoolean();
                    _relocation = new(id, store, path, excluded);
                    return id;
                }
                case "AddFolderRelocationEntries":
                {
                    var relocation = GetRelocation(Field("RelocationId"));
                    try
                    {
                        if (frameLength > FrameBudget || relocation.Excluded ||
                            args.GetProperty("Sequence").GetInt32() != relocation.NextBatch)
                            throw new ArgumentException("Invalid relocation batch.");

                        string path = Field("FolderPath");
                        if (path.TrimEnd('/', '\\').Length == 0)
                            throw new ArgumentException("Invalid relocation path.");
                        string? destination = args.TryGetProperty("Excluded", out var value) && value.GetBoolean() ? null : path;
                        var entries = Decode<string[]>(args.GetProperty("EntryIds"));
                        if (entries == null || entries.Length < 1 || entries.Length > 2000 ||
                            entries.Any(id => string.IsNullOrEmpty(id) || !relocation.Destinations.TryAdd(id, destination)))
                            throw new ArgumentException("Invalid relocation IDs.");
                        relocation.NextBatch++;
                        return true;
                    }
                    catch
                    {
                        _relocation = null;
                        throw;
                    }
                }
                case "RelocateFolderEntries":
                {
                    var relocation = GetRelocation(Field("RelocationId"));
                    _relocation = null;
                    if (!args.GetProperty("Complete").GetBoolean() ||
                        args.GetProperty("Batches").GetInt32() != relocation.NextBatch ||
                        args.GetProperty("Total").GetInt32() != relocation.Destinations.Count)
                        throw new ArgumentException("Incomplete relocation inventory.");

                    using (timing.Enter(_reads,token))
                    {
                        var result = _writer.RelocateFolderEntries(relocation.Store, relocation.OldPath, relocation.Destinations, token);
                        if (result.Updated != 0 || result.Removed != 0) DisposeSearch();
                        return new { result.Updated, result.Removed };
                    }
                }
                case "AbortFolderRelocation":
                    if (_relocation?.Id != Field("RelocationId")) return false;
                    _relocation = null;
                    return true;
                case "ReconcileFolderDeletions":
                    return _writer.ReconcileFolderDeletions(Field("StoreId"),Field("FolderPath"),Decode<string[]>(args.GetProperty("EntryIds")),
                        args.GetProperty("Complete").GetBoolean());
                case "LocateMoves":
                {
                    var keys=Decode<MailIndexRecord[]>(args.GetProperty("Messages"));
                    if(keys.Length>50)throw new ArgumentException("Invalid batch.");
                    return keys.Select((mail,i)=>{
                        token.ThrowIfCancellationRequested();
                        var hits=_writer.FindMoveCandidatesByIdentity(mail.SearchKey,mail.InternetMessageId);
                        return hits.Count==1 && (hits[0].StoreId!=mail.StoreId || hits[0].EntryId!=mail.EntryId)
                            ? new {Index=i,hits[0].StoreId,hits[0].EntryId} : null;
                    }).Where(hit=>hit!=null).ToArray();
                }
                case "FindMoveCandidatesByIdentity":
                    return _writer.FindMoveCandidatesByIdentity(Decode<byte[]?>(args.GetProperty("SearchKey")),
                        args.GetProperty("InternetMessageId").GetString()).Select(m=>new {m.StoreId,m.EntryId}).ToArray();
                case "ClearStore":
                {
                    Guid? operationId = args.TryGetProperty("OperationId", out var value) && value.ValueKind != JsonValueKind.Null
                        ? ParseClearOperation(value.GetString()) : null;
                    using (timing.Enter(_reads,token))
                    {
                        DisposeSearch();
                        _writer.ClearStore(Field("StoreId"), operationId, token);
                    }
                    return true;
                }
                case "ClearIndex": using (timing.Enter(_reads,token)) { DisposeSearch(); _writer.ClearIndex(); } return true;
                default: throw new ArgumentException("Unknown method.");
            }
        }
    }

    private FolderRelocation GetRelocation(string id) => _relocation?.Id == id
        ? _relocation : throw new ArgumentException("Unknown relocation inventory.");

    private static Guid ParseClearOperation(string? value) => Guid.TryParseExact(value, "N", out var id) && id != Guid.Empty
        ? id : throw new ArgumentException("Invalid clear operation ID.");

    private static Guid ParseIngestOperation(string value) => Guid.TryParseExact(value, "N", out var id) && id != Guid.Empty
        ? id : throw new ArgumentException("Invalid ingestion operation ID.");

    private static IReadOnlyList<string> ReadEntryChunk(IReadOnlyList<string> entries, int offset)
    {
        if (offset < 0 || offset > entries.Count) throw new ArgumentException("Invalid reconciliation offset.");
        var result = new List<string>();
        int bytes = 256;
        while (offset < entries.Count && result.Count < 2000)
        {
            string entry = entries[offset++];
            int size = JsonSerializer.SerializeToUtf8Bytes(entry).Length + 1;
            if (size > FrameBudget - 256) throw new SearchFault("result_too_large");
            if (bytes + size > FrameBudget) break;
            result.Add(entry);
            bytes += size;
        }
        return result;
    }

    private object ReadEnvelope(int target, CancellationToken token, long measureStarted)
    {
        var items = new List<MailSearchResult>();
        // Covers the fixed JSON-RPC wrapper, validated GUID and envelope punctuation.
        int bytes = 256;
        long sqlTicks = 0;
        while (items.Count < target)
        {
            if (_spill.Count == 0)
            {
                long sqlStart = measureStarted != 0 ? Stopwatch.GetTimestamp() : 0;
                var block = _session!.ReadWindow(Math.Min(target-items.Count, 20),token);
                if (sqlStart != 0) sqlTicks += Stopwatch.GetTimestamp() - sqlStart;
                foreach (var row in block) _spill.Enqueue(row);
                if (_spill.Count == 0) break;
            }
            var next = _spill.Peek();
            int size = JsonSerializer.SerializeToUtf8Bytes(next).Length + 1;
            if (size > FrameBudget-256) throw new SearchFault("result_too_large");
            if (size > FrameBudget-bytes) break;
            bytes += size;
            items.Add(_spill.Dequeue());
            if (_spill.Count == 0 && !_session!.HasMore) break;
        }
        bool more = _spill.Count != 0 || _session!.HasMore;
        if (!more) DisposeSearch();
        if (measureStarted != 0)
            return new { Items=items, HasMore=more, WorkerMs=Stopwatch.GetElapsedTime(measureStarted).TotalMilliseconds,
                SqlMs=1000d*sqlTicks/Stopwatch.Frequency };
        return new { Items=items, HasMore=more };
    }

    private static T Decode<T>(JsonElement value) => Decode<T>(Encoding.UTF8.GetBytes(value.GetRawText()));

    private static T Decode<T>(byte[] encoded)
    {
        using var stream = new MemoryStream(encoded,writable:false);
        return (T)new DataContractJsonSerializer(typeof(T)).ReadObject(stream)!;
    }

    private void DisposeSearch()
    {
        lock (_tokens) { _query?.Dispose(); _query=null; _searchId=null; }
        _session?.Dispose();
        _session=null;
        _spill.Clear();
    }
    public void Dispose()
    {
        _idleCache.Stop();
        _idleCache.Dispose();
        _writes.Wait();
        using (new GateLease(_writes))
        {
            _reads.Wait();
            using (new GateLease(_reads)) DisposeSearch();
        }
    }
}
