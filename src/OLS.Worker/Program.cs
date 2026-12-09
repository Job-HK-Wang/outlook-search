using System.Diagnostics;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text.Json;
using Microsoft.Data.Sqlite;
using Microsoft.Win32.SafeHandles;
using OLS.Core;
using OLS.Protocol;
using OLS.Storage;

namespace OLS.Worker;

internal static class Program
{
    private static string NativeHash => System.Reflection.CustomAttributeExtensions
        .GetCustomAttributes<System.Reflection.AssemblyMetadataAttribute>(typeof(Program).Assembly)
        .Single(attribute => attribute.Key == "OlsNativeSha256").Value!;

    private static int Main(string[] args)
    {
        bool fixture = args.Length == 3 && args[2] == "--synthetic";
        bool benchmark = args.Length == 3 && args[2] == "--pane-benchmark";
        if ((!fixture && !benchmark && args.Length != 2) || !Guid.TryParseExact(args[0],"N",out var profile) || profile == Guid.Empty ||
            !int.TryParse(args[1],out int pid)) return 2;
        using var stop = new CancellationTokenSource();
        bool opening = true;
        try
        {
            using var parent = Process.GetProcessById(pid);
            using var self = Process.GetCurrentProcess();
            if (parent.SessionId != self.SessionId || parent.HasExited) return 3;
            string? diagnosticsDirectory = null;
            string shutdownPhase = "opening";
            long shutdownStart = 0;
            using var deadline = new System.Threading.Timer(_ =>
            {
                try
                {
                    var path = Volatile.Read(ref diagnosticsDirectory);
                    if (path != null) File.WriteAllText(Path.Combine(path,"shutdown-timeout.txt"),Volatile.Read(ref shutdownPhase));
                }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
                finally { Environment.Exit(4); }
            },null,Timeout.Infinite,Timeout.Infinite);
            using var watchdog = stop.Token.Register(() =>
            {
                Interlocked.CompareExchange(ref shutdownStart, Stopwatch.GetTimestamp(), 0);
                deadline.Change(1450, Timeout.Infinite);
            });
            parent.Exited += (_,_) => stop.Cancel();
            parent.EnableRaisingEvents = true;
            if (parent.HasExited) return 3;
            string sid = WindowsIdentity.GetCurrent().User!.Value;
            string pipe = PipeNames.ForWorker(sid,self.SessionId,profile.ToString("N"),self.Id);
            string appData = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"OutlookLocalSearch");
            string directory = Path.Combine(appData,"Profiles",profile.ToString("N"));
            if (fixture) directory = Path.Combine(AppContext.BaseDirectory,"fixtures",profile.ToString("N"));
            if (benchmark)
            {
                directory=Path.Combine(appData,"Benchmarks",profile.ToString("N"));
                if (!File.Exists(Path.Combine(directory,"ready-50000")) || !File.Exists(Path.Combine(directory,"index.db"))) return 2;
            }
            string database = Path.Combine(directory,"index.db");
            Directory.CreateDirectory(directory);
            // The kernel shares this file lock across logon sessions. Keep the
            // existing local mutex for compatibility with the deployed v1 tools.
            var gate = new IndexOpenGate(directory,@"Local\OLS_writer_"+sid+"_"+profile.ToString("N"),database,profile);
            var acquired = AcquireWriterLocks(directory, gate, stop.Token,
                fixture && Environment.GetEnvironmentVariable("OLS_TEST_WRITER_WAIT") == "1");
            using var sessionLease = acquired.Session;
            using var ownedLease = acquired.Writer!;
            if (stop.IsCancellationRequested) return 3;
            if (acquired.ExitCode != 0) return acquired.ExitCode;
            string timeoutPath = Path.Combine(directory,"shutdown-timeout.txt");
            var previousTimeout = ReadPreviousTimeout(timeoutPath,self.StartTime.ToUniversalTime());
            string trialDirectory = fixture ? directory : Path.Combine(appData,"Diagnostics");
            var idleMemoryMode = WorkerProcessPriority.ReadIdleMemoryTrial(Path.Combine(trialDirectory,"idle-memory-trial.txt"));
            int idleReaderCacheKiB = WorkerProcessPriority.ReadIdleReaderCacheTrial(Path.Combine(trialDirectory,"idle-reader-cache-trial.txt"));
            var cipher = SqlCipherDatabase.Initialize(AppContext.BaseDirectory,NativeHash);
            if (stop.IsCancellationRequested) return 3;
            var key = DpapiKeyStore.LoadOrCreateForWriter(Path.Combine(directory,"key.dpapi"),database);
            try
            {
                using var writer = cipher.Open(database,SqliteOpenMode.ReadWriteCreate,key);
                using var config = writer.CreateCommand();
                config.CommandText = "PRAGMA journal_mode=WAL";
                if (!Equals(config.ExecuteScalar(),"wal")) return 6;
                cipher.EnablePersistentWal(writer);
                // Spread checkpoint work across ingestion so less dirty data is left for Outlook exit.
                config.CommandText = "PRAGMA wal_autocheckpoint=128";
                config.ExecuteNonQuery();
                try { UpgradeSnapshot.BeforeMigration(writer, directory, stop.Token); }
                catch (Exception error) when (error is IOException or UnauthorizedAccessException or SqliteException)
                { return 11; }
                MailIndexSchema.Initialize(writer);
                if (ownedLease.RequiresRecovery)
                {
                    config.CommandText = "PRAGMA quick_check";
                    if (!Equals(config.ExecuteScalar(),"ok")) return 7;
                }
                using var reader = cipher.Open(database,SqliteOpenMode.ReadWrite,key,interactiveReadCache:true);
                using (var queryOnly = reader.CreateCommand())
                {
                    queryOnly.CommandText = "PRAGMA query_only = ON";
                    queryOnly.ExecuteNonQuery();
                }
                SqliteConnection OpenMetadata(CancellationToken cancellation, int? defaultTimeoutSeconds)
                {
                    var connection = cipher.Open(database, SqliteOpenMode.ReadWrite, key, interactiveReadCache: false,
                        defaultTimeoutSeconds, cancellation);
                    try
                    {
                        using var options = connection.CreateCommand();
                        options.CommandText = "PRAGMA query_only = ON; PRAGMA cache_size = -4096;";
                        options.ExecuteNonQuery();
                        cancellation.ThrowIfCancellationRequested();
                        return connection;
                    }
                    catch
                    {
                        connection.Dispose();
                        throw;
                    }
                }
                using var metadata = OpenMetadata(default, null);
                using var server = new SearchServer(writer,reader,metadata,cancellation => OpenMetadata(cancellation, 1),
                    stop,pid,benchmark,idleMemoryMode,idleReaderCacheKiB);
                string fixturePolicy = Path.Combine(directory,"label-policy.json");
                if (!fixture && !benchmark) server.ConfigureLabelPolicy(MailLabelPolicySnapshot.DefaultPath);
                else if (fixture && File.Exists(fixturePolicy)) server.ConfigureLabelPolicy(fixturePolicy);
                ownedLease.CompleteOpening();
                opening = false;
                Volatile.Write(ref diagnosticsDirectory,directory);
                Volatile.Write(ref shutdownPhase,"drain_requests");
                server.Run(pipe).GetAwaiter().GetResult();
                long drained = Stopwatch.GetTimestamp();
                Volatile.Write(ref shutdownPhase,"close_reader");
                server.Dispose();
                metadata.Close();
                reader.Close();
                long readerClosed = Stopwatch.GetTimestamp();
                long checkpointStarted = 0, checkpointFinished = 0, writerClosed = 0;
                long? walBytes = GetWalBytes(database);
                var clean = ownedLease.TryPublishClean(TimeSpan.FromMilliseconds(200),() =>
                {
                    Volatile.Write(ref shutdownPhase,"checkpoint");
                    checkpointStarted = Stopwatch.GetTimestamp();
                    config.CommandText="PRAGMA wal_checkpoint(TRUNCATE)";
                    bool ok = Convert.ToInt32(config.ExecuteScalar()) == 0;
                    checkpointFinished = Stopwatch.GetTimestamp();
                    Volatile.Write(ref shutdownPhase,"close_writer");
                    writer.Close();
                    writerClosed = Stopwatch.GetTimestamp();
                    Volatile.Write(ref shutdownPhase,"publish_clean");
                    return ok;
                });
                Volatile.Write(ref shutdownPhase, "record_diagnostics");
                RecordShutdown(directory, self.Id, shutdownStart, drained, readerClosed, checkpointStarted,
                    checkpointFinished, writerClosed, walBytes, clean, timeoutPath, previousTimeout);
                return clean == IndexGateStatus.Acquired ? 0 : 8;
            }
            finally { System.Security.Cryptography.CryptographicOperations.ZeroMemory(key); }
        }
        catch (OperationCanceledException) when (opening && stop.IsCancellationRequested) { return 3; }
        catch (Exception) { return 1; } // Exit codes only. Exception messages can contain private paths or SQL.
    }

    private static (int ExitCode, FileStream? Session, IndexOpenGate.WriterLease? Writer) AcquireWriterLocks(
        string directory, IndexOpenGate gate, CancellationToken stop, bool traceFixture)
    {
        var budget = Stopwatch.StartNew();
        int Remaining() => (int)Math.Max(0L, 1800L - budget.ElapsedMilliseconds);
        string path = Path.Combine(directory, "writer-session.lock");
        FileStream? session = null;
        IndexOpenGate.WriterLease? writer = null;
        bool sessionReported = false, gateReported = false;
        void ReportOnce(string phase, ref bool reported)
        {
            if (!traceFixture || reported) return;
            reported = true;
            Console.WriteLine(phase);
            Console.Out.Flush();
        }
        try
        {
            while (true)
            {
                stop.ThrowIfCancellationRequested();
                if (Remaining() == 0) return (5, null, null);
                if (session == null)
                {
                    try { session = new FileStream(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
                    catch (IOException e) when ((e.HResult & 0xffff) is 32 or 33)
                    { ReportOnce("session_busy", ref sessionReported); }
                }
                if (session != null)
                {
                    stop.ThrowIfCancellationRequested();
                    int remaining = Remaining();
                    if (remaining == 0) return (5, null, null);
                    var status = gate.TryAcquireWriter(TimeSpan.FromMilliseconds(Math.Min(80, remaining)), out writer, stop);
                    stop.ThrowIfCancellationRequested();
                    if (status == IndexGateStatus.Acquired)
                    {
                        var result = (0, session, writer);
                        session = null;
                        writer = null;
                        return result;
                    }
                    if (status == IndexGateStatus.AccessDenied) return (9, null, null);
                    if (status != IndexGateStatus.Busy) return (10, null, null);
                    ReportOnce("gate_busy", ref gateReported);
                }
                // The session lock and the local opening gate share one deadline.
                stop.WaitHandle.WaitOne(Math.Min(30, Remaining()));
            }
        }
        catch (UnauthorizedAccessException) { return (9, null, null); }
        finally
        {
            try { writer?.Dispose(); }
            finally { session?.Dispose(); }
        }
    }

    private static long? GetWalBytes(string database)
    {
        try { return new FileInfo(database + "-wal").Length; }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException) { return null; }
    }

    private readonly record struct TimeoutEvidence(DateTime Created, DateTime Written, long Length);

    private static TimeoutEvidence? ReadPreviousTimeout(string path,DateTime before)
    {
        try
        {
            var file = new FileInfo(path);
            if (!file.Exists || file.LastWriteTimeUtc >= before || (file.Attributes & FileAttributes.ReparsePoint) != 0)
                return null;
            return new(file.CreationTimeUtc,file.LastWriteTimeUtc,file.Length);
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException) { return null; }
    }

    private static void RecordShutdown(string directory, int workerPid, long start, long drained, long readerClosed,
        long checkpointStarted, long checkpointFinished, long writerClosed, long? walBytes, IndexGateStatus clean,
        string timeoutPath,TimeoutEvidence? previousTimeout)
    {
        long now = Stopwatch.GetTimestamp();
        static double? Elapsed(long from, long to) =>
            from > 0 && to >= from ? Stopwatch.GetElapsedTime(from, to).TotalMilliseconds : null;
        // Diagnostics must not keep a cleanly closed worker alive on a stalled volume.
        var receipt = new
        {
            Utc = DateTime.UtcNow,
            WorkerPid = workerPid,
            WorkerStartUtcTicks = Process.GetCurrentProcess().StartTime.ToUniversalTime().Ticks,
            DrainMs = Elapsed(start, drained), CloseReaderMs = Elapsed(drained, readerClosed),
            AcquireGateMs = Elapsed(readerClosed, checkpointStarted),
            CheckpointMs = Elapsed(checkpointStarted, checkpointFinished),
            CloseWriterMs = Elapsed(checkpointFinished, writerClosed),
            PublishCleanMs = Elapsed(writerClosed, now), WalBytesBeforeCheckpoint = walBytes,
            Committed = clean == IndexGateStatus.Acquired
        };
        int remaining = 1350 - (int)(Elapsed(start, now) ?? 0);
        if (remaining <= 0) return;
        var write = Task.Factory.StartNew(() =>
        {
            string path = Path.Combine(directory, "worker-shutdown.json");
            string temporary = path + ".tmp";
            try
            {
                if (clean == IndexGateStatus.Acquired && previousTimeout is TimeoutEvidence previous &&
                    ReadPreviousTimeout(timeoutPath,previous.Written.AddTicks(1)) == previous)
                    File.Delete(timeoutPath);
            }
            catch (Exception error) when (error is IOException or UnauthorizedAccessException) { }
            try
            {
                File.WriteAllText(temporary, JsonSerializer.Serialize(receipt));
                File.Move(temporary, path, overwrite: true);
            }
            catch (Exception error) when (error is IOException or UnauthorizedAccessException) { }
        },CancellationToken.None,TaskCreationOptions.LongRunning,TaskScheduler.Default);
        write.Wait(Math.Min(remaining, 25));
    }
}
