using System.Data.Common;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.Loader;
using System.Security.Cryptography;
using OLS.Protocol;

public static partial class Program
{
    private static async Task VerifyMetadataDeadline(string executable)
    {
        // Load the built Worker into this test process to hold its metadata gate directly.
        // The deployed Worker exposes no fault injection method or configuration.
        string assemblyPath = Path.ChangeExtension(executable,".dll");
        var context = AssemblyLoadContext.Default;
        var dependencies = new AssemblyDependencyResolver(assemblyPath);
        context.Resolving += LoadDependency;
        try
        {
            var implementation = context.LoadFromAssemblyPath(assemblyPath);
            var storage = context.LoadFromAssemblyName(new AssemblyName("OLS.Storage"));
            var cipherType = storage.GetType("OLS.Storage.SqlCipherDatabase",throwOnError:true)!;
            string nativeDirectory = Path.GetDirectoryName(assemblyPath)!;
            string expectedHash = implementation.GetCustomAttributes<AssemblyMetadataAttribute>()
                .Single(attribute => attribute.Key == "OlsNativeSha256").Value!;
            var cipher = cipherType.GetMethod("Initialize",new[] {typeof(string),typeof(string)})!
                .Invoke(null,new object[] {nativeDirectory,expectedHash});
            var open = cipherType.GetMethods().Single(method => method.Name == "Open" && method.GetParameters().Length == 3);
            var mode = open.GetParameters()[1].ParameterType;
            string fixture = Path.Combine(nativeDirectory,"fixtures",Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(fixture);
            string database = Path.Combine(fixture,"index.db");
            byte[] key = RandomNumberGenerator.GetBytes(32);
            try
            {
                DbConnection Open(string access) => (DbConnection)open.Invoke(cipher,new[] {database,Enum.Parse(mode,access),key})!;
                using var writer = Open("ReadWriteCreate");
                using (var journal = writer.CreateCommand())
                {
                    journal.CommandText = "PRAGMA journal_mode=WAL";
                    if (!Equals(journal.ExecuteScalar(),"wal")) throw new Exception("Could not enable WAL in deadline fixture.");
                }
                storage.GetType("OLS.Storage.MailIndexSchema",throwOnError:true)!
                    .GetMethod("Initialize")!.Invoke(null,new object[] {writer});
                VerifyEncryptedUpgradeSnapshot(implementation, cipher, open, mode, fixture, key);
                using var reader = Open("ReadWrite");
                using var metadata = Open("ReadWrite");
                EnableQueryOnly(reader);
                EnableQueryOnly(metadata);
                await VerifyHeldMetadataGate(implementation,writer,reader,metadata,() => Open("ReadWrite"));
            }
            finally { CryptographicOperations.ZeroMemory(key); }
        }
        finally { context.Resolving -= LoadDependency; }

        Assembly? LoadDependency(AssemblyLoadContext active,AssemblyName reference)
        {
            string? path = dependencies.ResolveAssemblyToPath(reference);
            return path == null ? null : active.LoadFromAssemblyPath(path);
        }
    }

    private static void VerifyEncryptedUpgradeSnapshot(Assembly implementation, object? cipher, MethodInfo open,
        Type mode, string fixture, byte[] key)
    {
        string path = Path.Combine(fixture, "synthetic-upgrade");
        Directory.CreateDirectory(path);
        string database = Path.Combine(path, "index.db");
        using var databaseConnection = (DbConnection)open.Invoke(cipher, new[] { database, Enum.Parse(mode,"ReadWriteCreate"), key })!;
        using var command = databaseConnection.CreateCommand();
        command.CommandText = "PRAGMA journal_mode=WAL";
        command.ExecuteScalar();
        command.CommandText = "CREATE TABLE index_meta(key TEXT PRIMARY KEY,value TEXT); INSERT INTO index_meta VALUES('schema_version','1')";
        command.ExecuteNonQuery();
        string keyFile = Path.Combine(path, "key.dpapi");
        string sourcesFile = Path.Combine(path,"sources.json");
        File.WriteAllText(sourcesFile, "{}");
        var snapshot = implementation.GetType("OLS.Worker.UpgradeSnapshot", throwOnError:true)!
            .GetMethod("BeforeMigration", BindingFlags.Static | BindingFlags.NonPublic)!;
        try
        {
            snapshot.Invoke(null, new object[] { databaseConnection, path, CancellationToken.None });
            throw new Exception("Snapshot without key unexpectedly passed.");
        }
        catch (TargetInvocationException error) when (error.InnerException is IOException) { }
        command.CommandText = "SELECT value FROM index_meta WHERE key='schema_version'";
        if (!Equals(command.ExecuteScalar(),"1")) throw new Exception("Failed backup changed the previous schema.");
        File.WriteAllBytes(keyFile, new byte[] { 1, 2, 3 }); // Synthetic wrapped-file bytes only.
        snapshot.Invoke(null,new object[] { databaseConnection, path, CancellationToken.None });
        databaseConnection.Close();
        string published = Directory.GetDirectories(Path.Combine(path, "UpgradeRecovery")).Single();
        foreach (var file in new[] { "index.db", "key.dpapi", "sources.json" })
        {
            if (!File.ReadAllBytes(Path.Combine(path,file)).SequenceEqual(File.ReadAllBytes(Path.Combine(published,file))))
                throw new Exception("Published backup differs from the original synthetic data.");
        }
        if (!File.Exists(Path.Combine(published,"snapshot.json"))) throw new Exception("Backup receipt missing.");
        Console.WriteLine("PASS encrypted v1 snapshot, missing-key rejection and schema preservation");
    }

    private static void EnableQueryOnly(DbConnection connection)
    {
        using var command = connection.CreateCommand();
        command.CommandText = "PRAGMA query_only=ON";
        command.ExecuteNonQuery();
    }

    private static async Task VerifyHeldMetadataGate(Assembly implementation,DbConnection writer,DbConnection reader,
        DbConnection metadata,Func<DbConnection> openCountConnection)
    {
        const BindingFlags members = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = implementation.GetType("OLS.Worker.SearchServer",throwOnError:true)!;
        var constructor = type.GetConstructors(members).Single();
        using var stop = new CancellationTokenSource();
        using var countEntered = new ManualResetEventSlim();
        using var countInterrupted = new ManualResetEventSlim();
        bool holdCount = false;
        DbConnection OpenCount(CancellationToken cancellation)
        {
            if (Volatile.Read(ref holdCount))
            {
                countEntered.Set();
                cancellation.WaitHandle.WaitOne();
                countInterrupted.Set();
                cancellation.ThrowIfCancellationRequested();
            }
            var connection = openCountConnection();
            try
            {
                EnableQueryOnly(connection);
                return connection;
            }
            catch
            {
                connection.Dispose();
                throw;
            }
        }
        var countFactoryType = constructor.GetParameters()[3].ParameterType;
        var cancellationParameter = Expression.Parameter(typeof(CancellationToken));
        var countFactory = Expression.Lambda(countFactoryType,
            Expression.Convert(Expression.Invoke(Expression.Constant(new Func<CancellationToken,DbConnection>(OpenCount)),
                cancellationParameter),writer.GetType()),cancellationParameter).Compile();
        var arguments = new object?[] {writer,reader,metadata,countFactory,stop,Environment.ProcessId}
            .Concat(constructor.GetParameters().Skip(6).Select(parameter => parameter.DefaultValue)).ToArray();
        using var server = (IDisposable)constructor.Invoke(arguments);
        var gate = (SemaphoreSlim)type.GetField("_metadataReads",members)!.GetValue(server)!;
        string pipe = "OLS_deadline_fixture_" + Guid.NewGuid().ToString("N");
        var client = new PipeMailSearchClient(pipe,Environment.ProcessId);
        var run = (Task)type.GetMethod("Run",members)!.Invoke(server,new object[] {pipe})!;
        using var operation = new CancellationTokenSource(TimeSpan.FromSeconds(20));
        try
        {
            var request = new SyncSnapshotRequest { WatermarkUtc = 42 };
            var countRequest = new CentralImportRequest { Limit = 50, Request = new RequestData
            {
                StoreId = "central-count-deadline", StoreIds = new[] { "central-count-deadline" },
                FolderPathExact = "Inbox"
            } };
            await client.CallAsync<SyncSnapshotRequest,bool>("SaveSyncState",request,operation.Token);
            await gate.WaitAsync(operation.Token);
            try
            {
                if (await client.CallAsync<CentralImportRequest,long>("CountCentralFilterMatches",countRequest,operation.Token) != 0)
                    throw new Exception("Deferred count did not use its independent read connection.");
                try
                {
                    await client.CallAsync<SyncSnapshotRequest,SyncSnapshotReply>("GetSyncState",request,operation.Token);
                    throw new Exception("GetSyncState completed while its metadata gate was held.");
                }
                catch (PipeRpcException error) when (error.Message == "deadline_exceeded" &&
                    Equals(error.Data["OlsPipePhase"],"receive") && Equals(error.Data["OlsWorkerPhase"],"queue") &&
                    error.Data["OlsWorkerQueueMs"] is double queued && queued >= 3500)
                {
                    // Receiving a typed error proves the expired execution token did not cancel the reply.
                }
            }
            finally { gate.Release(); }

            var result = await client.CallAsync<SyncSnapshotRequest,SyncSnapshotReply>("GetSyncState",request,operation.Token);
            if (result.WatermarkUtc != 42) throw new Exception("Metadata lane did not recover after its deadline.");

            using var abandoned = CancellationTokenSource.CreateLinkedTokenSource(operation.Token);
            Volatile.Write(ref holdCount,true);
            var pending = client.CallAsync<CentralImportRequest,long>("CountCentralFilterMatches",countRequest,abandoned.Token);
            try
            {
                await Task.Run(() => countEntered.Wait(operation.Token),operation.Token);
                var hits = await client.CallAsync<Arguments,Card[]>("Search",new Arguments(),operation.Token);
                if (hits.Length != 0) throw new Exception("Interactive search failed while deferred count was held.");
                try
                {
                    await client.CallAsync<CentralImportRequest,long>("CountCentralFilterMatches",countRequest,operation.Token);
                    throw new Exception("More than one deferred count used the count lane.");
                }
                catch (PipeRpcException error) when (error.Message == "server_busy") { }
            }
            finally { abandoned.Cancel(); }
            try
            {
                await pending;
                throw new Exception("The abandoned central count returned a result.");
            }
            catch (OperationCanceledException) when (abandoned.IsCancellationRequested) { }
            await Task.Run(() => countInterrupted.Wait(operation.Token),operation.Token);
            await client.CallAsync<Arguments,bool>("Shutdown",new(),operation.Token);
        }
        finally
        {
            stop.Cancel();
            await run.WaitAsync(TimeSpan.FromSeconds(5));
        }
        Console.WriteLine("PASS Worker queue deadline, separate central count lane, search concurrency and client-disconnect cancellation");
    }
}
