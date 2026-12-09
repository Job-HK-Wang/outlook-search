using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using OLS.Core;

internal static class SqlCipherCheck
{
    private const string SchemaQuery = "SELECT count(*) FROM sqlite_master;";
    private const int OpenReadOnly = 1;
    private const int OpenReadWrite = 2;
    private const int OpenCreate = 4;
    private const int OpenUri = 0x40;
    private const int FileControlPersistWal = 10;
    private const int NotADatabase = 26;

    public static int Run(string[] args)
    {
        Console.WriteLine("SQLCIPHER_READY");
        Require(args.Length == 4, "SQLCipher checks require a mode, an artifact directory and a synthetic fixture ID.");
        string action = args[1];
        Require(Guid.TryParseExact(args[3], "N", out Guid generation), "Invalid synthetic fixture ID.");
        string rawKey = Environment.GetEnvironmentVariable("OLS_SQLCIPHER_FIXTURE_KEY") ?? string.Empty;
        Require(Regex.IsMatch(rawKey, @"\A[0-9a-fA-F]{64}\z"), "A synthetic 32-byte key is required.");

        string architecture = Environment.Is64BitProcess ? "x64" : "x86";
        string artifacts = Path.GetFullPath(args[2]);
        string directory = SqlCipherFixture.DatabaseDirectory(artifacts, generation);
        string database = Path.Combine(directory, "index.db");
        var gate = new IndexOpenGate(directory, @"Local\OLS_SqlCipherCheck_" + generation.ToString("N"), database, generation);
        string library = Path.Combine(artifacts, "bin", "ols_sqlcipher_" + architecture + ".dll");
        var initClock = Stopwatch.StartNew();
        using (var api = new NativeSqlCipher(library))
        {
            initClock.Stop();
            try
            {
                SqlCipherFixture.OpenTimer openTime;
                long activeWalBytes = 0;
                switch (action)
                {
                    case "create":
                    case "verify":
                        openTime = RunWriter(api, gate, database, rawKey, action == "create", out activeWalBytes);
                        break;
                    case "offline":
                        openTime = RunOfflineReader(api, gate, database, rawKey);
                        break;
                    default:
                        throw new ArgumentException("Invalid SQLCipher check mode.");
                }

                Console.WriteLine(FormattableString.Invariant(
                    $"SQLCIPHER_PASS|{action}|{architecture}|{openTime.WallMilliseconds:F3}|{initClock.Elapsed.TotalMilliseconds:F3}|{activeWalBytes}||{openTime.ThreadCpuMilliseconds:F3}"));
                return 0;
            }
            catch (SqlCipherCheckException error)
            {
                Console.WriteLine($"SQLCIPHER_FAIL|{action}|{architecture}|{error.Code}|{error.Message}");
                return 2;
            }
        }
    }

    private static SqlCipherFixture.OpenTimer RunWriter(NativeSqlCipher api, IndexOpenGate gate, string path, string rawKey, bool create,
        out long activeWalBytes)
    {
        activeWalBytes = 0;
        var status = gate.TryAcquireWriter(TimeSpan.FromSeconds(2), out var writer);
        Require(status == IndexGateStatus.Acquired, $"Could not acquire the writer gate ({status}).");
        using (writer)
        {
            if (!create) Require(!writer!.RequiresRecovery, "The preceding writer did not publish clean shutdown.");

            int flags = create ? OpenReadWrite | OpenCreate : OpenReadWrite;
            var clock = new SqlCipherFixture.OpenTimer();
            using (var db = api.Open(path, flags))
            {
                ApplyKey(db, rawKey);
                db.Query(SchemaQuery, "read encrypted schema");
                clock.Stop();

                ValidateNativeBuild(db);
                Require(db.Query("PRAGMA journal_mode=WAL;", "enable WAL") == "wal", "WAL was unavailable.");
                db.Query("PRAGMA wal_autocheckpoint=0;", "retain WAL frames for the scan");
                db.EnablePersistentWal();
                writer!.CompleteOpening();

                if (create)
                {
                    db.Query("CREATE VIRTUAL TABLE docs USING fts5(subject, body);", "create FTS5 fixture");
                    db.Query("CREATE TABLE handoff(value INTEGER NOT NULL); INSERT INTO handoff VALUES (0);", "create writer fixture");
                    db.Query($"INSERT INTO docs VALUES ('{SqlCipherFixture.Subject}', '{SqlCipherFixture.Body}');",
                        "write UTF-8 fixture");
                    activeWalBytes = SqlCipherFixture.RequireNoPlaintext(path, activeWal: true);
                }
                else
                {
                    db.Query("UPDATE handoff SET value = value + 1;", "commit from the other writer");
                    Require(db.Query("SELECT changes();", "verify writer handoff") == "1", "The handoff did not write a row.");
                    CheckWrongKey(api, path, rawKey);
                }

                CheckFixtureQuery(db);
                status = writer.TryPublishClean(TimeSpan.FromSeconds(2), () =>
                {
                    try { return db.Query("PRAGMA wal_checkpoint(TRUNCATE);", "checkpoint WAL") == "0"; }
                    finally { db.Dispose(); }
                });
                Require(status == IndexGateStatus.Acquired, $"Clean shutdown publication failed ({status}).");
                if (create) SqlCipherFixture.RequireNoPlaintext(path, activeWal: false);
            }
            return clock;
        }
    }

    private static SqlCipherFixture.OpenTimer RunOfflineReader(NativeSqlCipher api, IndexOpenGate gate, string path, string rawKey)
    {
        var status = gate.TryAcquireOfflineReader(out var reader);
        Require(status == IndexGateStatus.Acquired, $"Could not acquire the offline reader gate ({status}).");
        using (reader)
        {
            string uri = new Uri(path).AbsoluteUri + "?mode=ro&readonly_shm=1";
            var clock = new SqlCipherFixture.OpenTimer();
            using (var db = api.Open(uri, OpenReadOnly | OpenUri))
            {
                ApplyKey(db, rawKey);
                db.Query("PRAGMA query_only=ON;", "enable query-only");
                db.Query(SchemaQuery, "read offline encrypted schema");
                clock.Stop();
                CheckFixtureQuery(db);
            }
            return clock;
        }
    }

    private static void CheckFixtureQuery(NativeSqlCipher.Connection db)
    {
        Require(db.Query($"SELECT subject FROM docs WHERE docs MATCH 'subject : \"{SqlCipherFixture.Subject}\"';",
            "verify UTF-8 FTS5 phrase") == SqlCipherFixture.Subject, "The Chinese FTS5 phrase was missing.");
        Require(db.Query("SELECT body FROM docs WHERE docs MATCH 'body : \"m402 x90\"';",
            "verify model FTS5 phrase") == SqlCipherFixture.Body, "The model FTS5 phrase was missing.");
    }

    private static void ApplyKey(NativeSqlCipher.Connection db, string rawKey)
    {
        db.Query("PRAGMA key = \"x'" + rawKey + "'\";", "set synthetic raw key");
        db.Query("PRAGMA cipher_compatibility = 4;", "set SQLCipher version 4 compatibility");
    }

    private static void ValidateNativeBuild(NativeSqlCipher.Connection db)
    {
        string? version = db.Query("PRAGMA cipher_version;", "read SQLCipher version");
        Require(version?.StartsWith("4.20.0", StringComparison.Ordinal) == true, "Expected SQLCipher 4.20.0.");
        Require(db.Query("PRAGMA cipher_provider;", "read crypto provider") == "openssl", "Expected OpenSSL provider.");
        string? provider = db.Query("PRAGMA cipher_provider_version;", "read crypto provider version");
        Require(provider?.StartsWith("OpenSSL 3.5.9", StringComparison.Ordinal) == true, "Expected OpenSSL 3.5.9.");
        Require(db.Query("SELECT sqlite_compileoption_used('TEMP_STORE=3');", "verify temp store") == "1",
            "TEMP_STORE=3 was not enabled.");
        Require(db.Query("SELECT sqlite_compileoption_used('ENABLE_COLUMN_METADATA');", "verify column metadata") == "1",
            "Column metadata was not enabled.");
        try { db.Query("SELECT \"ols_missing_column\";", "verify DQS=0"); }
        catch (SqlCipherCheckException error) when (error.Code == 1) { return; }
        throw new InvalidOperationException("SQLite accepted a double-quoted string literal.");
    }

    private static void CheckWrongKey(NativeSqlCipher api, string path, string rawKey)
    {
        using (var wrong = api.Open(path, OpenReadOnly))
        {
            ApplyKey(wrong, (rawKey[0] == '0' ? '1' : '0') + rawKey.Substring(1));
            try { wrong.Query(SchemaQuery, "reject wrong key"); }
            catch (SqlCipherCheckException error) when ((error.Code & 0xff) == NotADatabase) { return; }
            throw new InvalidOperationException("The fixture accepted the wrong raw key.");
        }
    }

    private static void Require(bool predicate, string message)
    {
        if (!predicate) throw new InvalidOperationException(message);
    }

    private sealed class SqlCipherCheckException : Exception
    {
        public SqlCipherCheckException(int code, string operation) : base(operation) { Code = code; }
        public int Code { get; }
    }

    private sealed class NativeSqlCipher : IDisposable
    {
        private IntPtr _module;
        private readonly OpenV2 _open;
        private readonly Execute _execute;
        private readonly Close _close;
        private readonly ExtendedResult _extendedResult;
        private readonly FileControl _fileControl;

        public NativeSqlCipher(string path)
        {
            const uint SafeSearch = 0x100 | 0x800; // DLL's own directory and Windows System32.
            _module = LoadLibraryEx(path, IntPtr.Zero, SafeSearch);
            if (_module == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error());
            try
            {
                _open = GetExport<OpenV2>("sqlite3_open_v2");
                _execute = GetExport<Execute>("sqlite3_exec");
                _close = GetExport<Close>("sqlite3_close");
                _extendedResult = GetExport<ExtendedResult>("sqlite3_extended_errcode");
                _fileControl = GetExport<FileControl>("sqlite3_file_control");
            }
            catch
            {
                Dispose();
                throw;
            }
        }

        public Connection Open(string path, int flags)
        {
            int result = _open(path, out var db, flags, IntPtr.Zero);
            if (result == 0) return new Connection(this, db);
            if (db != IntPtr.Zero) _close(db);
            throw new SqlCipherCheckException(result, "open SQLite connection");
        }

        public void Dispose()
        {
            if (_module == IntPtr.Zero) return;
            FreeLibrary(_module);
            _module = IntPtr.Zero;
        }

        private T GetExport<T>(string method) where T : Delegate
        {
            var pointer = GetProcAddress(_module, method);
            if (pointer == IntPtr.Zero) throw new EntryPointNotFoundException(method);
            return Marshal.GetDelegateForFunctionPointer<T>(pointer);
        }

        public sealed class Connection : IDisposable
        {
            private readonly NativeSqlCipher _api;
            private IntPtr _db;

            public Connection(NativeSqlCipher api, IntPtr db)
            {
                _api = api;
                _db = db;
            }

            public string? Query(string sql, string operation)
            {
                string? value = null;
                int result = _api._execute(_db, sql, (_, count, columns, names) =>
                {
                    if (count > 0) value = ReadUtf8(Marshal.ReadIntPtr(columns));
                    return 0;
                }, IntPtr.Zero, IntPtr.Zero);
                if (result != 0) throw new SqlCipherCheckException(_api._extendedResult(_db), operation);
                return value;
            }

            private static string? ReadUtf8(IntPtr address)
            {
                if (address == IntPtr.Zero) return null;
                int length = 0;
                while (Marshal.ReadByte(address, length) != 0) length++;
                var bytes = new byte[length];
                Marshal.Copy(address, bytes, 0, length);
                return Encoding.UTF8.GetString(bytes);
            }

            public void EnablePersistentWal()
            {
                int enabled = 1;
                int result = _api._fileControl(_db, "main", FileControlPersistWal, ref enabled);
                if (result != 0) throw new SqlCipherCheckException(result, "enable PERSIST_WAL");
                enabled = -1;
                result = _api._fileControl(_db, "main", FileControlPersistWal, ref enabled);
                Require(result == 0 && enabled == 1, "PERSIST_WAL did not remain enabled.");
            }

            public void Dispose()
            {
                if (_db == IntPtr.Zero) return;
                int result = _api._close(_db);
                if (result != 0) throw new SqlCipherCheckException(result, "close SQLite connection");
                _db = IntPtr.Zero;
            }
        }

        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        private delegate int OpenV2([MarshalAs(UnmanagedType.LPUTF8Str)] string filename, out IntPtr db, int flags, IntPtr vfs);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        private delegate int Execute(IntPtr db, [MarshalAs(UnmanagedType.LPUTF8Str)] string sql, Row callback,
            IntPtr state, IntPtr error);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        private delegate int Row(IntPtr state, int count, IntPtr columns, IntPtr names);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        private delegate int Close(IntPtr db);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        private delegate int ExtendedResult(IntPtr db);
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        private delegate int FileControl(IntPtr db, [MarshalAs(UnmanagedType.LPStr)] string name, int operation, ref int data);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr LoadLibraryEx(string path, IntPtr reserved, uint flags);
        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, ExactSpelling = true)]
        private static extern IntPtr GetProcAddress(IntPtr module, string name);
        [DllImport("kernel32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool FreeLibrary(IntPtr module);
    }
}
