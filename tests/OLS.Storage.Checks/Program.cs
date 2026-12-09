using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Data.Sqlite;
using OLS.Core;
using OLS.Storage;
using SQLitePCL;

internal static class Program
{
    private static readonly TimeSpan GateBudget = TimeSpan.FromSeconds(2);
    private static readonly (string Subject, string Body)[] Messages =
    {
        (SqlCipherFixture.Subject, SqlCipherFixture.Body),
        ("示例員完成安規認證", "新稿 M402/X90 送件 UL_62368-1"),
        ("法規示同仁认证完成", "文件 U18.0 中文\U00020000示試與 M402.X90"),
        ("簽收示", "測試用 AB12/34-C"),
        ("無關文件", "M40-2X90 或 M402 ? X90"),
        ("安全安規測試流程", "XL_M402_X90 \U00020000示 test"),
        ("純型號", "M402X90"),
        ("メール確認 한글 시험", ""),
        ("USB-C cable and UL-CB", "PCI-E and Wi-Fi"),
        ("USB C cable and UL CB", "PCI E and Wi Fi"),
        ("USB hub option C", "PCI slot E and Wi adapter Fi"),
        ("USB", "C and USBC"),
        ("USB/C cable", "")
    };

    private static int Main(string[] args)
    {
        if (args.Length == 4 && args[0] == "--writer-fixture")
        {
            WriterOptimizationChecks.RunIsolated(args[1], args[2], args[3]);
            return 0;
        }
        if(args.Length==3 && args[0]=="--pane-fixture")
        {
            Step1aBenchmark.CreatePaneFixture(args[1],args[2]);return 0;
        }
        if (args.Length > 0 && args[0].StartsWith("--step1a", StringComparison.Ordinal))
            return Step1aChecks.Run(args);
        Console.WriteLine("SQLCIPHER_READY");
        string mode = args.Length > 1 ? args[1] : "unknown";
        string architecture = Environment.Is64BitProcess ? "x64" : "x86";
        string operation = "read synthetic arguments";
        byte[]? key = null;
        try
        {
            if (args.Length != 4 || args[0] != "--sqlcipher" || !Guid.TryParseExact(args[3], "N", out Guid generation))
                throw new ArgumentException("Invalid SQLCipher fixture arguments.");
            key = ReadFixtureKey();
            string artifacts = Path.GetFullPath(args[2]);
            string directory = SqlCipherFixture.DatabaseDirectory(artifacts, generation);
            string path = Path.Combine(directory, "index.db");
            var gate = new IndexOpenGate(directory, @"Local\OLS_SqlCipherCheck_" + args[3], path, generation);

            operation = "preload unrelated SQLite";
            using var unrelated = mode == "offline-collision"
                ? new UnrelatedSqlite(Path.Combine(artifacts, "collision-fixture", architecture, "e_sqlite3.dll"))
                : null;
            string nativeDirectory = Path.Combine(artifacts, "bin");
            string expectedSha256 = Environment.GetEnvironmentVariable("OLS_SQLCIPHER_EXPECTED_DLL_SHA256")
                ?? throw new ArgumentException("The test requires the expected native DLL hash.");
            string wrongSha256 = (expectedSha256[0] == '0' ? '1' : '0') + expectedSha256.Substring(1);
            operation = "reject a SHA-256 mismatch before loading";
            if (mode == "create")
            {
                RequireWrongHash(nativeDirectory, wrongSha256);
                Require(GetModuleHandle("ols_sqlcipher_" + architecture + ".dll") == IntPtr.Zero,
                    "The rejected SQLCipher DLL was loaded.");
            }

            operation = "initialize the dynamic SQLCipher provider";
            var init = Stopwatch.StartNew();
            var cipher = mode == "create"
                ? SqlCipherDatabase.Initialize(nativeDirectory)
                : SqlCipherDatabase.Initialize(nativeDirectory, expectedSha256);
            init.Stop();

            operation = "revalidate the cached SQLCipher provider";
            Require(ReferenceEquals(cipher, SqlCipherDatabase.Initialize(nativeDirectory, expectedSha256.ToLowerInvariant())),
                "The matching digest did not reuse the provider.");
            RequireWrongHash(nativeDirectory, wrongSha256);

            operation = "open, query and check the encrypted fixture";
            long activeWalBytes = 0;
            SqlCipherFixture.OpenTimer openTime;
            switch (mode)
            {
                case "create":
                case "verify":
                    openTime = RunWriter(cipher, gate, path, key, mode == "create", out activeWalBytes);
                    break;
                case "offline":
                case "offline-collision":
                    openTime = RunOffline(cipher, gate, path, key);
                    break;
                default:
                    throw new ArgumentException("Unknown SQLCipher fixture operation.");
            }

            string sqlite = typeof(SqliteConnection).Assembly.GetName().Version!.ToString();
            string rawCore = typeof(raw).Assembly.GetName().Version!.ToString();
            string provider = typeof(SQLite3Provider_dynamic_cdecl).Assembly.GetName().Version!.ToString();
            Console.WriteLine(FormattableString.Invariant(
                $"SQLCIPHER_PASS|{mode}|{architecture}|{openTime.WallMilliseconds:F3}|{init.Elapsed.TotalMilliseconds:F3}|{activeWalBytes}|{sqlite},{rawCore},{provider}|{openTime.ThreadCpuMilliseconds:F3}"));
            return 0;
        }
        catch (SqliteException error)
        {
            Console.WriteLine($"SQLCIPHER_FAIL|{mode}|{architecture}|{error.SqliteExtendedErrorCode}|{operation}");
            return 2;
        }
        catch (Exception error)
        {
            // Only print assertion text and exception types from the synthetic probe.
            if (error is InvalidOperationException) Console.Error.WriteLine(error.Message);
            Console.Error.WriteLine(error.GetType().Name);
            return 2;
        }
        finally
        {
            if (key != null) Array.Clear(key, 0, key.Length);
        }
    }

    private static SqlCipherFixture.OpenTimer RunWriter(SqlCipherDatabase cipher, IndexOpenGate gate, string path, byte[] key,
        bool create, out long activeWalBytes)
    {
        activeWalBytes = 0;
        Require(gate.TryAcquireWriter(GateBudget, out var writer) == IndexGateStatus.Acquired, "Writer gate unavailable.");
        using (writer)
        {
            if (!create) Require(!writer!.RequiresRecovery, "Previous writer did not publish clean state.");
            var clock = new SqlCipherFixture.OpenTimer();
            var mode = create ? SqliteOpenMode.ReadWriteCreate : SqliteOpenMode.ReadWrite;
            using var connection = cipher.Open(path, mode, key);
            clock.Stop();
            CheckX86ConnectionLimits(connection);

            Require(Scalar(connection, "PRAGMA journal_mode=WAL;") as string == "wal", "WAL was unavailable.");
            Execute(connection, "PRAGMA wal_autocheckpoint=0;");
            cipher.EnablePersistentWal(connection);
            writer!.CompleteOpening();

            if (create)
            {
                CreateFixture(connection);
                activeWalBytes = SqlCipherFixture.RequireNoPlaintext(path, activeWal: true);
                CheckColumnMetadata(connection);
                ExpectSqliteError(() => Scalar(connection, "SELECT \"ols_missing_column\";"), raw.SQLITE_ERROR,
                    "DQS=0 was not applied.");
            }
            else
            {
                Require(Execute(connection, "UPDATE metadata SET handoffs=handoffs+1;") == 1, "Handoff did not commit.");
                var wrongKey = (byte[])key.Clone();
                try
                {
                    wrongKey[0] ^= 1;
                    ExpectSqliteError(() =>
                    {
                        using var unused = cipher.Open(path, SqliteOpenMode.ReadOnly, wrongKey);
                    }, raw.SQLITE_NOTADB, "SQLCipher accepted a wrong raw key.");
                }
                finally { Array.Clear(wrongKey, 0, wrongKey.Length); }
            }

            CheckSearch(connection);
            var status = writer.TryPublishClean(GateBudget, () =>
            {
                try { return (long)Scalar(connection, "PRAGMA wal_checkpoint(TRUNCATE);")! == 0; }
                finally { connection.Dispose(); }
            });
            Require(status == IndexGateStatus.Acquired, "Writer did not publish a clean checkpoint.");
            if (create) SqlCipherFixture.RequireNoPlaintext(path, activeWal: false);
            return clock;
        }
    }

    private static SqlCipherFixture.OpenTimer RunOffline(SqlCipherDatabase cipher, IndexOpenGate gate, string path, byte[] key)
    {
        Require(gate.TryAcquireOfflineReader(out var reader) == IndexGateStatus.Acquired, "Offline gate unavailable.");
        using (reader)
        {
            var clock = new SqlCipherFixture.OpenTimer();
            using var connection = cipher.Open(path, SqliteOpenMode.ReadOnly, key);
            clock.Stop();
            CheckX86ConnectionLimits(connection);
            var handle = connection.Handle!;
            Require(raw.sqlite3_db_readonly(handle, "main") == 1, "SQLite did not report a read-only handle.");
            Require((long)Scalar(connection, "PRAGMA query_only;")! == 1, "query_only was not enabled.");
            VerifyReadOnlyUri(cipher.LibraryPath, handle);
            ExpectSqliteError(() => Execute(connection, "UPDATE metadata SET handoffs=handoffs+1;"),
                raw.SQLITE_READONLY, "Offline connection accepted a write.");
            CheckSearch(connection);
            return clock;
        }
    }

    private static void RequireWrongHash(string directory, string wrongSha256)
    {
        try { SqlCipherDatabase.Initialize(directory, wrongSha256); }
        catch (InvalidDataException) { return; }
        throw new InvalidOperationException("SQLCipher accepted an incorrect native DLL SHA-256 digest.");
    }

    private static void CheckX86ConnectionLimits(SqliteConnection connection)
    {
        if (Environment.Is64BitProcess) return;
        Require(Scalar(connection, "PRAGMA cache_size;") is long cache && cache == -8192,
            "The x86 connection did not set the 8192 KiB cache budget.");
        Require(Scalar(connection, "PRAGMA mmap_size;") is long mmap && mmap == 0,
            "The x86 connection did not disable mmap.");
    }

    private static void CreateFixture(SqliteConnection connection)
    {
        using var transaction = connection.BeginTransaction();
        using var command = connection.CreateCommand();
        command.Transaction = transaction;
        command.CommandText = "CREATE TABLE metadata(tokenizer_version INTEGER NOT NULL, handoffs INTEGER NOT NULL);" +
            "INSERT INTO metadata VALUES ($version, 0);" +
            "CREATE TABLE mail(id INTEGER PRIMARY KEY, subject TEXT NOT NULL, body TEXT NOT NULL);" +
            MailSearchIndexFields.CreateFtsTableSql;
        command.Parameters.AddWithValue("$version", MailTextTokenizer.Version);
        command.ExecuteNonQuery();
        command.Parameters.Clear();

        command.CommandText = "INSERT INTO mail VALUES ($id, $rawSubject, $rawBody);" +
            "INSERT INTO mail_fts(rowid, subject_tokens, body_tokens, code_keys, cjk_unigrams) " +
            "VALUES ($id, $subject, $body, $keys, $cjk);";
        for (int i = 0; i < Messages.Length; i++)
        {
            var (subject, body) = Messages[i];
            var fields = new MailSearchIndexFields(subject, body);
            command.Parameters.AddWithValue("$id", i + 1);
            command.Parameters.AddWithValue("$rawSubject", subject);
            command.Parameters.AddWithValue("$rawBody", body);
            command.Parameters.AddWithValue("$subject", fields.SubjectTokens);
            command.Parameters.AddWithValue("$body", fields.BodyTokens);
            command.Parameters.AddWithValue("$keys", fields.CodeKeys);
            command.Parameters.AddWithValue("$cjk", fields.CjkUnigrams);
            command.ExecuteNonQuery();
            command.Parameters.Clear();
        }
        transaction.Commit();
    }

    private static void CheckColumnMetadata(SqliteConnection connection)
    {
        using var command = connection.CreateCommand();
        command.CommandText = "SELECT subject AS display_subject FROM mail;";
        using var reader = command.ExecuteReader();
        using var schema = reader.GetSchemaTable();
        Require(schema != null && schema.Rows.Count == 1 &&
            (string)schema.Rows[0]["BaseColumnName"] == "subject" &&
            (string)schema.Rows[0]["BaseTableName"] == "mail", "Managed column origin metadata was unavailable.");
    }

    private static void CheckSearch(SqliteConnection connection)
    {
        Require((long)Scalar(connection, "SELECT tokenizer_version FROM metadata;")! == MailTextTokenizer.Version,
            "Tokenizer version did not round-trip.");
        Require(string.Equals(Scalar(connection, "SELECT subject FROM mail WHERE id=1;") as string,
            SqlCipherFixture.Subject, StringComparison.Ordinal), "Chinese subject did not round-trip.");
        Require(string.Equals(Scalar(connection, "SELECT body FROM mail WHERE id=1;") as string,
            SqlCipherFixture.Body, StringComparison.Ordinal), "Model text did not round-trip.");

        CheckSearch(connection, "安規", 1, 2, 6);
        CheckSearch(connection, "\"安規測試\"", 6);
        CheckSearch(connection, "認證", 2, 3);
        CheckSearch(connection, "认证", 2, 3);
        CheckSearch(connection, "示", 2, 3, 4, 6);
        CheckSearch(connection, "\"m402 x90\"", 1, 2, 3, 6);
        CheckSearch(connection, "\"M402-X90\"", 1);
        CheckSearch(connection, "M402-X90", 1, 2, 3, 6, 7);
        // A compact query intentionally matches the whole separator-free key in rows 2, 3 and 5.
        CheckSearch(connection, "M402X90", 2, 3, 5, 7);
        CheckSearch(connection, "\"安規認證\" M402/X90", 2);
        CheckSearch(connection, "UL_62368-1", 2);
        CheckSearch(connection, "\"U18.0 中文\U00020000\"", 3);
        CheckSearch(connection, "\U00020000示", 3, 6);
        CheckSearch(connection, "メール", 8);
        CheckSearch(connection, "한글", 8);
        CheckSearch(connection, "USB-C", 9, 10);
        CheckSearch(connection, "\"USB-C\"", 9);
        CheckSearch(connection, "UL-CB", 9, 10);
        CheckSearch(connection, "PCI-E", 9, 10);
        CheckSearch(connection, "Wi-Fi", 9, 10);
        CheckSearch(connection, "NOT OR * NEAR:");
    }

    private static void CheckSearch(SqliteConnection connection, string text, params int[] expected)
    {
        var query = MailSearchQuery.Parse(text);
        Require(!query.IsEmpty, "Fixture query produced no MATCH expression.");
        using var command = connection.CreateCommand();
        command.CommandText = "SELECT m.id, m.subject, m.body FROM mail_fts JOIN mail AS m ON m.id=mail_fts.rowid " +
            "WHERE mail_fts MATCH $match ORDER BY m.id;";
        command.Parameters.AddWithValue("$match", query.MatchExpression);
        using var reader = command.ExecuteReader();
        var confirmed = new List<int>();
        while (reader.Read())
        {
            string subject = reader.GetString(1);
            string body = reader.GetString(2);
            var hits = query.Confirm(subject, body);
            if (hits.Count == 0) continue;
            confirmed.Add(reader.GetInt32(0));
            if (text == "\U00020000示")
            {
                Require(hits.Count == 1 && hits[0].Field == MailSearchField.Body && hits[0].Length == 3 &&
                    body.Substring(hits[0].Start, hits[0].Length) == text, "Supplementary Han highlight was misplaced.");
            }
        }
        Require(confirmed.SequenceEqual(expected), $"Unexpected confirmed fixture IDs for '{text}'.");
    }

    private static void VerifyReadOnlyUri(string library, sqlite3 handle)
    {
        var module = GetModuleHandle(Path.GetFileName(library));
        Require(module != IntPtr.Zero, "SQLCipher module was unavailable for URI verification.");
        var filename = Bind<DatabaseFilename>(module, "sqlite3_db_filename");
        var argument = Bind<UriParameter>(module, "sqlite3_uri_parameter");
        IntPtr name = filename(handle.DangerousGetHandle(), "main");
        Require(name != IntPtr.Zero && Marshal.PtrToStringAnsi(argument(name, "mode")) == "ro" &&
            Marshal.PtrToStringAnsi(argument(name, "readonly_shm")) == "1", "SQLite did not receive the read-only URI.");
    }

    private static object? Scalar(SqliteConnection connection, string sql)
    {
        using var command = connection.CreateCommand();
        command.CommandText = sql;
        return command.ExecuteScalar();
    }

    private static int Execute(SqliteConnection connection, string sql)
    {
        using var command = connection.CreateCommand();
        command.CommandText = sql;
        return command.ExecuteNonQuery();
    }

    private static void ExpectSqliteError(Action action, int code, string failure)
    {
        try { action(); }
        catch (SqliteException error) when (error.SqliteErrorCode == code) { return; }
        throw new InvalidOperationException(failure);
    }

    private static byte[] ReadFixtureKey()
    {
        string? value = Environment.GetEnvironmentVariable("OLS_SQLCIPHER_FIXTURE_KEY");
        if (value == null || value.Length != 64) throw new ArgumentException("A 32-byte synthetic key is required.");
        var bytes = new byte[32];
        for (int i = 0; i < bytes.Length; i++)
            bytes[i] = byte.Parse(value.Substring(i * 2, 2), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture);
        return bytes;
    }

    private static void Require(bool condition, string failure)
    {
        if (!condition) throw new InvalidOperationException(failure);
    }

    private static T Bind<T>(IntPtr module, string symbol) where T : Delegate
    {
        IntPtr address = GetProcAddress(module, symbol);
        if (address == IntPtr.Zero) throw new EntryPointNotFoundException(symbol);
        return Marshal.GetDelegateForFunctionPointer<T>(address);
    }

    private sealed class UnrelatedSqlite : IDisposable
    {
        private readonly IntPtr _module;

        internal UnrelatedSqlite(string path)
        {
            _module = LoadLibraryEx(path, IntPtr.Zero, 0x100 | 0x800);
            if (_module == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error());
            Require(GetModuleHandle("e_sqlite3.dll") == _module && GetProcAddress(_module, "sqlite3_key") == IntPtr.Zero &&
                Bind<LibVersion>(_module, "sqlite3_libversion_number")() >= 3000000, "Unencrypted SQLite preload was unavailable.");
        }

        public void Dispose() => FreeLibrary(_module);
    }

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate int LibVersion();

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate IntPtr DatabaseFilename(IntPtr database, [MarshalAs(UnmanagedType.LPStr)] string name);

    [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
    private delegate IntPtr UriParameter(IntPtr filename, [MarshalAs(UnmanagedType.LPStr)] string parameter);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr LoadLibraryEx(string filename, IntPtr reserved, uint flags);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr GetModuleHandle(string name);

    [DllImport("kernel32.dll", ExactSpelling = true)]
    private static extern IntPtr GetProcAddress(IntPtr module, [MarshalAs(UnmanagedType.LPStr)] string symbol);

    [DllImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool FreeLibrary(IntPtr module);
}
