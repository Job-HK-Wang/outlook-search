using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using Microsoft.Data.Sqlite;
using OLS.Core;
using SQLitePCL;

namespace OLS.Storage
{
    /// <summary>Connects the host's SQLitePCLRaw instance to the native SQLCipher build.</summary>
    public sealed class SqlCipherDatabase
    {
        private static readonly object Sync = new object();
        private static SqlCipherDatabase? _instance;
        private static ExceptionDispatchInfo? _providerInitializationFailure;
        private readonly FileControl _fileControl;
        private readonly string _sha256;

        private SqlCipherDatabase(string libraryPath, string sha256, NativeExports exports)
        {
            LibraryPath = libraryPath;
            _sha256 = sha256;
            _fileControl = exports.Bind<FileControl>("sqlite3_file_control");
        }

        public string LibraryPath { get; }

        // Call once in the Worker's process or the add-in's own AppDomain, before using SQLite.
        public static SqlCipherDatabase Initialize(string nativeDirectory) => Initialize(nativeDirectory, null);

        /// <summary>Pass the architecture-specific SHA-256 from trusted release metadata in deployed hosts.</summary>
        public static SqlCipherDatabase Initialize(string nativeDirectory, string? expectedSha256)
        {
            if (expectedSha256 != null)
            {
                if (expectedSha256.Length != 64)
                    throw new ArgumentException("Expected a 64-character SHA-256 digest.", nameof(expectedSha256));
                foreach (char digit in expectedSha256)
                {
                    if (!Uri.IsHexDigit(digit))
                        throw new ArgumentException("Expected a hexadecimal SHA-256 digest.", nameof(expectedSha256));
                }
            }

            string name = Environment.Is64BitProcess ? "ols_sqlcipher_x64" : "ols_sqlcipher_x86";
            string path = Path.GetFullPath(Path.Combine(nativeDirectory, name + ".dll"));
            lock (Sync)
            {
                if (_instance != null)
                {
                    if (!string.Equals(_instance.LibraryPath, path, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("A different SQLCipher path has already been initialized.");
                    RequireExpectedHash(_instance._sha256, expectedSha256);
                    return _instance;
                }

                _providerInitializationFailure?.Throw();
                // Keep the verified file open without write or delete sharing until Windows loads it.
                using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                using var sha256 = SHA256.Create();
                string digest = BitConverter.ToString(sha256.ComputeHash(file)).Replace("-", "");
                RequireExpectedHash(digest, expectedSha256);
                var exports = new NativeExports(path);
                bool providerMayRetainPointers = false;
                try
                {
                    var instance = new SqlCipherDatabase(path, digest, exports);
                    // Setup can publish native pointers before the provider has been fully initialized.
                    providerMayRetainPointers = true;
                    SQLite3Provider_dynamic_cdecl.Setup(path, exports);
                    raw.SetProvider(new SQLite3Provider_dynamic_cdecl());
                    if (!string.Equals(raw.GetNativeLibraryName(), path, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("The host has a different SQLite provider.");

                    using (var probe = new SqliteConnection("Data Source=:memory:;Pooling=False"))
                    {
                        probe.Open();
                        using (var command = probe.CreateCommand())
                        {
                            command.CommandText = "PRAGMA cipher_version;";
                            if (!(command.ExecuteScalar() is string version) ||
                                !version.StartsWith("4.20.0 ", StringComparison.Ordinal) && version != "4.20.0")
                                throw new InvalidOperationException("Expected the pinned SQLCipher 4.20.0 library.");
                        }
                    }

                    raw.FreezeProvider(true);
                    _instance = instance;
                    return instance;
                }
                catch (Exception error)
                {
                    if (providerMayRetainPointers) _providerInitializationFailure = ExceptionDispatchInfo.Capture(error);
                    else exports.Release();
                    throw;
                }
            }
        }

        private static void RequireExpectedHash(string actual, string? expected)
        {
            if (expected != null && !string.Equals(actual, expected, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("The SQLCipher DLL does not match the expected SHA-256 digest.");
        }

        /// <summary>Opens and verifies a database while the caller holds the appropriate index gate.</summary>
        public SqliteConnection Open(string databasePath, SqliteOpenMode mode, byte[] rawKey) =>
            Open(databasePath, mode, rawKey, interactiveReadCache: false);

        /// <summary>Optionally gives an online x64 search reader a bounded cache for literal scans.</summary>
        public SqliteConnection Open(string databasePath, SqliteOpenMode mode, byte[] rawKey, bool interactiveReadCache) =>
            Open(databasePath, mode, rawKey, interactiveReadCache, null, default);

        internal SqliteConnection Open(string databasePath, SqliteOpenMode mode, byte[] rawKey, bool interactiveReadCache,
            int? defaultTimeoutSeconds, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (rawKey == null || rawKey.Length != 32)
                throw new ArgumentException("SQLCipher requires a 32-byte raw key.", nameof(rawKey));
            if (mode != SqliteOpenMode.ReadOnly && mode != SqliteOpenMode.ReadWrite &&
                mode != SqliteOpenMode.ReadWriteCreate)
                throw new ArgumentOutOfRangeException(nameof(mode));

            string fullPath = Path.GetFullPath(databasePath);
            string source = mode == SqliteOpenMode.ReadOnly
                ? new Uri(fullPath).AbsoluteUri + "?mode=ro&readonly_shm=1"
                : fullPath;
            var options = new SqliteConnectionStringBuilder { DataSource = source, Pooling = false, Mode = mode };
            if (defaultTimeoutSeconds.HasValue) options.DefaultTimeout = defaultTimeoutSeconds.Value;
            var connection = new SqliteConnection(options.ConnectionString);
            try
            {
                connection.Open();
                var handle = connection.Handle!;
                using var interrupt = cancellationToken.Register(() => raw.sqlite3_interrupt(handle));
                cancellationToken.ThrowIfCancellationRequested();
                connection.CreateFunction<string, string>("ols_fold", text => MailTextTokenizer.Fold(ContentHash.Repair(text)),
                    isDeterministic: true);
                using (var command = connection.CreateCommand())
                {
                    command.CommandText = "PRAGMA key = \"x'" + BitConverter.ToString(rawKey).Replace("-", "") + "'\";";
                    try { command.ExecuteNonQuery(); }
                    catch (SqliteException error)
                    {
                        // Do not propagate an error message that may contain the raw-key SQL.
                        throw new SqliteException("SQLCipher could not apply the raw key.", error.SqliteErrorCode);
                    }
                    finally { command.CommandText = string.Empty; }

                    command.CommandText = "PRAGMA cipher_compatibility = 4;";
                    command.ExecuteNonQuery();
                    command.CommandText = "SELECT count(*) FROM sqlite_master;";
                    command.ExecuteScalar();
                    if (!Environment.Is64BitProcess)
                    {
                        command.CommandText = "PRAGMA cache_size = -8192;";
                        command.ExecuteNonQuery();
                        command.CommandText = "PRAGMA mmap_size = 0;";
                        command.ExecuteNonQuery();
                    }
                    else if (interactiveReadCache && mode != SqliteOpenMode.ReadOnly)
                    {
                        command.CommandText = "PRAGMA cache_size = -65536; PRAGMA temp_store = MEMORY;";
                        command.ExecuteNonQuery();
                    }
                    if (mode == SqliteOpenMode.ReadOnly)
                    {
                        command.CommandText = "PRAGMA query_only = ON;";
                        command.ExecuteNonQuery();
                    }
                }
                cancellationToken.ThrowIfCancellationRequested();
                return connection;
            }
            catch
            {
                connection.Dispose();
                throw;
            }
        }

        public void EnablePersistentWal(SqliteConnection connection)
        {
            const int PersistWal = 10;
            sqlite3 handle = connection.Handle ?? throw new InvalidOperationException("The connection is closed.");
            bool reference = false;
            try
            {
                // SQLitePCLRaw 2.1.13 does not expose file_control. Use the same native DLL as the connection.
                handle.DangerousAddRef(ref reference);
                IntPtr database = handle.DangerousGetHandle();
                int enabled = 1;
                int result = _fileControl(database, "main", PersistWal, ref enabled);
                if (result != raw.SQLITE_OK)
                    throw new SqliteException("Could not set PERSIST_WAL.", result);
                enabled = -1;
                result = _fileControl(database, "main", PersistWal, ref enabled);
                if (result != raw.SQLITE_OK || enabled != 1)
                    throw new InvalidOperationException("PERSIST_WAL did not remain enabled.");
            }
            finally
            {
                if (reference) handle.DangerousRelease();
            }
        }

        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        private delegate int FileControl(IntPtr database, [MarshalAs(UnmanagedType.LPStr)] string name,
            int operation, ref int value);

        private sealed class NativeExports : IGetFunctionPointer
        {
            private readonly IntPtr _module;

            public NativeExports(string path)
            {
                const uint DllDirectoryAndSystem32 = 0x100 | 0x800;
                _module = LoadLibraryEx(path, IntPtr.Zero, DllDirectoryAndSystem32);
                if (_module == IntPtr.Zero) throw new Win32Exception(Marshal.GetLastWin32Error());

                try
                {
                    var loadedPath = new StringBuilder(32768);
                    int length = GetModuleFileName(_module, loadedPath, loadedPath.Capacity);
                    if (length == 0 || length >= loadedPath.Capacity ||
                        !string.Equals(loadedPath.ToString(), path, StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("The loaded SQLCipher library path did not match the requested path.");
                }
                catch
                {
                    Release();
                    throw;
                }
            }

            public void Release() => FreeLibrary(_module);

            public IntPtr GetFunctionPointer(string name) => GetProcAddress(_module, name);

            public T Bind<T>(string name) where T : Delegate
            {
                var address = GetFunctionPointer(name);
                if (address == IntPtr.Zero) throw new EntryPointNotFoundException(name);
                return Marshal.GetDelegateForFunctionPointer<T>(address);
            }

            [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
            private static extern IntPtr LoadLibraryEx(string path, IntPtr reserved, uint flags);

            [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
            private static extern int GetModuleFileName(IntPtr module, StringBuilder path, int capacity);

            [DllImport("kernel32.dll", ExactSpelling = true)]
            private static extern IntPtr GetProcAddress(IntPtr module, [MarshalAs(UnmanagedType.LPStr)] string name);

            [DllImport("kernel32.dll", ExactSpelling = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            private static extern bool FreeLibrary(IntPtr module);
        }
    }
}
