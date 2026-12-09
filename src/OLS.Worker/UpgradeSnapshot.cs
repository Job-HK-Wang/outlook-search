using System.Security.Cryptography;
using System.Text.Json;
using Microsoft.Data.Sqlite;

namespace OLS.Worker;

internal static class UpgradeSnapshot
{
    internal static void BeforeMigration(SqliteConnection writer, string profile, CancellationToken token)
    {
        using var command = writer.CreateCommand();
        command.CommandText = "SELECT count(*) FROM sqlite_master WHERE name='index_meta' AND type='table'";
        if (!Equals(command.ExecuteScalar(), 1L)) return;
        command.CommandText = "SELECT value FROM index_meta WHERE key='schema_version'";
        if (!Equals(command.ExecuteScalar(), "1")) return;

        token.ThrowIfCancellationRequested();
        command.CommandText = "PRAGMA wal_checkpoint(TRUNCATE)";
        if (!Equals(command.ExecuteScalar(), 0L)) throw new IOException("Upgrade checkpoint busy.");
        string wal = Path.Combine(profile, "index.db-wal");
        if (new FileInfo(wal).Exists && new FileInfo(wal).Length != 0) throw new IOException("Upgrade WAL is not empty.");
        // Serialize against an older Worker that does not know the new session lease.
        using var snapshot = writer.BeginTransaction();
        command.Transaction = snapshot;
        command.CommandText = "PRAGMA quick_check";
        if (!Equals(command.ExecuteScalar(), "ok")) throw new IOException("Upgrade source failed integrity check.");

        EnsureLocalDirectory(profile);
        string directory = Path.Combine(profile, "UpgradeRecovery");
        Directory.CreateDirectory(directory);
        EnsureLocalDirectory(directory);
        string name = "v1-" + Guid.NewGuid().ToString("N");
        string staging = Path.Combine(directory, name + ".tmp");
        Directory.CreateDirectory(staging);
        var hashes = new Dictionary<string, string>();
        string[] names = ["index.db", "key.dpapi", "sources.json"];
        try
        {
            foreach (string file in names)
            {
                string source = Path.Combine(profile, file);
                if (file == "sources.json")
                {
                    try { File.GetAttributes(source); }
                    catch (FileNotFoundException) { continue; }
                }
                token.ThrowIfCancellationRequested();
                if ((File.GetAttributes(source) & (FileAttributes.ReparsePoint | FileAttributes.Directory)) != 0)
                    throw new IOException("Unexpected upgrade source.");
                string destination = Path.Combine(staging, file);
                using var input = File.Open(source, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using (var output = File.Open(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    var buffer = new byte[128 * 1024];
                    int bytes;
                    while ((bytes = input.Read(buffer, 0, buffer.Length)) != 0)
                    {
                        token.ThrowIfCancellationRequested();
                        output.Write(buffer, 0, bytes);
                    }
                    output.Flush(flushToDisk: true);
                }
                input.Position = 0;
                byte[] expected = SHA256.HashData(input);
                using var check = File.OpenRead(destination);
                if (!CryptographicOperations.FixedTimeEquals(expected, SHA256.HashData(check)))
                    throw new IOException("Upgrade backup changed while copying.");
                hashes.Add(file, Convert.ToHexString(expected));
            }
            token.ThrowIfCancellationRequested();
            using (var receipt = File.Open(Path.Combine(staging, "snapshot.json"), FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                JsonSerializer.Serialize(receipt, new { Schema = 1, Files = hashes });
                receipt.Flush(flushToDisk: true);
            }
            Directory.Move(staging, Path.Combine(directory, name));
        }
        finally
        {
            if (Directory.Exists(staging))
            {
                foreach (string file in names.Append("snapshot.json"))
                    File.Delete(Path.Combine(staging, file));
                Directory.Delete(staging);
            }
        }
    }

    private static void EnsureLocalDirectory(string path)
    {
        if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
            throw new IOException("Unexpected upgrade directory.");
    }
}
