using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using Microsoft.Data.Sqlite;

namespace OLS.Storage
{
    public sealed partial class MailIndexRepository
    {
        private const string IngestReceiptPrefix = "ingest_receipt:";
        private const string IngestReceiptEnd = "ingest_receipt;";
        private const string IngestReceiptAgePrefix = "ingest_receipt_age:";
        private const string IngestReceiptAgeEnd = "ingest_receipt_age;";
        private const int IngestReceiptCapacity = 4096;
        private const long IngestReceiptLifetimeMs = 24 * 60 * 60 * 1000;
        private const int TimestampLength = 16;
        private const int DigestLength = 64;
        private const string ReceiptFormat = "1:";

        public IngestResult IngestBatch(IReadOnlyList<MailIndexRecord> batch, CancellationToken cancellation,
            Guid operationId, string payloadSha256, Action<string>? trace = null)
        {
            if (batch.Count == 0 || batch.Count > 50) throw new ArgumentOutOfRangeException(nameof(batch));
            string key = ValidateReceiptRequest(operationId, payloadSha256);
            cancellation.ThrowIfCancellationRequested();
            trace?.Invoke("begin_write");
            using var tx = _connection.BeginTransaction();
            trace?.Invoke("receipt");
            long now = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
            var existing = ReadIngestReceipt(tx, key, payloadSha256);
            if (existing.HasValue)
            {
                if (existing.Value.UtcMilliseconds < now - IngestReceiptLifetimeMs)
                    throw new InvalidOperationException("ingest_receipt_expired");
                return existing.Value.Result;
            }

            trace?.Invoke("batch_write");
            var result = WriteBatch(tx, batch, cancellation, false);
            trace?.Invoke("receipt");
            // A no-op/stale-only batch does not write metadata or extend the WAL.
            if (result.ChangedCount > 0)
                StoreIngestReceipt(tx, key, payloadSha256, DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(), result);
            cancellation.ThrowIfCancellationRequested();
            trace?.Invoke("commit");
            tx.Commit();
            return result;
        }

        public IngestResult? GetIngestReceipt(Guid operationId, string payloadSha256)
        {
            string key = ValidateReceiptRequest(operationId, payloadSha256);
            using var tx = _connection.BeginTransaction(deferred: true);
            var receipt = ReadIngestReceipt(tx, key, payloadSha256);
            long cutoff = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds() - IngestReceiptLifetimeMs;
            return receipt.HasValue && receipt.Value.UtcMilliseconds >= cutoff ? receipt.Value.Result : null;
        }

        private static string ValidateReceiptRequest(Guid operationId, string payloadSha256)
        {
            if (operationId == Guid.Empty || payloadSha256 == null ||
                payloadSha256.Length != DigestLength || !payloadSha256.All(Uri.IsHexDigit))
                throw new ArgumentException("Invalid ingest receipt identity.");
            return IngestReceiptPrefix + operationId.ToString("N");
        }

        private static (long UtcMilliseconds, IngestResult Result)? ReadIngestReceipt(SqliteTransaction tx,
            string key, string payloadSha256)
        {
            string? value = Meta(tx, key);
            if (value == null) return null;
            int timestampStart = ReceiptFormat.Length;
            int digestStart = timestampStart + TimestampLength + 1;
            int dataStart = digestStart + DigestLength + 1;
            if (value.Length <= dataStart || !value.StartsWith(ReceiptFormat, StringComparison.Ordinal) ||
                value[digestStart - 1] != ':' || value[dataStart - 1] != ':' ||
                !long.TryParse(value.Substring(timestampStart, TimestampLength), NumberStyles.None,
                    CultureInfo.InvariantCulture, out long created))
                throw new InvalidDataException("Invalid ingest receipt.");
            if (!string.Equals(value.Substring(digestStart, DigestLength), payloadSha256, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("ingest_receipt_mismatch");

            using var stream = new MemoryStream(Convert.FromBase64String(value.Substring(dataStart)));
            using var reader = new BinaryReader(stream);
            int changedCount = reader.ReadInt32();
            if (changedCount < 1 || changedCount > 50) throw new InvalidDataException("Invalid ingest receipt count.");
            var demoted = ReadReceiptLocations(reader);
            var stale = ReadReceiptLocations(reader);
            if (stream.Position != stream.Length) throw new InvalidDataException("Invalid ingest receipt length.");
            return (created, new IngestResult { ChangedCount = changedCount, DemotedEntries = demoted, StaleEntries = stale });
        }

        private static void StoreIngestReceipt(SqliteTransaction tx, string key, string digest, long now, IngestResult result)
        {
            using var stream = new MemoryStream();
            using var writer = new BinaryWriter(stream);
            writer.Write(result.ChangedCount!.Value);
            WriteReceiptLocations(writer, result.DemotedEntries);
            WriteReceiptLocations(writer, result.StaleEntries);
            writer.Flush();
            string value = ReceiptFormat + FormatReceiptTime(now) + ":" + digest.ToLowerInvariant() + ":" +
                Convert.ToBase64String(stream.ToArray());
            // The small ordered keys keep pruning independent of encoded receipt sizes.
            PruneIngestReceipts(tx, IngestReceiptAgePrefix + FormatReceiptTime(now - IngestReceiptLifetimeMs));
            using var cutoff = Command(tx, @"SELECT key FROM index_meta WHERE key >= $start AND key < $end
 ORDER BY key DESC LIMIT 1 OFFSET $keep",
                ("$start", IngestReceiptAgePrefix), ("$end", IngestReceiptAgeEnd), ("$keep", IngestReceiptCapacity - 1));
            if (cutoff.ExecuteScalar() is string firstEvicted) PruneIngestReceipts(tx, firstEvicted + ";");
            SetMeta(tx, key, value);
            SetMeta(tx, IngestReceiptAgePrefix + FormatReceiptTime(now) + ":" + key.Substring(IngestReceiptPrefix.Length), key);
        }

        private static void PruneIngestReceipts(SqliteTransaction tx, string boundary) =>
            Execute(tx, @"DELETE FROM index_meta WHERE key IN (
 SELECT value FROM index_meta WHERE key >= $start AND key < $boundary);
 DELETE FROM index_meta WHERE key >= $start AND key < $boundary;",
                ("$start", IngestReceiptAgePrefix), ("$boundary", boundary));

        private static string FormatReceiptTime(long milliseconds) =>
            milliseconds.ToString("D" + TimestampLength.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);

        private static void WriteReceiptLocations(BinaryWriter writer, MailLocation[] locations)
        {
            writer.Write(locations.Length);
            foreach (var location in locations)
            {
                writer.Write(location.StoreId);
                writer.Write(location.EntryId);
                writer.Write(location.FolderPath);
            }
        }

        private static MailLocation[] ReadReceiptLocations(BinaryReader reader)
        {
            int count = reader.ReadInt32();
            if (count < 0 || count > 50) throw new InvalidDataException("Invalid ingest receipt locations.");
            var locations = new MailLocation[count];
            for (int i = 0; i < locations.Length; i++)
                locations[i] = new MailLocation { StoreId = reader.ReadString(), EntryId = reader.ReadString(), FolderPath = reader.ReadString() };
            return locations;
        }

        private static void ClearIngestReceipts(SqliteTransaction tx) =>
            Execute(tx, @"DELETE FROM index_meta WHERE key >= $start AND key < $end;
 DELETE FROM index_meta WHERE key >= $ageStart AND key < $ageEnd;",
                ("$start", IngestReceiptPrefix), ("$end", IngestReceiptEnd),
                ("$ageStart", IngestReceiptAgePrefix), ("$ageEnd", IngestReceiptAgeEnd));
    }
}
