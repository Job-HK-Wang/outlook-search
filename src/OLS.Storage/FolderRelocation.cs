using System;
using System.Collections.Generic;
using System.Threading;

namespace OLS.Storage
{
    public sealed partial class MailIndexRepository
    {
        // The caller supplies a complete, verified Outlook inventory. It identifies existing mail by
        // store and entry ID, so renaming a folder does not change doc IDs or rebuild content indexes.
        public (int Updated, int Removed) RelocateFolderEntries(string storeId, string oldFolderPath,
            IReadOnlyDictionary<string, string?> destinations, CancellationToken cancellationToken = default)
        {
            if (string.IsNullOrEmpty(storeId)) throw new ArgumentException("Store is required.", nameof(storeId));
            string oldPath = Folder(oldFolderPath);
            if (string.IsNullOrEmpty(oldPath)) throw new ArgumentException("Folder is required.", nameof(oldFolderPath));

            cancellationToken.ThrowIfCancellationRequested();
            using var tx = _connection.BeginTransaction();
            var oldEntries = new List<(string Entry, long DocId, string Hash, string Path)>();
            // '/' and '0' are adjacent in the column's BINARY ordering. The half-open range
            // covers descendants while allowing the existing (store_id, folder_path) index to seek.
            using (var command = Command(tx, @"SELECT entry_id,doc_id,content_hash,folder_path FROM emails
 WHERE store_id=$store AND is_deleted=0 AND folder_path=$old
 UNION ALL SELECT entry_id,doc_id,content_hash,folder_path FROM emails
 WHERE store_id=$store AND is_deleted=0 AND folder_path >= $childFrom AND folder_path < $childTo",
                ("$store", storeId), ("$old", oldPath), ("$childFrom", oldPath + "/"), ("$childTo", oldPath + "0")))
            using (var reader = command.ExecuteReader())
            {
                while (reader.Read())
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    oldEntries.Add((reader.GetString(0), reader.GetInt64(1), reader.GetString(2), reader.GetString(3)));
                }
            }

            int updated = 0, removed = 0;
            var addresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var hashes = new HashSet<string>(StringComparer.Ordinal);
            using var update = Command(tx, "UPDATE emails SET folder_path=$path WHERE doc_id=$id", ("$path", ""), ("$id", 0L));
            var updateId = update.Parameters["$id"];
            var updatePath = update.Parameters["$path"];
            foreach (var entry in oldEntries)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (destinations.TryGetValue(entry.Entry, out string? destination) && destination != null)
                {
                    string path = Folder(destination);
                    if (path.Length == 0) throw new ArgumentException("Destination folder is required.", nameof(destinations));
                    if (path == entry.Path) continue;
                    updateId.Value = entry.DocId;
                    updatePath.Value = path;
                    updated += update.ExecuteNonQuery();
                    continue;
                }

                // Missing from a complete inventory, or confirmed in an excluded folder.
                // Apply the same tombstone and content cleanup used for ordinary deletions.
                TombstoneLocation(tx,entry.DocId,storeId,entry.Entry,addresses);
                removed++;
                hashes.Add(entry.Hash);
            }

            RefreshPeople(tx, addresses, cancellationToken);
            foreach (string hash in hashes)
            {
                cancellationToken.ThrowIfCancellationRequested();
                Reclaim(tx, hash);
            }
            cancellationToken.ThrowIfCancellationRequested();
            tx.Commit();
            return (updated, removed);
        }
    }
}
