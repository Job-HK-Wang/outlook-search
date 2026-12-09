using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace OLS.Storage
{
    public sealed partial class MailIndexRepository
    {
        public (IReadOnlyList<string> Missing, IReadOnlyList<string> RemovalCandidates) CompareFolderSnapshot(
            string storeId, string folderPath, IEnumerable<string> liveEntryIds, CancellationToken cancellation)
        {
            var missing = new HashSet<string>(liveEntryIds, StringComparer.Ordinal);
            var removals = new List<string>();
            using var tx = _connection.BeginTransaction(deferred: true);
            using var command = Command(tx, @"SELECT entry_id FROM emails
 WHERE store_id=$store AND folder_path=$folder AND is_deleted=0", ("$store",storeId), ("$folder",Folder(folderPath)));
            using var reader = command.ExecuteReader();
            while (reader.Read())
            {
                cancellation.ThrowIfCancellationRequested();
                string entry = reader.GetString(0);
                if (!missing.Remove(entry)) removals.Add(entry);
            }
            cancellation.ThrowIfCancellationRequested();
            return (missing.OrderBy(entry => entry,StringComparer.Ordinal).ToArray(), removals);
        }

        // Only delete rows which still belong to the scanned folder after moves and repairs have committed.
        public IReadOnlyList<string> DeleteReconciledEntries(string storeId, string folderPath,
            IReadOnlyList<string> confirmedAbsent, CancellationToken cancellation)
        {
            if (confirmedAbsent.Count > 50) throw new ArgumentOutOfRangeException(nameof(confirmedAbsent));
            using var tx = _connection.BeginTransaction();
            using var lookup = Command(tx, @"SELECT doc_id,content_hash FROM emails
 WHERE store_id=$store AND entry_id=$entry AND folder_path=$folder AND is_deleted=0",
                ("$store",storeId), ("$folder",Folder(folderPath)), ("$entry",""));
            var deleted = new List<string>();
            var addresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var hashes = new HashSet<string>(StringComparer.Ordinal);
            foreach (string entry in confirmedAbsent)
            {
                cancellation.ThrowIfCancellationRequested();
                lookup.Parameters["$entry"].Value = entry;
                long id;
                using (var reader = lookup.ExecuteReader())
                {
                    if (!reader.Read()) continue;
                    id = reader.GetInt64(0);
                    hashes.Add(reader.GetString(1));
                }
                TombstoneLocation(tx,id,storeId,entry,addresses);
                deleted.Add(entry);
            }
            RefreshPeople(tx, addresses, cancellation);
            foreach (string hash in hashes) Reclaim(tx,hash);
            cancellation.ThrowIfCancellationRequested();
            tx.Commit();
            return deleted;
        }
    }
}
