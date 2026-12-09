using System;
using System.Collections.Generic;
using System.Threading;
using Microsoft.Data.Sqlite;

namespace OLS.Storage
{
    public sealed partial class MailIndexRepository
    {
        // Pending location is advisory. It does not change the index's visibility or authority state.
        public int MarkLocationsPending(string storeId, string folderPath, IReadOnlyList<string> entries,
            CancellationToken token)
        {
            if (entries.Count > 50) throw new ArgumentOutOfRangeException(nameof(entries));
            if (entries.Count == 0) return 0;
            using var tx = _connection.BeginTransaction();
            using var command = Command(tx, @"INSERT OR IGNORE INTO mail_location_pending(doc_id)
 SELECT doc_id FROM emails WHERE store_id=$s AND entry_id=$e AND folder_path=$f
 AND is_deleted=0 AND classification_state='ALLOWED' AND index_status='OK'",
                ("$s",storeId),("$e",""),("$f",Folder(folderPath)));
            int changed = 0;
            foreach (string entry in entries)
            {
                token.ThrowIfCancellationRequested();
                command.Parameters["$e"].Value = entry;
                changed += command.ExecuteNonQuery();
            }
            token.ThrowIfCancellationRequested();
            tx.Commit();
            return changed;
        }

        private static bool ClearVerifiedLocationStatus(SqliteTransaction tx, MailIndexRecord mail)
        {
            if (!mail.LocationVerified || mail.IndexStatus != "OK") return false;
            using var command = Command(tx, @"DELETE FROM mail_location_pending WHERE doc_id IN
 (SELECT doc_id FROM emails WHERE store_id=$s AND entry_id=$e AND is_deleted=0)",
                ("$s",mail.StoreId),("$e",mail.EntryId));
            return command.ExecuteNonQuery() != 0;
        }
    }
}
