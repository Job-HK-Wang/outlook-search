using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Threading;
using Microsoft.Data.Sqlite;

namespace OLS.Storage
{
    public sealed partial class MailIndexRepository
    {
        private const string DeletedContentCursor = "deleted_content_scrub_v1";

        public (int Cleared, bool Complete) ScrubDeletedContent(CancellationToken cancellation)
        {
            cancellation.ThrowIfCancellationRequested();
            using var tx = _connection.BeginTransaction();
            string? cursor = Meta(tx,DeletedContentCursor);
            if (cursor == "done") return (0,true);
            long after = 0;
            if (cursor != null && (!long.TryParse(cursor,NumberStyles.None,CultureInfo.InvariantCulture,out after) || after < 0))
                throw new InvalidDataException("Invalid deleted-content cursor.");
            using var window = Command(tx,@"SELECT MAX(doc_id) FROM
 (SELECT doc_id FROM emails WHERE doc_id>$after ORDER BY doc_id LIMIT 2000)", ("$after",after));
            if (!(window.ExecuteScalar() is long end))
            {
                cancellation.ThrowIfCancellationRequested();
                SetMeta(tx,DeletedContentCursor,"done");
                tx.Commit();
                return (0,true);
            }

            var rows = new List<(long Id,string Store,string Entry,string Hash)>(50);
            using (var find = Command(tx,@"SELECT doc_id,store_id,entry_id,content_hash FROM emails
 WHERE doc_id>$after AND doc_id<=$end AND is_deleted=1 AND
 (subject<>'' OR body_top<>'' OR body_quoted<>'' OR content_hash<>'' OR has_real_attachment<>0)
 ORDER BY doc_id LIMIT 50", ("$after",after),("$end",end)))
            using (var reader = find.ExecuteReader())
                while (reader.Read())
                {
                    cancellation.ThrowIfCancellationRequested();
                    rows.Add((reader.GetInt64(0),reader.GetString(1),reader.GetString(2),reader.GetString(3)));
                }

            var addresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var hashes = new HashSet<string>(StringComparer.Ordinal);
            foreach (var row in rows)
            {
                cancellation.ThrowIfCancellationRequested();
                TombstoneLocation(tx,row.Id,row.Store,row.Entry,addresses);
                if (row.Hash.Length != 0) hashes.Add(row.Hash);
            }
            RefreshPeople(tx,addresses,cancellation);
            foreach (string hash in hashes)
            {
                cancellation.ThrowIfCancellationRequested();
                Reclaim(tx,hash);
            }
            // A full batch might leave another deleted row inside this same window.
            long next = rows.Count == 50 ? rows[rows.Count-1].Id : end;
            SetMeta(tx,DeletedContentCursor,next.ToString(CultureInfo.InvariantCulture));
            cancellation.ThrowIfCancellationRequested();
            tx.Commit();
            return (rows.Count,false);
        }

        public void ClearStore(string store) => ClearStore(store, null);

        public void ClearStore(string store, Guid? operationId, CancellationToken cancellation = default)
        {
            if (string.IsNullOrEmpty(store)) throw new ArgumentException("Store is required.", nameof(store));
            if (operationId == Guid.Empty) throw new ArgumentException("Operation ID is required.", nameof(operationId));
            cancellation.ThrowIfCancellationRequested();
            using var tx = _connection.BeginTransaction();
            if (operationId is Guid id && ReadClearStoreReceipt(tx, id) is string clearedStore)
            {
                if (clearedStore != store) throw new ArgumentException("Operation ID belongs to another store.");
                return;
            }

            bool targetIsOnlyStore;
            using (var scope = Command(tx, @"SELECT EXISTS(SELECT 1 FROM emails WHERE store_id=$store)
 AND NOT EXISTS(SELECT 1 FROM emails WHERE store_id<$store)
 AND NOT EXISTS(SELECT 1 FROM emails WHERE store_id>$store)", ("$store", store)))
                targetIsOnlyStore = (long)scope.ExecuteScalar()! == 1;
            if (targetIsOnlyStore)
            {
                // The only store owns every indexed row. Recreate FTS instead of deleting each token posting.
                // Keep the original emails table so doc_id AUTOINCREMENT survives the clear.
                Execute(tx, "DROP TABLE attachments_fts; DROP TABLE mail_fts; DROP TABLE mail_quoted_fts;" +
                    MailIndexSchema.CreateFtsTablesSql + @"DELETE FROM attachments; DELETE FROM email_people;
 DELETE FROM emails; DELETE FROM people_directory; DELETE FROM content_vectors;");
            }
            else ClearStoreRows(tx, store, cancellation);

            Execute(tx, @"DELETE FROM sync_state WHERE store_id=$store;
 DELETE FROM index_meta WHERE substr(key,1,length($bodyVersion))=$bodyVersion
 OR substr(key,1,length($reconciled))=$reconciled;", ("$store", store),
                ("$bodyVersion", FolderMaintenancePrefix(BodyStripperFolderKey, store)),
                ("$reconciled", FolderMaintenancePrefix(ReverseReconciledFolderKey, store)));
            ClearDecisions(tx,store);
            // Ingest batches can span stores. A source clear invalidates their recent proofs.
            ClearIngestReceipts(tx);
            if (operationId is Guid receipt)
                Execute(tx, "INSERT INTO index_meta(key,value) VALUES($key,$store)",
                    ("$key", ClearStoreReceiptKey(receipt)), ("$store", store));

            cancellation.ThrowIfCancellationRequested();
            tx.Commit();
        }

        private static void ClearStoreRows(SqliteTransaction tx, string store, CancellationToken cancellation)
        {
            Execute(tx, @"CREATE TEMP TABLE ols_clear_addresses(address TEXT COLLATE NOCASE PRIMARY KEY) WITHOUT ROWID;
 CREATE TEMP TABLE ols_clear_hashes(hash TEXT PRIMARY KEY) WITHOUT ROWID;
 INSERT OR IGNORE INTO ols_clear_addresses
 SELECT p.smtp_address FROM email_people p WHERE p.smtp_address<>''
 AND p.doc_id IN (SELECT doc_id FROM emails WHERE store_id=$store);
 INSERT OR IGNORE INTO ols_clear_hashes SELECT content_hash FROM emails WHERE store_id=$store;
 DELETE FROM attachments_fts WHERE rowid IN (SELECT attach_id FROM attachments WHERE is_inline=0
 AND doc_id IN (SELECT doc_id FROM emails WHERE store_id=$store));
 DELETE FROM attachments WHERE doc_id IN (SELECT doc_id FROM emails WHERE store_id=$store);
 DELETE FROM email_people WHERE doc_id IN (SELECT doc_id FROM emails WHERE store_id=$store);
 DELETE FROM mail_fts WHERE rowid IN (SELECT doc_id FROM emails WHERE store_id=$store);
 DELETE FROM mail_quoted_fts WHERE rowid IN (SELECT doc_id FROM emails WHERE store_id=$store);
 DELETE FROM emails WHERE store_id=$store;", ("$store", store));

            cancellation.ThrowIfCancellationRequested();
            Execute(tx, @"DELETE FROM people_directory WHERE smtp_address IN (SELECT address FROM ols_clear_addresses);
 INSERT INTO people_directory
 SELECT a.address, json_group_array(DISTINCT p.display_name), max(max(e.received_utc,e.sent_utc)), count(DISTINCT e.doc_id)
 FROM ols_clear_addresses a CROSS JOIN email_people p ON p.smtp_address=a.address
 JOIN emails e USING(doc_id)
 WHERE e.is_deleted=0 AND e.classification_state='ALLOWED' AND e.index_status='OK'
 GROUP BY a.address;
 DELETE FROM content_vectors WHERE content_hash IN (SELECT h.hash FROM ols_clear_hashes h
 WHERE NOT EXISTS (SELECT 1 FROM emails WHERE content_hash=h.hash AND is_deleted=0));
 DROP TABLE ols_clear_addresses;
 DROP TABLE ols_clear_hashes;");
        }

        public bool HasClearStoreReceipt(string store, Guid operationId)
        {
            if (string.IsNullOrEmpty(store)) throw new ArgumentException("Store is required.", nameof(store));
            if (operationId == Guid.Empty) throw new ArgumentException("Operation ID is required.", nameof(operationId));
            using var tx = _connection.BeginTransaction(deferred: true);
            return ReadClearStoreReceipt(tx, operationId) == store;
        }

        private static string ClearStoreReceiptKey(Guid operationId) => "clear_store_receipt:" + operationId.ToString("N");

        private static string? ReadClearStoreReceipt(SqliteTransaction tx, Guid operationId)
        {
            using var cmd = Command(tx, "SELECT value FROM index_meta WHERE key=$key", ("$key", ClearStoreReceiptKey(operationId)));
            return cmd.ExecuteScalar() as string;
        }
    }
}
