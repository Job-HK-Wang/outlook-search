using System;
using System.Globalization;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Microsoft.Data.Sqlite;

namespace OLS.Storage
{
    public sealed partial class MailIndexRepository
    {
        internal static string SourceFilter(string column, IReadOnlyList<string> stores, List<(string,object?)> args)
        {
            var names = new List<string>();
            foreach (string store in stores.Distinct(StringComparer.Ordinal))
            {
                string name = "$source" + names.Count.ToString(System.Globalization.CultureInfo.InvariantCulture);
                names.Add(name);
                args.Add((name,store));
            }
            return names.Count == 0 ? "0" : column + " IN (" + string.Join(",",names) + ")";
        }

        public IReadOnlyList<MailPerson> ResolvePeople(string fragment, IReadOnlyList<string>? stores, int limit = 10)
            => ResolvePeople(fragment, stores, limit, null);

        internal IReadOnlyList<MailPerson> ResolvePeople(string fragment, IReadOnlyList<string>? stores, int limit,
            SqliteTransaction? snapshot)
        {
            var matches = new List<MailPerson>();
            if (stores?.Count == 0 || string.IsNullOrWhiteSpace(fragment) || limit <= 0) return matches;
            var args = new List<(string,object?)> { ("$q",fragment.Trim()), ("$limit",limit) };
            using var tx = snapshot == null ? _connection.BeginTransaction(deferred: true) : null;
            SqliteTransaction current = snapshot ?? tx!;
            if (stores == null && ReadLabelPolicy(current).Epoch == 0)
                return ResolveUnscopedPeople(fragment, limit, current);
            string scope = stores == null ? "1" : SourceFilter("e.store_id",stores,args);
            using var cmd = Command(current,@"SELECT p.smtp_address,min(p.display_name) FROM email_people p
 JOIN emails e USING(doc_id) WHERE e.is_deleted=0 AND e.index_status='OK' AND e.classification_state='ALLOWED'
 AND p.smtp_address<>'' AND " + PolicyVisibility("e.") + " AND " + scope + @" AND (instr(lower(p.display_name),lower($q))>0 OR
 instr(lower(p.smtp_address),lower($q))>0) GROUP BY p.smtp_address
 ORDER BY (p.smtp_address=$q) DESC,max(e.received_utc) DESC,count(DISTINCT e.doc_id) DESC,p.smtp_address LIMIT $limit",args.ToArray());
            using var reader = cmd.ExecuteReader();
            while (reader.Read()) matches.Add(new MailPerson { SmtpAddress=reader.GetString(0),DisplayName=reader.GetString(1) });
            return matches;
        }

        public void ClearIndex()
        {
            using var tx = _connection.BeginTransaction();
            Execute(tx, @"DELETE FROM mail_fts; DELETE FROM mail_quoted_fts; DELETE FROM attachments_fts;
 DELETE FROM attachments; DELETE FROM email_people; DELETE FROM people_directory;
 DELETE FROM emails; DELETE FROM content_vectors; DELETE FROM sync_state;
 DELETE FROM index_meta WHERE substr(key,1,length($bodyVersion))=$bodyVersion
 OR substr(key,1,length($reconciled))=$reconciled;",
                ("$bodyVersion", BodyStripperFolderKey + ":"), ("$reconciled", ReverseReconciledFolderKey + ":"));
            ClearDecisions(tx,null);
            ClearIngestReceipts(tx);
            tx.Commit();
        }

        public IReadOnlyList<MailPerson> ResolvePeople(string fragment, int limit = 10)
            => ResolvePeople(fragment, null, limit, null);

        private IReadOnlyList<MailPerson> ResolveUnscopedPeople(string fragment, int limit, SqliteTransaction? snapshot)
        {
            var matches = new List<MailPerson>();
            if (string.IsNullOrWhiteSpace(fragment) || limit <= 0) return matches;
            using var tx = snapshot == null ? _connection.BeginTransaction(deferred: true) : null;
            using var cmd = Command(snapshot ?? tx!, @"SELECT d.smtp_address,min(j.value) FROM people_directory d,
 json_each(d.display_names_json) j WHERE instr(lower(j.value),lower($q))>0
 OR instr(lower(d.smtp_address),lower($q))>0 GROUP BY d.smtp_address
 ORDER BY (d.smtp_address=$q) DESC,d.last_seen_utc DESC,d.interaction_count DESC,d.smtp_address LIMIT $limit",
                ("$q", fragment.Trim()), ("$limit", limit));
            using var reader = cmd.ExecuteReader();
            while (reader.Read()) matches.Add(new MailPerson { SmtpAddress = reader.GetString(0), DisplayName = reader.GetString(1) });
            return matches;
        }

        public (long WatermarkUtc,long? LastFullReconcileUtc)? GetSyncState(string storeId,string folderEntryId)
        {
            using var tx = _connection.BeginTransaction(deferred: true);
            using var cmd = Command(tx, "SELECT watermark_utc,last_full_reconcile_utc FROM sync_state WHERE store_id=$s AND folder_entry_id=$f",
                ("$s",storeId),("$f",folderEntryId));
            using var r = cmd.ExecuteReader();
            if (!r.Read()) return null;
            return (r.GetInt64(0), r.IsDBNull(1) ? (long?)null : r.GetInt64(1));
        }

        // Caller acknowledges only a contiguous, fully committed scan interval.
        public void SaveSyncState(string storeId,string folderEntryId,long watermarkUtc,long? lastFullReconcileUtc = null,
            int? bodyStripperVersion = null, bool reverseReconciled = false, long? policyEpoch = null)
        {
            using var tx = _connection.BeginTransaction();
            if (policyEpoch.HasValue)
            {
                var active = ReadLabelPolicy(tx);
                if (!active.CanIndex || active.Epoch != policyEpoch.Value)
                    throw new InvalidOperationException("label_policy_changed");
            }
            Execute(tx, @"INSERT INTO sync_state(store_id,folder_entry_id,watermark_utc,last_full_reconcile_utc,policy_epoch)
 VALUES($s,$f,$w,$r,$p) ON CONFLICT(store_id,folder_entry_id)
 DO UPDATE SET watermark_utc=max(watermark_utc,excluded.watermark_utc),
 last_full_reconcile_utc=CASE WHEN last_full_reconcile_utc IS NULL OR excluded.last_full_reconcile_utc>last_full_reconcile_utc
 THEN excluded.last_full_reconcile_utc ELSE last_full_reconcile_utc END,
 policy_epoch=coalesce(excluded.policy_epoch,policy_epoch)
 WHERE excluded.watermark_utc>watermark_utc OR (excluded.last_full_reconcile_utc IS NOT NULL
 AND (last_full_reconcile_utc IS NULL OR excluded.last_full_reconcile_utc>last_full_reconcile_utc))
 OR (excluded.policy_epoch IS NOT NULL AND policy_epoch IS NOT excluded.policy_epoch)",
                ("$s",storeId),("$f",folderEntryId),("$w",watermarkUtc),("$r",lastFullReconcileUtc),("$p",policyEpoch));
            if (bodyStripperVersion.HasValue)
                SaveFolderMaintenanceState(tx, BodyStripperFolderKey, storeId, folderEntryId, bodyStripperVersion.Value);
            if (reverseReconciled)
                SaveFolderMaintenanceState(tx, ReverseReconciledFolderKey, storeId, folderEntryId, 1);
            tx.Commit();
        }

        internal const string BodyStripperFolderKey = "body_stripper_version";
        internal const string ReverseReconciledFolderKey = "reverse_reconciled";

        internal static string FolderMaintenancePrefix(string kind, string storeId) =>
            kind + ":" + storeId.Length.ToString(CultureInfo.InvariantCulture) + ":" + storeId + ":";

        private static void SaveFolderMaintenanceState(SqliteTransaction tx, string kind, string storeId,
            string folderEntryId, int version)
        {
            Execute(tx, @"INSERT INTO index_meta(key,value) VALUES($key,$version)
 ON CONFLICT(key) DO UPDATE SET value=excluded.value WHERE CAST(value AS INTEGER)<CAST(excluded.value AS INTEGER)",
                ("$key",FolderMaintenancePrefix(kind,storeId)+folderEntryId),
                ("$version",version.ToString(CultureInfo.InvariantCulture)));
        }

        public (int BodyStripperVersion, bool ReverseReconciled) GetFolderMaintenanceState(string storeId, string folderEntryId)
        {
            using var tx = _connection.BeginTransaction(deferred: true);
            using var cmd = Command(tx, @"SELECT
                coalesce((SELECT CAST(value AS INTEGER) FROM index_meta WHERE key=$body),1),
                coalesce((SELECT value='1' FROM index_meta WHERE key=$reverse),0)",
                ("$body",FolderMaintenancePrefix(BodyStripperFolderKey,storeId)+folderEntryId),
                ("$reverse",FolderMaintenancePrefix(ReverseReconciledFolderKey,storeId)+folderEntryId));
            using var r = cmd.ExecuteReader();
            r.Read();
            return (r.GetInt32(0), r.GetBoolean(1));
        }

        public (long? WatermarkUtc, long? LastFullReconcileUtc, int BodyStripperVersion, bool ReverseReconciled, long? PolicyEpoch)
            GetSyncSnapshot(string storeId, string folderEntryId)
        {
            using var tx = _connection.BeginTransaction(deferred: true);
            using var cmd = Command(tx, @"SELECT s.watermark_utc,s.last_full_reconcile_utc,
 coalesce((SELECT CAST(value AS INTEGER) FROM index_meta WHERE key=$body),1),
 coalesce((SELECT value='1' FROM index_meta WHERE key=$reverse),0),s.policy_epoch
 FROM (SELECT 1)
 LEFT JOIN sync_state s ON s.store_id=$store AND s.folder_entry_id=$folder",
                ("$store",storeId), ("$folder",folderEntryId),
                ("$body",FolderMaintenancePrefix(BodyStripperFolderKey,storeId)+folderEntryId),
                ("$reverse",FolderMaintenancePrefix(ReverseReconciledFolderKey,storeId)+folderEntryId));
            using var r = cmd.ExecuteReader();
            r.Read();
            return (r.IsDBNull(0) ? (long?)null : r.GetInt64(0),
                r.IsDBNull(1) ? (long?)null : r.GetInt64(1), r.GetInt32(2), r.GetBoolean(3),
                r.IsDBNull(4) ? (long?)null : r.GetInt64(4));
        }

        internal static List<(long DocId, string StoreId, string EntryId)> FindMoveMatches(
            SqliteTransaction tx, byte[]? searchKey, string? internetMsgId)
        {
            bool hasKey = searchKey?.Length > 0;
            bool hasMsg = !string.IsNullOrEmpty(internetMsgId);
            var matches = new List<(long, string, string)>();
            if (!hasKey && !hasMsg) return matches;

            var branches = new List<string>(2);
            var args = new List<(string, object?)>(2);
            if (hasKey)
            {
                branches.Add("SELECT doc_id,store_id,entry_id FROM emails WHERE is_deleted=0 AND search_key=$k");
                args.Add(("$k", searchKey));
            }
            if (hasMsg)
            {
                branches.Add("SELECT doc_id,store_id,entry_id FROM emails WHERE is_deleted=0 AND internet_msg_id=$m");
                args.Add(("$m", internetMsgId));
            }
            string sql = string.Join(" UNION ", branches) + " ORDER BY doc_id";
            using var cmd = Command(tx, sql, args.ToArray());
            using var reader = cmd.ExecuteReader();
            while (reader.Read()) matches.Add((reader.GetInt64(0), reader.GetString(1), reader.GetString(2)));
            return matches;
        }

        public IReadOnlyList<(string StoreId,string EntryId)> FindMoveCandidatesByIdentity(byte[]? searchKey,string? internetMsgId)
        {
            if (!(searchKey?.Length > 0) && string.IsNullOrEmpty(internetMsgId)) return Array.Empty<(string, string)>();
            using var tx = _connection.BeginTransaction(deferred: true);
            return FindMoveMatches(tx, searchKey, internetMsgId).Select(m => (m.StoreId, m.EntryId)).ToArray();
        }

        // Materialize the entire enumeration before changing any row. An interrupted scan cannot delete mail.
        public int ReconcileFolderDeletions(string storeId,string folderPath,IEnumerable<string> liveEntryIds,bool scanComplete) =>
            ReconcileFolderDeletions(storeId,folderPath,liveEntryIds,scanComplete,CancellationToken.None);

        public int ReconcileFolderDeletions(string storeId,string folderPath,IEnumerable<string> liveEntryIds,bool scanComplete,CancellationToken cancellation)
        {
            return ReconcileDeleted(storeId,folderPath,liveEntryIds,scanComplete,cancellation).Count;
        }

        public IReadOnlyList<string> ReconcileDeleted(string storeId,string folderPath,IEnumerable<string> liveEntryIds,bool scanComplete,CancellationToken cancellation)
        {
            if (!scanComplete) return Array.Empty<string>();
            var live = new HashSet<string>(liveEntryIds,StringComparer.Ordinal);
            using var tx = _connection.BeginTransaction();
            using var cmd = Command(tx, "SELECT entry_id FROM emails WHERE store_id=$s AND folder_path=$f AND is_deleted=0",
                ("$s",storeId),("$f",Folder(folderPath)));
            var missing = new List<string>();
            using (var r = cmd.ExecuteReader())
                while (r.Read()) if (!live.Contains(r.GetString(0))) missing.Add(r.GetString(0));
            foreach (string entry in missing)
            {
                cancellation.ThrowIfCancellationRequested();
                DeleteLocation(tx,storeId,entry);
            }
            cancellation.ThrowIfCancellationRequested();
            tx.Commit();
            return missing;
        }

        public IReadOnlyList<(string StoreId,long Count,long? EarliestUtc)> GetIndexStats(IReadOnlyList<string>? stores = null)
            => GetIndexStats(stores, null);

        internal IReadOnlyList<(string StoreId,long Count,long? EarliestUtc)> GetIndexStats(IReadOnlyList<string>? stores,
            SqliteTransaction? snapshot)
        {
            using var tx = snapshot == null ? _connection.BeginTransaction(deferred: true) : null;
            var args = new List<(string,object?)>();
            string scope = stores == null ? "1" : SourceFilter("store_id",stores,args);
            using var cmd = Command(snapshot ?? tx!, @"SELECT store_id,count(*),min(received_utc) FROM emails
 WHERE is_deleted=0 AND classification_state='ALLOWED' AND index_status='OK' AND " +
                PolicyVisibility("") + " AND " + scope + " GROUP BY store_id ORDER BY store_id",args.ToArray());
            using var reader = cmd.ExecuteReader();
            var sources = new List<(string,long,long?)>();
            while (reader.Read()) sources.Add((reader.GetString(0),reader.GetInt64(1),reader.GetInt64(2)));
            return sources;
        }
    }
}
