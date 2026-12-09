using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using Microsoft.Data.Sqlite;
using OLS.Core;

namespace OLS.Storage
{
    // Connections belong to the caller, which holds the profile gate and serializes each connection.
    public sealed partial class MailIndexRepository
    {
        private readonly SqliteConnection _connection;
        public MailIndexRepository(SqliteConnection connection) { _connection = connection; }

        internal static SqliteCommand Command(SqliteTransaction tx, string sql, params (string, object?)[] args)
        {
            var cmd = tx.Connection!.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = sql;
            foreach (var arg in args) cmd.Parameters.AddWithValue(arg.Item1, arg.Item2 ?? DBNull.Value);
            return cmd;
        }

        private static void Execute(SqliteTransaction tx, string sql, params (string, object?)[] args)
        {
            using var cmd = Command(tx, sql, args);
            cmd.ExecuteNonQuery();
        }

        public void UpsertBatch(IReadOnlyList<MailIndexRecord> batch) => UpsertBatch(batch, CancellationToken.None);

        public void UpsertBatch(IReadOnlyList<MailIndexRecord> batch, CancellationToken cancellation)
        {
            IngestBatch(batch,cancellation);
        }

        public IngestResult IngestBatch(IReadOnlyList<MailIndexRecord> batch,CancellationToken cancellation)
        {
            if (batch.Count > 50) throw new ArgumentOutOfRangeException(nameof(batch));
            using var tx = _connection.BeginTransaction();
            var result=WriteBatch(tx,batch,cancellation,false);
            tx.Commit();
            return result;
        }

        private static IngestResult WriteBatch(SqliteTransaction tx,IReadOnlyList<MailIndexRecord> batch,
            CancellationToken cancellation,bool manual)
        {
            var demoted=new List<MailLocation>();
            var stale=new List<MailLocation>();
            int changedCount = 0;
            using var hasVersions=Command(tx,"SELECT EXISTS(SELECT 1 FROM index_meta WHERE key GLOB 'manual_version:*')");
            bool guarded=(long)hasVersions.ExecuteScalar()! != 0;
            var peopleChanges = new Dictionary<string, DirectoryChange>(StringComparer.OrdinalIgnoreCase);
            var oldHashes = new HashSet<string>(StringComparer.Ordinal);
            var activePolicy = ReadLabelPolicy(tx);
            foreach (var supplied in batch)
            {
                var mail=supplied;
                cancellation.ThrowIfCancellationRequested();
                if (activePolicy.Epoch != 0 && (!activePolicy.CanIndex ||
                    activePolicy.Fingerprint != supplied.PolicyFingerprint))
                    throw new InvalidOperationException("label_policy_changed");
                if (string.IsNullOrEmpty(mail.StoreId) || string.IsNullOrEmpty(mail.EntryId))
                    throw new ArgumentException("Mail location is required.");
                var key=Suffix(mail.StoreId,mail.EntryId);
                var location=new MailLocation {StoreId=mail.StoreId,EntryId=mail.EntryId};
                if(guarded && (Meta(tx,VersionKey+key)??"")!=(mail.DecisionVersion??""))
                {
                    stale.Add(location);
                    continue;
                }
                string? grant=guarded?Meta(tx,AllowKey+key):null;
                bool moved = false, decisionChanged = false;
                if (!string.IsNullOrEmpty(mail.PreviousStoreId) && !string.IsNullOrEmpty(mail.PreviousEntryId))
                {
                    var oldKey=Suffix(mail.PreviousStoreId!,mail.PreviousEntryId!);
                    if(guarded && (Meta(tx,VersionKey+oldKey)??"")!=(mail.PreviousDecisionVersion??""))
                    { stale.Add(location); continue; }
                    string? original=guarded?Meta(tx,AllowKey+oldKey):null;
                    moved = MoveForUpsert(tx,mail);
                    if(moved && original!=null)
                    {
                        Decide(tx,oldKey,null);
                        if(original==mail.ManualAllowFingerprint)
                        { Decide(tx,key,original); grant=original; }
                    }
                }
                bool invalidGrant=!manual && mail.ManualAllowFingerprint!=null && grant!=mail.ManualAllowFingerprint;
                if(invalidGrant || mail.RevokeManualAllow || grant!=null && mail.ClassificationState!="ALLOWED")
                {
                    mail=new MailIndexRecord {StoreId=mail.StoreId,EntryId=mail.EntryId,FolderPath=mail.FolderPath,
                        ClassificationState=mail.ClassificationState=="RESTRICTED"?"RESTRICTED":"PENDING",IndexStatus=mail.IndexStatus};
                    if(grant!=null)
                    {
                        Decide(tx,key,null);
                        decisionChanged = true;
                    }
                }
                else if(!manual && grant!=null && mail.ManualAllowFingerprint==null)
                {
                    Decide(tx,key,null); // Now allowed by ordinary policy.
                    decisionChanged = true;
                }

                string subject = ContentHash.Repair(mail.Subject);
                string body = ContentHash.Repair(mail.BodyTop);
                string quoted = ContentHash.Repair(mail.BodyQuoted);
                var values = new (string, object?)[]
                {
                    ("$store", mail.StoreId), ("$entry", mail.EntryId), ("$key", mail.SearchKey),
                    ("$msg", mail.InternetMessageId), ("$folder", Folder(mail.FolderPath)), ("$subject", subject),
                    ("$body", body), ("$quoted", quoted), ("$hash", ContentHash.Compute(subject, body)),
                    ("$received", mail.ReceivedUtc), ("$sent", mail.SentUtc), ("$attached", mail.Attachments.Any(a => !a.IsInline)),
                    ("$state", mail.ClassificationState), ("$status", mail.IndexStatus),
                    ("$epoch", activePolicy.Epoch == 0 ? (long?)null : activePolicy.Epoch)
                };

                // Compare only after the writer has checked class, version, grant and move ownership.
                // An explicit refresh rebuilds derived indexes even when the canonical fields match.
                bool locationChanged = ClearVerifiedLocationStatus(tx, supplied);
                var previous = FindForUpsert(tx, values, !manual && !supplied.ForceReindex && !moved && !decisionChanged);
                if (previous.HasValue && previous.Value.SameFields && HasSameChildren(tx, previous.Value.Id, mail, cancellation))
                {
                    if (locationChanged) changedCount++;
                    continue;
                }

                if(mail.ClassificationState!="ALLOWED" || mail.IndexStatus!="OK") demoted.Add(location);
                bool directoryEligible = mail.ClassificationState=="ALLOWED" && mail.IndexStatus=="OK";
                long lastSeen = Math.Max(mail.ReceivedUtc, mail.SentUtc);
                bool samePeople = false;
                if (previous.HasValue)
                {
                    oldHashes.Add(previous.Value.Hash);
                    var oldPeople = ReadDirectoryPeople(tx, previous.Value.Id);
                    samePeople = !manual && !moved && directoryEligible &&
                        previous.Value.DirectoryLastSeen == lastSeen && SameDirectoryPeople(oldPeople, mail.People);
                    foreach (var person in oldPeople)
                    {
                        var change = GetDirectoryChange(peopleChanges, person.Address);
                        if (!samePeople) change.Recompute = true;
                    }
                    RemoveChildren(tx, previous.Value.Id, null);
                }
                bool appendPeople = !manual && !moved && !previous.HasValue && directoryEligible;
                using var upsert = Command(tx, @"INSERT INTO emails(store_id,entry_id,search_key,internet_msg_id,
 folder_path,subject,body_top,body_quoted,content_hash,received_utc,sent_utc,has_real_attachment,classification_state,index_status,policy_epoch)
 VALUES($store,$entry,$key,$msg,$folder,$subject,$body,$quoted,$hash,$received,$sent,$attached,$state,$status,$epoch)
 ON CONFLICT(store_id,entry_id) DO UPDATE SET search_key=excluded.search_key,internet_msg_id=excluded.internet_msg_id,
 folder_path=excluded.folder_path,subject=excluded.subject,body_top=excluded.body_top,body_quoted=excluded.body_quoted,
 content_hash=excluded.content_hash,received_utc=excluded.received_utc,sent_utc=excluded.sent_utc,
 has_real_attachment=excluded.has_real_attachment,classification_state=excluded.classification_state,
 index_status=excluded.index_status,policy_epoch=excluded.policy_epoch,is_deleted=0 RETURNING doc_id",
                    values);
                long id = (long)upsert.ExecuteScalar()!;
                if (subject.Length!=0 || body.Length!=0 || mail.ClassificationState=="ALLOWED")
                    WriteText(tx, id, new MailSearchIndexFields(subject, body), "mail_fts");
                if (quoted.Length != 0) WriteText(tx, id, new MailSearchIndexFields("", quoted), "mail_quoted_fts");
                foreach (var p in mail.People)
                {
                    Execute(tx, @"INSERT INTO email_people VALUES($id,$role,$name,$smtp) ON CONFLICT DO NOTHING",
                        ("$id", id), ("$role", p.Role), ("$name", p.DisplayName), ("$smtp", p.SmtpAddress));
                    if (p.SmtpAddress.Length == 0 || samePeople) continue;
                    var change = GetDirectoryChange(peopleChanges, p.SmtpAddress);
                    if (appendPeople && CanAppendAddress(p.SmtpAddress)) change.Append(id, lastSeen);
                    else change.Recompute = true;
                }
                foreach (var a in mail.Attachments)
                {
                    string folded = MailTextTokenizer.Fold(a.Filename);
                    using var cmd = Command(tx, @"INSERT INTO attachments(doc_id,filename,filename_lower,ext_lower,is_inline)
 VALUES($id,$name,$folded,$ext,$inline) RETURNING attach_id", ("$id", id), ("$name", a.Filename),
                        ("$folded", folded), ("$ext", Extension(folded)), ("$inline", a.IsInline));
                    long attachId = (long)cmd.ExecuteScalar()!;
                    if (!a.IsInline) Execute(tx, "INSERT INTO attachments_fts(rowid,filename_lower) VALUES($id,$name)",
                        ("$id", attachId), ("$name", folded));
                }
                changedCount++;
            }
            ApplyDirectoryChanges(tx, peopleChanges, cancellation);
            cancellation.ThrowIfCancellationRequested();
            foreach (string hash in oldHashes) Reclaim(tx, hash);
            return new IngestResult { DemotedEntries=demoted.ToArray(),StaleEntries=stale.ToArray(),ChangedCount=changedCount };
        }

        internal static string Folder(string path) => path.Replace('\\', '/').TrimEnd('/');

        private static bool MoveForUpsert(SqliteTransaction tx, MailIndexRecord mail)
        {
            // Recheck ownership and uniqueness before replacing an old placeholder at the destination.
            var matches = FindMoveMatches(tx, mail.SearchKey, mail.InternetMessageId);
            if (matches.Count != 1 || matches[0].StoreId != mail.PreviousStoreId || matches[0].EntryId != mail.PreviousEntryId)
                return false;
            long docId = matches[0].DocId;
            Execute(tx,@"DELETE FROM emails WHERE store_id=$s AND entry_id=$e AND is_deleted=1;
 UPDATE emails SET store_id=$s,entry_id=$e WHERE doc_id=$id
 AND NOT EXISTS(SELECT 1 FROM emails WHERE store_id=$s AND entry_id=$e)",
                ("$s",mail.StoreId),("$e",mail.EntryId),("$id",docId));
            return Find(tx,mail.StoreId,mail.EntryId)?.Id==docId;
        }

        private static string Extension(string filename)
        {
            int dot = filename.LastIndexOf('.');
            return dot < 0 ? "" : filename.Substring(dot);
        }

        private static void WriteText(SqliteTransaction tx, long id, MailSearchIndexFields fields, string table)
        {
            Execute(tx, "INSERT INTO " + table + "(rowid,subject_tokens,body_tokens,code_keys,cjk_unigrams) VALUES($id,$s,$b,$k,$u)",
                ("$id", id), ("$s", fields.SubjectTokens), ("$b", fields.BodyTokens),
                ("$k", fields.CodeKeys), ("$u", fields.CjkUnigrams));
        }

        private static (long Id, string Hash)? Find(SqliteTransaction tx, string store, string entry)
        {
            using var cmd = Command(tx, "SELECT doc_id,content_hash FROM emails WHERE store_id=$s AND entry_id=$e",
                ("$s", store), ("$e", entry));
            using var r = cmd.ExecuteReader();
            if (!r.Read()) return null;
            return (r.GetInt64(0), r.GetString(1));
        }

        private static (long Id, string Hash, bool SameFields, long? DirectoryLastSeen)? FindForUpsert(SqliteTransaction tx,
            (string, object?)[] values, bool compare)
        {
            using var cmd = Command(tx, @"SELECT doc_id,content_hash,
 CASE WHEN $compare THEN is_deleted=0 AND search_key IS $key AND internet_msg_id IS $msg
 AND folder_path=$folder AND subject=$subject AND body_top=$body AND body_quoted=$quoted AND content_hash=$hash
 AND received_utc=$received AND sent_utc=$sent AND has_real_attachment=$attached
 AND classification_state=$state AND index_status=$status AND policy_epoch IS $epoch ELSE 0 END,
 CASE WHEN is_deleted=0 AND classification_state='ALLOWED' AND index_status='OK'
 THEN max(received_utc,sent_utc) END
 FROM emails WHERE store_id=$store AND entry_id=$entry", values);
            cmd.Parameters.AddWithValue("$compare", compare);
            using var reader = cmd.ExecuteReader();
            if (!reader.Read()) return null;
            return (reader.GetInt64(0), reader.GetString(1), reader.GetBoolean(2),
                reader.IsDBNull(3) ? (long?)null : reader.GetInt64(3));
        }

        private static bool HasSameChildren(SqliteTransaction tx, long id, MailIndexRecord mail,
            CancellationToken cancellation)
        {
            // email_people deduplicates only ASCII SMTP casing and keeps the first stored spelling.
            var people = new Dictionary<(string Role, string DisplayName, string AddressKey), string>();
            foreach (var person in mail.People)
            {
                cancellation.ThrowIfCancellationRequested();
                if (person.SmtpAddress.IndexOf('\0') >= 0) return false;
                var key = (person.Role, person.DisplayName, FoldSqliteAddress(person.SmtpAddress));
                if (!people.ContainsKey(key)) people.Add(key, person.SmtpAddress);
            }

            using (var cmd = Command(tx, "SELECT role,display_name,smtp_address FROM email_people WHERE doc_id=$id", ("$id", id)))
            using (var reader = cmd.ExecuteReader())
            {
                while (reader.Read())
                {
                    cancellation.ThrowIfCancellationRequested();
                    string address = reader.GetString(2);
                    var key = (reader.GetString(0), reader.GetString(1), FoldSqliteAddress(address));
                    if (!people.TryGetValue(key, out string expected) || expected != address) return false;
                    people.Remove(key);
                }
            }
            if (people.Count != 0) return false;

            // Attachments preserve duplicate filenames, including identical non-inline files.
            var attachments = new Dictionary<(string Filename, string Folded, string Extension, bool Inline), int>();
            foreach (var attachment in mail.Attachments)
            {
                cancellation.ThrowIfCancellationRequested();
                string folded = MailTextTokenizer.Fold(attachment.Filename);
                var key = (attachment.Filename, folded, Extension(folded), attachment.IsInline);
                attachments.TryGetValue(key, out int count);
                attachments[key] = count + 1;
            }
            using var children = Command(tx, @"SELECT filename,filename_lower,ext_lower,is_inline
 FROM attachments WHERE doc_id=$id", ("$id", id));
            using var rows = children.ExecuteReader();
            while (rows.Read())
            {
                cancellation.ThrowIfCancellationRequested();
                var key = (rows.GetString(0), rows.GetString(1), rows.GetString(2), rows.GetBoolean(3));
                if (!attachments.TryGetValue(key, out int count)) return false;
                if (count == 1) attachments.Remove(key);
                else attachments[key] = count - 1;
            }
            return attachments.Count == 0;
        }

        private static string FoldSqliteAddress(string address)
        {
            char[]? folded = null;
            for (int i = 0; i < address.Length; i++)
            {
                char c = address[i];
                if (c < 'A' || c > 'Z') continue;
                if (folded == null) folded = address.ToCharArray();
                folded[i] = (char)(c + ('a' - 'A'));
            }
            return folded == null ? address : new string(folded);
        }

        private static void RemoveChildren(SqliteTransaction tx, long id, HashSet<string>? addresses)
        {
            if (addresses != null)
            {
                using var cmd = Command(tx, "SELECT smtp_address FROM email_people WHERE doc_id=$id AND smtp_address<>''", ("$id", id));
                using var r = cmd.ExecuteReader();
                while (r.Read()) addresses.Add(r.GetString(0));
            }

            Execute(tx, @"DELETE FROM attachments_fts WHERE rowid IN (SELECT attach_id FROM attachments WHERE doc_id=$id AND is_inline=0);
 DELETE FROM attachments WHERE doc_id=$id; DELETE FROM email_people WHERE doc_id=$id;
 DELETE FROM mail_fts WHERE rowid=$id; DELETE FROM mail_quoted_fts WHERE rowid=$id", ("$id", id));
        }

        private static void RefreshPeople(SqliteTransaction tx, IEnumerable<string> addresses, CancellationToken cancellation = default)
        {
            // Recompute only touched contacts. Restrict suggestions before aggregating names and activity.
            foreach (string address in addresses)
            {
                cancellation.ThrowIfCancellationRequested();
                Execute(tx, @"DELETE FROM people_directory WHERE smtp_address=$a;
 INSERT INTO people_directory SELECT $a,json_group_array(DISTINCT p.display_name),max(max(e.received_utc,e.sent_utc)),
 count(DISTINCT e.doc_id) FROM email_people p JOIN emails e USING(doc_id)
 WHERE p.smtp_address=$a AND e.is_deleted=0 AND e.classification_state='ALLOWED' AND e.index_status='OK'
 HAVING count(*)>0", ("$a", address));
            }
        }

        private static void Reclaim(SqliteTransaction tx, string hash)
        {
            Execute(tx, @"DELETE FROM content_vectors WHERE content_hash=$h
 AND NOT EXISTS(SELECT 1 FROM emails WHERE content_hash=$h AND is_deleted=0)", ("$h", hash));
        }

        public bool MoveByLocation(string oldStoreId, string oldEntryId, string newStoreId, string newEntryId, string newFolderPath)
        {
            if (string.IsNullOrEmpty(newStoreId) || string.IsNullOrEmpty(newEntryId))
                throw new ArgumentException("Destination location is required.");
            using var tx = _connection.BeginTransaction();
            // A previously moved/deleted item may have left a tombstone at the destination.
            // Remove it only when the source is live. A live destination still raises a conflict.
            Execute(tx, @"DELETE FROM emails WHERE store_id=$s AND entry_id=$e AND is_deleted=1
 AND EXISTS(SELECT 1 FROM emails WHERE store_id=$oldS AND entry_id=$oldE AND is_deleted=0)",
                ("$s", newStoreId), ("$e", newEntryId), ("$oldS", oldStoreId), ("$oldE", oldEntryId));
            using var cmd = Command(tx, @"UPDATE emails SET store_id=$s,entry_id=$e,folder_path=$f
 WHERE store_id=$oldS AND entry_id=$oldE AND is_deleted=0", ("$s", newStoreId), ("$e", newEntryId),
                ("$f", Folder(newFolderPath)), ("$oldS", oldStoreId), ("$oldE", oldEntryId));
            bool moved = cmd.ExecuteNonQuery() == 1;
            if(moved && Meta(tx,AllowKey+Suffix(oldStoreId,oldEntryId))!=null)
            {
                ForgetGrant(tx,oldStoreId,oldEntryId);
                // Legacy MoveMail has no evidence for protection at the destination.
                WriteBatch(tx,new[]{new MailIndexRecord {StoreId=newStoreId,EntryId=newEntryId,FolderPath=newFolderPath,
                    DecisionVersion=Meta(tx,VersionKey+Suffix(newStoreId,newEntryId)),RevokeManualAllow=true}},CancellationToken.None,false);
            }
            tx.Commit();
            return moved;
        }

        public void DeleteByLocation(string storeId, string entryId)
        {
            using var tx = _connection.BeginTransaction();
            DeleteLocation(tx, storeId, entryId);
            tx.Commit();
        }

        private static void DeleteLocation(SqliteTransaction tx, string storeId, string entryId)
        {
            var previous = Find(tx, storeId, entryId);
            if (previous.HasValue)
            {
                var affected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                TombstoneLocation(tx,previous.Value.Id,storeId,entryId,affected);
                RefreshPeople(tx, affected);
                Reclaim(tx, previous.Value.Hash);
            }
            else ForgetGrant(tx,storeId,entryId);
        }

        private static void TombstoneLocation(SqliteTransaction tx, long docId, string storeId, string entryId,
            HashSet<string> addresses)
        {
            ForgetGrant(tx,storeId,entryId);
            RemoveChildren(tx,docId,addresses);
            Execute(tx, @"UPDATE emails SET is_deleted=1,subject='',body_top='',body_quoted='',
 content_hash='',has_real_attachment=0 WHERE doc_id=$id", ("$id",docId));
        }

        public void UpsertContentVectors(string contentHash, string modelVersion, IReadOnlyList<ContentVectorChunk> chunks)
        {
            if (string.IsNullOrEmpty(modelVersion)) throw new ArgumentException("Model version is required.");
            using var tx = _connection.BeginTransaction();
            using var find = Command(tx, "SELECT body_top FROM emails WHERE content_hash=$h AND is_deleted=0 LIMIT 1", ("$h", contentHash));
            string body = find.ExecuteScalar() as string ?? throw new InvalidOperationException("No live mail references the content.");
            Execute(tx, "DELETE FROM content_vectors WHERE content_hash=$h AND model_version=$m", ("$h", contentHash), ("$m", modelVersion));
            for (int index = 0; index < chunks.Count; index++)
            {
                var chunk = chunks[index];
                if (chunk.Packed.Length != 388 || chunk.CharStart < 0 || chunk.CharLength < 0 ||
                    chunk.CharStart > body.Length - chunk.CharLength || SplitsPair(body, chunk.CharStart) ||
                    SplitsPair(body, chunk.CharStart + chunk.CharLength))
                    throw new ArgumentException("Invalid vector size or UTF-16 span.");
                float scale = BitConverter.ToSingle(chunk.Packed, 384);
                if (float.IsNaN(scale) || float.IsInfinity(scale) || scale < 0)
                    throw new ArgumentException("Invalid vector scale.");
                Execute(tx, "INSERT INTO content_vectors VALUES($h,$m,$i,$s,$n,$v)", ("$h", contentHash),
                    ("$m", modelVersion), ("$i", index), ("$s", chunk.CharStart), ("$n", chunk.CharLength), ("$v", chunk.Packed));
            }
            tx.Commit();
        }

        private static bool SplitsPair(string text, int at) =>
            at > 0 && at < text.Length && char.IsSurrogatePair(text, at - 1);

        public MailSearchSession OpenSearch(MailSearchRequest request) => new MailSearchSession(_connection, request);

        public CentralFilterMatches GetCentralFilterMatches(CentralFilterRequest arguments, CancellationToken cancellationToken = default)
        {
            using var search = OpenCentralFilter(arguments, cancellationToken);
            return search.ReadCentralFilterMatches(arguments.Limit, arguments.StopAfterLimit, cancellationToken,
                useDateWindow: true);
        }

        internal long CountCentralFilterMatches(CentralFilterRequest arguments, CancellationToken cancellationToken)
        {
            using var search = OpenCentralFilter(arguments, cancellationToken);
            return search.CountCentralFilterMatches(cancellationToken);
        }

        private MailSearchSession OpenCentralFilter(CentralFilterRequest arguments, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var request = arguments.Request;
            if (arguments.Limit < 1 || arguments.Limit > 150 || request == null ||
                string.IsNullOrWhiteSpace(request.StoreId) || request.StoreIds?.Contains(request.StoreId, StringComparer.Ordinal) != true ||
                string.IsNullOrWhiteSpace(request.FolderPathExact) || Folder(request.FolderPathExact!).Length == 0 ||
                !string.IsNullOrEmpty(request.FolderPathPrefix))
                throw new ArgumentException("Central filtering requires one exact source folder and a bounded limit.");

            return new MailSearchSession(_connection, request, MailSortOrder.Newest);
        }

        public IReadOnlyList<MailSearchResult> Search(MailSearchRequest request, CancellationToken cancellationToken = default)
        {
            using var search = OpenSearch(request);
            return search.ReadPage(cancellationToken);
        }

        public long CountMatches(MailSearchRequest request, CancellationToken cancellationToken = default)
        {
            // Count confirmed hits in the same permission-filtered snapshot used for ordinary search.
            using var search = OpenSearch(request);
            long count = 0;
            IReadOnlyList<MailSearchResult> page;
            while ((page = search.ReadPage(cancellationToken)).Count != 0) count += page.Count;
            return count;
        }
    }
}
