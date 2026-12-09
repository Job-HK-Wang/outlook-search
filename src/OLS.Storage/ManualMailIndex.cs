using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using Microsoft.Data.Sqlite;

namespace OLS.Storage
{
    public class MailLocation
    {
        public string StoreId { get; set; } = "";
        public string EntryId { get; set; } = "";
        public string FolderPath { get; set; } = "";
    }

    public sealed class MailIndexStatusInfo : MailLocation
    {
        public bool Indexed { get; set; }
        public bool Deleted { get; set; }
        public string ClassificationState { get; set; } = "";
        public string IndexStatus { get; set; } = "";
        public bool FolderMatches { get; set; }
        public string DecisionVersion { get; set; } = "";
        public string? ManualAllowFingerprint { get; set; }
        public bool ReceiptConfirmed { get; set; }
    }

    public sealed class ManualDecision
    {
        public string EntryId { get; set; } = "";
        public string Version { get; set; } = "";
        public string? Fingerprint { get; set; }
    }

    public sealed class IngestResult
    {
        public MailLocation[] DemotedEntries { get; set; } = Array.Empty<MailLocation>();
        public MailLocation[] StaleEntries { get; set; } = Array.Empty<MailLocation>();
        // Missing only in receipts from older Workers.
        public int? ChangedCount { get; set; }
    }

    public sealed partial class MailIndexRepository
    {
        private const string AllowKey = "manual_allow:";
        private const string VersionKey = "manual_version:";
        private const string ReceiptKey = "manual_receipt:";

        private static string Prefix(string store) => store.Length.ToString(CultureInfo.InvariantCulture) + ":" + store + ":";
        private static string Suffix(string store, string entry) => Prefix(store) + entry;

        private static string? Meta(SqliteTransaction tx, string key)
        {
            using var cmd = Command(tx, "SELECT value FROM index_meta WHERE key=$k", ("$k",key));
            return cmd.ExecuteScalar() as string;
        }
        private static void SetMeta(SqliteTransaction tx, string key, string? value)
        {
            if (value == null) Execute(tx,"DELETE FROM index_meta WHERE key=$k",("$k",key));
            else Execute(tx,"INSERT OR REPLACE INTO index_meta(key,value) VALUES($k,$v)",("$k",key),("$v",value));
        }

        private static bool ValidFingerprint(string value) => value.Length == 67 &&
            value.StartsWith("v1:",StringComparison.Ordinal) && value.Skip(3).All(c => c >= '0' && c <= '9' || c >= 'a' && c <= 'f');

        // A version survives revocation. A stale null/empty-grant snapshot must not erase a later grant.
        private static void Decide(SqliteTransaction tx, string suffix, string? fingerprint)
        {
            SetMeta(tx,AllowKey+suffix,fingerprint);
            SetMeta(tx,VersionKey+suffix,Guid.NewGuid().ToString("N"));
        }

        private static void ForgetGrant(SqliteTransaction tx, string store, string entry)
        {
            var suffix=Suffix(store,entry);
            if (Meta(tx,AllowKey+suffix)!=null) Decide(tx,suffix,null);
        }

        private static void ClearDecisions(SqliteTransaction tx,string? store)
        {
            string prefix=store==null?"":Prefix(store);
            foreach(var kind in new[]{AllowKey,VersionKey,ReceiptKey})
                Execute(tx,"DELETE FROM index_meta WHERE substr(key,1,length($p))=$p",("$p",kind+prefix));
        }

        public ManualDecision[] GetManualAllows(string store, string? afterEntry=null, int pageSize=-1)
        {
            if(pageSize!=-1 && (pageSize<1 || pageSize>500)) throw new ArgumentOutOfRangeException(nameof(pageSize));
            using var tx=_connection.BeginTransaction(deferred:true);
            var prefix=VersionKey+Prefix(store);
            using var cmd=Command(tx,@"SELECT substr(v.key,length($p)+1),v.value,a.value FROM index_meta v
 LEFT JOIN index_meta a ON a.key=$a || substr(v.key,length($p)+1)
 WHERE v.key > $after AND v.key < $end ORDER BY v.key LIMIT $limit",("$p",prefix),("$after",prefix+(afterEntry??"")),("$end",prefix.Substring(0,prefix.Length-1)+";"),("$limit",pageSize),("$a",AllowKey+Prefix(store)));
            using var reader=cmd.ExecuteReader();
            var rows=new List<ManualDecision>();
            while(reader.Read()) rows.Add(new ManualDecision { EntryId=reader.GetString(0),Version=reader.GetString(1),
                Fingerprint=reader.IsDBNull(2)?null:reader.GetString(2) });
            return rows.ToArray();
        }

        public MailIndexStatusInfo[] GetMailIndexStatus(MailLocation[] locations, Guid? operationId=null)
        {
            if(locations.Length>50) throw new ArgumentOutOfRangeException(nameof(locations));
            using var tx=_connection.BeginTransaction(deferred:true);
            return locations.Select(loc=>{
                var suffix=Suffix(loc.StoreId,loc.EntryId);
                var state=new MailIndexStatusInfo { StoreId=loc.StoreId,EntryId=loc.EntryId,
                    ManualAllowFingerprint=Meta(tx,AllowKey+suffix),DecisionVersion=Meta(tx,VersionKey+suffix)??"",
                    ReceiptConfirmed=operationId.HasValue && Meta(tx,ReceiptKey+suffix)==operationId.Value.ToString("N") };
                using var cmd=Command(tx,@"SELECT is_deleted,CASE WHEN " + PolicyVisibility("") +
                    @" THEN classification_state ELSE 'PENDING' END,index_status,folder_path
 FROM emails WHERE store_id=$s AND entry_id=$e",("$s",loc.StoreId),("$e",loc.EntryId));
                using var r=cmd.ExecuteReader();
                if(r.Read())
                {
                    state.Indexed=true; state.Deleted=r.GetInt64(0)!=0; state.ClassificationState=r.GetString(1);
                    state.IndexStatus=r.GetString(2);state.FolderMatches=r.GetString(3)==Folder(loc.FolderPath);
                }
                return state;
            }).ToArray();
        }

        public IngestResult CommitManualBatch(Guid operation, IReadOnlyList<MailIndexRecord> records,bool revoke,CancellationToken token)
        {
            if(operation==Guid.Empty || records.Count==0 || records.Count>50) throw new ArgumentException("Invalid manual operation.");
            using var tx=_connection.BeginTransaction();
            var seen=new HashSet<string>(StringComparer.Ordinal);
            foreach(var m in records)
            {
                token.ThrowIfCancellationRequested();
                var key=Suffix(m.StoreId,m.EntryId);
                if(!seen.Add(key) || string.IsNullOrEmpty(m.StoreId) || string.IsNullOrEmpty(m.EntryId) ||
                    m.DecisionVersion==null || (m.ManualAllowFingerprint!=null && (revoke || !ValidFingerprint(m.ManualAllowFingerprint) ||
                    m.ClassificationState!="ALLOWED" || m.IndexStatus!="OK"))) throw new ArgumentException("Invalid manual item.");
                if((Meta(tx,VersionKey+key)??"")!=m.DecisionVersion) throw new InvalidOperationException("stale_manual_decision");
            }
            var result=WriteBatch(tx,records,token,true);
            if(result.StaleEntries.Length!=0)throw new InvalidOperationException("stale_manual_move");
            foreach(var m in records)
            {
                var key=Suffix(m.StoreId,m.EntryId);
                Decide(tx,key,revoke?null:m.ManualAllowFingerprint);
                SetMeta(tx,ReceiptKey+key,operation.ToString("N"));
            }
            token.ThrowIfCancellationRequested();
            tx.Commit();
            return result;
        }
    }
}
