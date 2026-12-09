using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Data.Sqlite;
using OLS.Core;
using OLS.Storage;

public sealed class RankingCorpus
{
    public int Version { get; set; }
    public MailIndexRecord[] Messages { get; set; } = Array.Empty<MailIndexRecord>();
    public CorpusQuery[] Queries { get; set; } = Array.Empty<CorpusQuery>();
}
public sealed class CorpusQuery
{
    public string Id { get; set; } = "";
    public string Type { get; set; } = "";
    public MailSearchRequest Request { get; set; } = new MailSearchRequest();
    public ExpectedMail[] Expected { get; set; } = Array.Empty<ExpectedMail>();
}
public sealed class ExpectedMail
{
    public string EntryId { get; set; } = "";
    public int Relevance { get; set; }
}

internal static class Step1aChecks
{
    internal static int Run(string[] args)
    {
        try
        {
#if NET10_0_OR_GREATER
            if (!OperatingSystem.IsWindows()) throw new PlatformNotSupportedException("The index requires Windows DPAPI.");
#endif
            if (args[0] == "--step1a-key")
            {
                using var start = EventWaitHandle.OpenExisting(args[2]);
                Console.WriteLine("READY");
                if (!start.WaitOne(TimeSpan.FromSeconds(30))) throw new TimeoutException();
                Console.WriteLine(KeyDigest(args[1]));
                return 0;
            }
            if (args.Length != 5 || !Guid.TryParseExact(args[2], "N", out var generation))
                throw new ArgumentException("Invalid fixture arguments.");
            bool bench = args[0] == "--step1a-bench";
            long activeWalBytes;
            if (!bench && args[0] != "--step1a") throw new ArgumentException("Unknown test mode.");
            string dir = SqlCipherFixture.DatabaseDirectory(args[1], generation);
            Directory.CreateDirectory(dir);
            string path = Path.Combine(dir, "index.db");
            string keyPath = Path.Combine(dir, "key.dpapi");
            if (!bench) CheckKey(dir);
            var cipher = SqlCipherDatabase.Initialize(Path.Combine(args[1], "bin"), args[3]);
            var gate = new IndexOpenGate(dir, @"Local\OLS_Step1a_" + args[2], path, generation);
            var budget = TimeSpan.FromSeconds(5);
            Require(gate.TryAcquireWriter(budget, out var lease) == IndexGateStatus.Acquired, "writer lease");
            using (lease)
            {
                byte[] key = DpapiKeyStore.LoadOrCreateForWriter(keyPath, path);
                try
                {
                    using var db = cipher.Open(path, SqliteOpenMode.ReadWriteCreate, key);
                    Require((string)Scalar(db, "PRAGMA journal_mode=WAL") == "wal", "WAL");
                    cipher.EnablePersistentWal(db);
                    lease!.CompleteOpening();
                    MailIndexSchema.Initialize(db);
                    MailIndexSchema.Initialize(db);
                    if (bench)
                    {
                        SqliteConnection OpenReader() => cipher.Open(path, SqliteOpenMode.ReadWrite, key, interactiveReadCache: true);
                        using var reader = OpenReader();
                        Step1aBenchmark.Run(db, reader, OpenReader, args[4]);
                    }
                    else
                    {
                        LabelPolicyChecks.Run(cipher, dir, key);
                        Step1bChecks.Run(db);
                        StoreClearChecks.Run(db);
                        WriterOptimizationChecks.Run(db);
                        CheckManualMail(db);
                        RunCorpus(db, args[4]);
                        CheckCopiesAndTransactions(db);
                        CheckFolderScopes(db);
                        using var second = cipher.Open(path, SqliteOpenMode.ReadWrite, key);
                        CheckPaging(db, second);
                        CheckDeletedContent(db);
                    }
                    activeWalBytes = SqlCipherFixture.RequireNoPlaintext(path, true);
                    Require(lease.TryPublishClean(budget, () =>
                    {
                        try { return (long)Scalar(db, "PRAGMA wal_checkpoint(TRUNCATE)") == 0; }
                        finally { db.Dispose(); }
                    }) == IndexGateStatus.Acquired, "publish clean");
                }
                finally { Array.Clear(key, 0, key.Length); }
            }
            SqlCipherFixture.RequireNoPlaintext(path, false);
            if (!bench)
            {
                var before = Snapshot(dir);
                Require(gate.TryAcquireOfflineReader(out var read) == IndexGateStatus.Acquired, "offline lease");
                using (read)
                {
                    byte[] key = DpapiKeyStore.LoadForOfflineReader(keyPath);
                    try
                    {
                        using var db = cipher.Open(path, SqliteOpenMode.ReadOnly, key);
                        MailIndexSchema.Verify(db);
                        Require(new MailIndexRepository(db).Search(new MailSearchRequest { Query = "USB-C" }).Count > 0, "offline search");
                        Require(new MailIndexRepository(db).Search(new MailSearchRequest
                            { StoreId = "missing-mail-fixture", SubjectContains = "委會限購 qa32" }).Single().EntryId == "simplified",
                            "folded subject filter on an offline connection");
                    }
                    finally { Array.Clear(key, 0, key.Length); }
                }
                Require(before.SequenceEqual(Snapshot(dir)), "offline files changed");
            }
            Console.WriteLine("STEP1A_PASS|" + (Environment.Is64BitProcess ? "x64" : "x86") + "|" +
                activeWalBytes.ToString(CultureInfo.InvariantCulture));
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex); // Synthetic fixture process only.
            return 1;
        }
    }

    private static string[] Snapshot(string dir)
    {
        using var sha = SHA256.Create();
        return Directory.GetFiles(dir).OrderBy(p => p, StringComparer.Ordinal)
            .Select(p => Path.GetFileName(p) + "|" + File.GetLastWriteTimeUtc(p).Ticks + "|" +
                BitConverter.ToString(sha.ComputeHash(File.ReadAllBytes(p)))).ToArray();
    }

    private static object Scalar(SqliteConnection db, string sql)
    {
        using var cmd = db.CreateCommand();
        cmd.CommandText = sql;
        return cmd.ExecuteScalar()!;
    }

    private static string KeyDigest(string dir)
    {
        byte[] key = DpapiKeyStore.LoadOrCreateForWriter(Path.Combine(dir, "key.dpapi"), Path.Combine(dir, "index.db"));
        try
        {
            Require(key.Length == 32, "key length");
            using var sha = SHA256.Create();
            return BitConverter.ToString(sha.ComputeHash(key));
        }
        finally { Array.Clear(key, 0, key.Length); }
    }

    private static void CheckKey(string dir)
    {
        string file = Path.Combine(dir, "key.dpapi");
        string path = Path.Combine(dir, "index.db");
        Throws<FileNotFoundException>(() => DpapiKeyStore.LoadForOfflineReader(file));
        File.WriteAllBytes(path, new byte[] { 42 });
        Throws<CryptographicException>(() => DpapiKeyStore.LoadOrCreateForWriter(file, path));
        Require(!File.Exists(file) && File.ReadAllBytes(path).SequenceEqual(new byte[] { 42 }), "existing DB preserved");
        File.Delete(path);

        string eventName = @"Local\OLS_KeyTest_" + Guid.NewGuid().ToString("N");
        using var start = new EventWaitHandle(false, EventResetMode.ManualReset, eventName);
        var children = new List<Process>();
        try
        {
            for (int i = 0; i < 3; i++)
            {
                using var self = Process.GetCurrentProcess();
                var info = new ProcessStartInfo(self.MainModule!.FileName, "--step1a-key \"" + dir + "\" " + eventName)
                { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true };
                children.Add(Process.Start(info)!);
            }
            foreach (var child in children)
            {
                var ready = child.StandardOutput.ReadLineAsync();
                Require(ready.Wait(30000) && ready.Result == "READY", "key child startup");
            }
            var local = Enumerable.Range(0, 4).Select(_ => Task.Run(() => { start.WaitOne(); return KeyDigest(dir); })).ToArray();
            start.Set();
            Task.WaitAll(local);
            string expected = KeyDigest(dir);
            Require(local.All(t => t.Result == expected), "thread key race");
            foreach (var child in children)
                Require(child.WaitForExit(30000) && child.ExitCode == 0 && child.StandardOutput.ReadLine() == expected, "process key race");
        }
        finally
        {
            start.Set();
            foreach (var child in children) child.Dispose();
        }
        Require(Directory.GetFiles(dir, "*.tmp").Length == 0, "temporary key residue");
        byte[] valid = File.ReadAllBytes(file);
        byte[] tampered = (byte[])valid.Clone();
        tampered[tampered.Length - 1] ^= 1;
        File.WriteAllBytes(file, tampered);
        Throws<CryptographicException>(() => DpapiKeyStore.LoadForOfflineReader(file));
        Throws<CryptographicException>(() => DpapiKeyStore.LoadOrCreateForWriter(file, path));
        Require(File.ReadAllBytes(file).SequenceEqual(tampered), "tampered key overwritten");
        File.WriteAllBytes(file, valid);
    }

    private static void RunCorpus(SqliteConnection db, string file)
    {
        using var input = File.OpenRead(file);
        var corpus = (RankingCorpus)new DataContractJsonSerializer(typeof(RankingCorpus)).ReadObject(input)!;
        var ids = new HashSet<string>(corpus.Messages.Select(m => m.EntryId));
        var repo = new MailIndexRepository(db);
        Require(corpus.Version == 1 && ids.Count == corpus.Messages.Length && corpus.Queries.Select(q => q.Id).Distinct().Count() == 25, "corpus IDs");
        Require(corpus.Queries.Count(q => q.Type == "negative") == 5 &&
                corpus.Queries.Count(q => q.Type == "cross_lingual_semantic") >= 10 &&
                corpus.Queries.Length == 25, "corpus counts");
        repo.UpsertBatch(corpus.Messages);
        repo.UpsertBatch(corpus.Messages);
        foreach (var q in corpus.Queries)
        {
            Require(q.Expected.All(e => ids.Contains(e.EntryId) && e.Relevance > 0) &&
                (q.Type == "negative") == (q.Expected.Length == 0), "corpus relevance");
            if (q.Type == "cross_lingual_semantic") continue;
            Require(q.Type == "lexical" || q.Type == "negative", "corpus type");
            var actual = repo.Search(q.Request);
            Require(actual.Select(x => x.EntryId).SequenceEqual(q.Expected.Select(e => e.EntryId)), "corpus " + q.Id);
        }
        Require((long)Scalar(db, "SELECT interaction_count FROM people_directory WHERE smtp_address='amy.lab@example.test'") == 1, "contact replay");
        var title = repo.Search(new MailSearchRequest { Query = "\"M402-X90\"" }).Single();
        var hit = title.Highlights.First();
        Require(title.Reason == "主旨型號" && title.Subject.Substring(hit.Start, hit.Length) == "M402-X90", "original title offsets");
        var quoted = repo.Search(new MailSearchRequest { Query = "archiveonly", IncludeQuoted = true }).Single();
        Require(quoted.SnippetField==MailSearchField.Body && quoted.SnippetStart>=0 &&
            quoted.Highlights.Any(hit=>hit.Field==MailSearchField.Body && hit.Start>=quoted.SnippetStart &&
                hit.Start+hit.Length<=quoted.SnippetStart+quoted.Snippet.Length),"quoted snippet offsets");
        Require(quoted.FromQuotedText && quoted.Reason == "命中引文", "quote-only evidence");
    }

    private static void CheckCopiesAndTransactions(SqliteConnection db)
    {
        var repo = new MailIndexRepository(db);
        long Count(string table) => (long)Scalar(db, "SELECT count(*) FROM " + table);
        long Visible() => repo.CountMatches(new MailSearchRequest { Query = "samecopy", PageSize = 1 });
        for (int order = 0; order < 2; order++)
        {
            var copies = Enumerable.Range(0, 3).Select(i => new MailIndexRecord {
                StoreId = i == 2 ? "pst" : "exchange", EntryId = "copy" + i, FolderPath = "Inbox/" + i,
                Subject = "samecopy", BodyTop = "A\U0001f600B", BodyQuoted = "samecopy",
                ClassificationState = i == 2 ? "RESTRICTED" : "ALLOWED"
            }).ToArray();
            repo.UpsertBatch(copies);
            string hash = ContentHash.Compute(copies[0].Subject, copies[0].BodyTop);
            var chunk = new ContentVectorChunk { CharStart = 1, CharLength = 2, Packed = new byte[388] };
            repo.UpsertContentVectors(hash, "fixture-v1", new[] { chunk });
            repo.UpsertContentVectors(hash, "fixture-v1", new[] { chunk });
            Throws<ArgumentException>(() => repo.UpsertContentVectors(hash, "fixture-v1",
                new[] { chunk, new ContentVectorChunk { CharStart = 2, Packed = new byte[388] } }));
            Require(Count("content_vectors") == 1 && Visible() == 2 &&
                (long)Scalar(db, "SELECT count(*) FROM emails WHERE subject='samecopy' AND is_deleted=0") == 3, "three locations");
            var both = repo.Search(new MailSearchRequest { Query = "samecopy", IncludeQuoted = true });
            Require(both.Count == 2 && both.All(h => !h.FromQuotedText), "body and quote dedup");
            long id = both.Single(x => x.EntryId == "copy0").DocId;
            Require(repo.MoveByLocation("exchange", "copy0", "exchange", "moved", "Moved/Target"), "move");
            Require(repo.Search(new MailSearchRequest { FolderPathPrefix = "Moved", StoreId = "exchange" }).Single().DocId == id, "move identity");
            repo.DeleteByLocation("exchange", "moved");
            if (order == 0) repo.DeleteByLocation("pst", "copy2");
            else repo.DeleteByLocation("exchange", "copy1");
            Require(Visible() == (order == 0 ? 1 : 0) && Count("content_vectors") == 1, "last live reference");
            if (order == 0) repo.DeleteByLocation("exchange", "copy1");
            else repo.DeleteByLocation("pst", "copy2");
            Require(Count("content_vectors") == 0 && Visible() == 0, "orphan collection");
        }
        var first = new MailIndexRecord { StoreId = "test", EntryId = "rollback1", Subject = "atomicchange", ClassificationState = "ALLOWED" };
        var bad = new MailIndexRecord { StoreId = "test", EntryId = "rollback2", ClassificationState = "INVALID" };
        long before = Count("emails");
        Throws<ArgumentOutOfRangeException>(() => repo.UpsertBatch(Enumerable.Repeat(first, 51).ToArray()));
        Throws<SqliteException>(() => repo.UpsertBatch(new[] { first, bad }));
        Require(Count("emails") == before && repo.Search(new MailSearchRequest { Query = first.Subject }).Count == 0, "rollback");
        repo.UpsertBatch(new[] { first });
        repo.UpsertContentVectors(ContentHash.Compute(first.Subject, ""), "fixture", new[] { new ContentVectorChunk { Packed = new byte[388] } });
        first.Subject = "editedmail";
        first.ClassificationState = "PENDING";
        repo.UpsertBatch(new[] { first });
        Require(Count("content_vectors") == 0 && repo.Search(new MailSearchRequest { Query = first.Subject }).Count == 0, "edit orphan and pending");
        first.ClassificationState = "ALLOWED";
        first.IndexStatus = "UNREADABLE";
        repo.UpsertBatch(new[] { first });
        Require(repo.Search(new MailSearchRequest { Query = first.Subject }).Count == 0, "unreadable excluded");
        first.IndexStatus = "OK";
        first.FolderPath = "Archive/2026";
        first.Attachments = new[] { new MailAttachment { Filename = "A\U0001f600林B.txt" } };
        repo.UpsertBatch(new[] { first });
        Require(repo.Search(new MailSearchRequest { FolderPathPrefix = "Archive", AttachmentName = "\U0001f600林" }).Count == 1,
            "two Unicode code points in attachment substring");
        Require(repo.Search(new MailSearchRequest { FolderPathPrefix = "Arch" }).Count == 0, "folder component boundary");
        Require(repo.Search(new MailSearchRequest { Query = "???" }).Count == 0, "empty FTS expression");
    }

    private static void CheckDeletedContent(SqliteConnection db)
    {
        const string store = "tombstone-fixture";
        var repo = new MailIndexRepository(db);
        MailIndexRecord Message(string id, string folder) => new MailIndexRecord {
            StoreId=store, EntryId=id, FolderPath=folder, ClassificationState="ALLOWED",
            Subject="scrubfixture", BodyTop="retained body", BodyQuoted="retained quote",
            Attachments=new[] {new MailAttachment {Filename="scrub.pdf"}},
            People=new[] {new MailPerson {Role="TO",SmtpAddress="scrub-fixture@example.invalid",DisplayName="Fixture"}}
        };
        var live = Message("live","Live");
        var direct = Message("direct","Live");
        repo.UpsertBatch(new[] {live,direct,Message("reconciled","Reconcile"),Message("relocated","Excluded")});
        long directId = repo.Search(new MailSearchRequest {StoreId=store}).Single(r=>r.EntryId=="direct").DocId;
        repo.UpsertContentVectors(ContentHash.Compute(live.Subject,live.BodyTop),"shared-scrub",
            new[] {new ContentVectorChunk {CharStart=0,CharLength=1,Packed=new byte[388]}});
        repo.DeleteByLocation(store,"direct");
        Require(repo.DeleteReconciledEntries(store,"Reconcile",new[] {"reconciled"},CancellationToken.None).Count==1,
            "confirmed reconciliation did not tombstone");
        Require(repo.RelocateFolderEntries(store,"Excluded",new Dictionary<string,string?> {["relocated"]=null}).Removed==1,
            "excluded relocation did not tombstone");
        long Residue(string columns) => (long)Scalar(db,"SELECT count(*) FROM emails WHERE store_id='tombstone-fixture' AND is_deleted=1 AND ("+columns+")");
        const string payload = "subject<>'' OR body_top<>'' OR body_quoted<>'' OR content_hash<>'' OR has_real_attachment<>0";
        Require(Residue("1=1")==3 && Residue(payload)==0 &&
            (long)Scalar(db,@"SELECT count(*) FROM emails e WHERE e.store_id='tombstone-fixture' AND e.is_deleted=1 AND
 (e.doc_id IN (SELECT rowid FROM mail_fts) OR e.doc_id IN (SELECT rowid FROM mail_quoted_fts) OR
 e.doc_id IN (SELECT doc_id FROM attachments) OR e.doc_id IN (SELECT doc_id FROM email_people))")==0,
            "tombstoning retained an indexed content payload");
        Require(repo.Search(new MailSearchRequest {StoreId=store, Query="scrubfixture"}).Single().EntryId==live.EntryId &&
            (long)Scalar(db,"SELECT count(*) FROM content_vectors WHERE model_version='shared-scrub'")==1,
            "tombstoning touched the live copy or its shared vector");
        repo.UpsertBatch(new[] {direct});
        Require(repo.Search(new MailSearchRequest {StoreId=store}).Single(r=>r.EntryId=="direct").DocId==directId,
            "a tombstoned identity could not be re-indexed");

        repo.UpsertBatch(Enumerable.Range(0,50).Select(i=>Message("legacy-"+i,"Legacy")).ToArray());
        repo.UpsertBatch(new[] {Message("legacy-50","Legacy")});
        using var command = db.CreateCommand();
        command.CommandText = "UPDATE emails SET is_deleted=1 WHERE store_id='tombstone-fixture' AND folder_path='Legacy'";
        command.ExecuteNonQuery();
        using var stop = new CancellationTokenSource();
        stop.Cancel();
        Throws<OperationCanceledException>(()=>repo.ScrubDeletedContent(stop.Token));
        Require(Residue(payload)==51,"cancelled migration cleared content");

        // Interrupt the write to the cursor after the batch has changed rows.
        command.CommandText = @"CREATE TEMP TRIGGER abort_scrub BEFORE INSERT ON index_meta
 WHEN new.key='deleted_content_scrub_v1' BEGIN SELECT RAISE(ABORT,'fixture interrupted'); END";
        command.ExecuteNonQuery();
        try { Throws<SqliteException>(()=>repo.ScrubDeletedContent(CancellationToken.None)); }
        finally
        {
            command.CommandText = "DROP TRIGGER abort_scrub";
            command.ExecuteNonQuery();
        }
        Require(Residue(payload)==51 &&
            (long)Scalar(db,"SELECT count(*) FROM index_meta WHERE key='deleted_content_scrub_v1'")==0,
            "interrupted migration committed content without its cursor");
        var batchSizes = new List<int>();
        bool complete = false;
        for (int i=0;i<100 && !complete;i++)
        {
            var result = new MailIndexRepository(db).ScrubDeletedContent(CancellationToken.None);
            if (result.Cleared!=0) batchSizes.Add(result.Cleared);
            complete = result.Complete;
        }
        Require(complete && batchSizes.Sum()==51 && batchSizes.All(count=>count<=50) && batchSizes.Count>=2 &&
            Residue(payload)==0,"resumed migration did not clear all legacy content in bounded batches");
        long writes = (long)Scalar(db,"SELECT total_changes()");
        Require(repo.ScrubDeletedContent(CancellationToken.None)==(0,true) &&
            (long)Scalar(db,"SELECT total_changes()")==writes,"completed migration kept writing");
    }

    private static void CheckManualMail(SqliteConnection db)
    {
        var repo=new MailIndexRepository(db);
        const string store="manual-check";
        var loc=new MailLocation {StoreId=store,EntryId="one",FolderPath="Inbox"};
        string fingerprint="v1:"+new string('e',64);
        MailIndexRecord Mail(string version,string? fp=null)=>new MailIndexRecord {
            StoreId=store,EntryId=loc.EntryId,FolderPath=loc.FolderPath,ClassificationState="ALLOWED",Subject="priority mail",
            DecisionVersion=version,ManualAllowFingerprint=fp,People=new[]{new MailPerson{SmtpAddress="fixture@example.test",Role="TO"}}};
        var grant=Guid.NewGuid();
        repo.CommitManualBatch(grant,new[]{Mail("",fingerprint)},false,default);
        var status=repo.GetMailIndexStatus(new[]{loc},grant).Single();
        Require(status.FolderMatches && status.ReceiptConfirmed && status.ManualAllowFingerprint==fingerprint,"grant receipt");
        Require(!repo.GetMailIndexStatus(new[]{loc},Guid.NewGuid()).Single().ReceiptConfirmed,"existing row is not a receipt");
        var revoked=Mail(status.DecisionVersion);
        revoked.ClassificationState="PENDING";revoked.Subject="";revoked.People=Array.Empty<MailPerson>();
        repo.CommitManualBatch(Guid.NewGuid(),new[]{revoked},true,default);
        Require(repo.IngestBatch(new[]{Mail(status.DecisionVersion,fingerprint)},default).StaleEntries.Length==1,"old allow rejected");
        Require(repo.Search(new MailSearchRequest{StoreId=store}).Count==0,"revoked absent from search");
        string version=repo.GetManualAllows(store).Single().Version;
        repo.CommitManualBatch(Guid.NewGuid(),new[]{Mail(version,fingerprint)},false,default);
        Require(repo.IngestBatch(new[]{revoked},default).StaleEntries.Length==1,"old pending rejected");
        Require(repo.Search(new MailSearchRequest{StoreId=store}).Count==1,"new grant survives stale pending");
        Throws<ArgumentException>(()=>repo.CommitManualBatch(Guid.NewGuid(),new[]{Mail(repo.GetManualAllows(store).Single().Version),new MailIndexRecord()},false,default));
        Require(repo.GetManualAllows(store).Single().Fingerprint==fingerprint,"invalid batch rollback");
        repo.DeleteByLocation(store,loc.EntryId);
        Require(repo.GetManualAllows(store).All(v=>v.Fingerprint==null),"delete revokes");
        repo.ClearStore(store);
        Require(repo.GetManualAllows(store).Length==0,"clear store erases decisions");
        var source=Mail("",fingerprint);
        source.InternetMessageId="manual-move@example.test";
        repo.CommitManualBatch(Guid.NewGuid(),new[]{source},false,default);
        var moved=Mail("",fingerprint);
        moved.EntryId="moved";moved.InternetMessageId=source.InternetMessageId;
        moved.PreviousStoreId=store;moved.PreviousEntryId=source.EntryId;
        moved.PreviousDecisionVersion=repo.GetManualAllows(store).Single().Version;
        repo.IngestBatch(new[]{moved},default);
        var decisions=repo.GetManualAllows(store);
        Require(decisions.Single(x=>x.EntryId=="moved").Fingerprint==fingerprint &&
            decisions.Single(x=>x.EntryId==source.EntryId).Fingerprint==null,"only verified move carries a grant");
        var first=repo.GetManualAllows(store,null,1).Single();
        Require(repo.GetManualAllows(store,first.EntryId,1).Single().EntryId!=first.EntryId,"decision paging");
        var copy=Mail("",fingerprint);
        copy.StoreId="manual-copy";copy.InternetMessageId=source.InternetMessageId;
        Require(repo.IngestBatch(new[]{copy},default).DemotedEntries.Length==1 &&
            repo.Search(new MailSearchRequest{StoreId=copy.StoreId}).Count==0,"copied mail needs independent grant");
        var changed=Mail(decisions.Single(x=>x.EntryId=="moved").Version);
        changed.EntryId="moved";changed.ClassificationState="RESTRICTED";changed.RevokeManualAllow=true;
        repo.IngestBatch(new[]{changed},default);
        Require(repo.GetManualAllows(store).All(x=>x.Fingerprint==null) &&
            repo.Search(new MailSearchRequest{StoreId=store}).Count==0,"changed protection purges searchable content and grant");
        repo.ClearStore(copy.StoreId);
        repo.ClearStore(store);
    }

    private static void CheckFolderScopes(SqliteConnection db)
    {
        const string store = "folder-mailbox", pst = "folder-pst", parent = "//郵件/專案 A";
        var repo = new MailIndexRepository(db);
        MailIndexRecord Item(string id, string path, string source = store) => new MailIndexRecord
        {
            StoreId = source, EntryId = id, FolderPath = path, ReceivedUtc = 1,
            Subject = "foldercheck", ClassificationState = "ALLOWED"
        };
        var parentMail = Enumerable.Range(1, 243).Select(i =>
        {
            var mail = Item("parent-" + i, parent);
            mail.ReceivedUtc = 10 + (i % 7);
            return mail;
        }).ToArray();
        var child = Item("child", parent + "/安規");
        child.Subject = "quotation";
        child.BodyQuoted = "foldercheck";
        child.People = new[] { new MailPerson { Role = "FROM", DisplayName = "Amy", SmtpAddress = "amy@example.test" } };
        child.Attachments = new[] { new MailAttachment { Filename = "UL-report.pdf" } };
        var restricted = Item("restricted", parent);
        restricted.ClassificationState = "RESTRICTED";
        var unreadable = Item("unreadable", parent);
        unreadable.IndexStatus = "UNREADABLE";
        var deleted = Item("deleted", parent);
        var records = parentMail.Concat(new[] { child, restricted, unreadable, deleted,
            Item("similar", parent + "1"), Item("other-parent", "//郵件/其他/專案 A"), Item("other-store", parent, pst) }).ToArray();
        for (int offset = 0; offset < records.Length; offset += 50) repo.UpsertBatch(records.Skip(offset).Take(50).ToArray());
        repo.DeleteByLocation(store, deleted.EntryId);

        var request = new MailSearchRequest { StoreId = store, StoreIds = new[] { store, pst }, PageSize = 19,
            FolderPathExact = @"\\郵件\專案 A\" };
        var chronological = parentMail.OrderByDescending(m => m.ReceivedUtc).Select(m => m.EntryId).ToArray();
        Require(ReadAll(request).SequenceEqual(chronological), "exact folder without keyword and with normalized path");
        request.FolderPathPrefix = parent;
        Require(ReadAll(request).SequenceEqual(chronological), "exact folder and prefix intersect");
        request.StoreIds = new[] { pst };
        Require(ReadAll(request).Length == 0, "folder store and authorized stores intersect");
        request.StoreIds = new[] { store, pst };
        request.FolderPathExact = null;
        Require(ReadAll(request).SequenceEqual(chronological.Concat(new[] { child.EntryId })), "prefix includes only actual descendants in the same store");
        request.Query = "foldercheck";
        request.SortOrder = MailSortOrder.Newest;
        Require(ReadAll(request).SequenceEqual(chronological), "prefix keyword and quoted text excluded across pages");
        request.IncludeQuoted = true;
        Require(ReadAll(request).SequenceEqual(chronological.Concat(new[] { child.EntryId })), "prefix keyword and quoted text included across pages");
        request.SortOrder = MailSortOrder.Oldest;
        Require(ReadAll(request).SequenceEqual(new[] { child.EntryId }.Concat(parentMail.OrderBy(m => m.ReceivedUtc).Select(m => m.EntryId))),
            "folder oldest stable paging");
        request.SortOrder = MailSortOrder.Relevance;
        var relevant = ReadAll(request);
        Require(relevant.Length == 244 && relevant.Distinct().Count() == 244 && relevant.Contains(child.EntryId), "folder relevance paging");
        request.From = "amy@example.test";
        request.AttachmentName = "UL-report";
        request.HasRealAttachment = true;
        request.DateFromUtc = 1;
        request.DateToUtc = 2;
        Require(ReadAll(request).SequenceEqual(new[] { child.EntryId }), "folder scope with keyword, attachment, people and dates");

        string[] ReadAll(MailSearchRequest filter)
        {
            using var search = repo.OpenSearch(filter);
            var entries = new List<string>();
            do entries.AddRange(search.ReadWindow(filter.PageSize, default).Select(m => m.EntryId));
            while (search.HasMore);
            return entries.ToArray();
        }
    }

    private static void CheckPaging(SqliteConnection writer, SqliteConnection reader)
    {
        var repo = new MailIndexRepository(writer);
        var records = Enumerable.Range(0, 617).Select(i => new MailIndexRecord {
            StoreId = "pages", EntryId = i.ToString(CultureInfo.InvariantCulture), FolderPath = "Inbox",
            ReceivedUtc = 1700000000 + (i % 11),
            Subject = i < 235 || i % 7 == 0 ? "M402/X90" : "M402-X90",
            BodyQuoted = i % 3 == 0 ? "M402-X90" : "", ClassificationState = "ALLOWED"
        }).ToArray();
        for (int i = 0; i < records.Length; i += 50) repo.UpsertBatch(records.Skip(i).Take(50).ToArray());
        var request = new MailSearchRequest { StoreId = "pages", Query = "\"M402-X90\"", IncludeQuoted = true, PageSize = 13 };
        var expected = new List<long>();
        // Independent unpaged reference. Discard candidate punctuation mismatches against the actual stored text.
        using (var cmd = reader.CreateCommand())
        {
            cmd.CommandText = @"WITH hits AS MATERIALIZED (
 SELECT rowid AS id,bm25(mail_fts,2,1,2,1) AS score FROM mail_fts WHERE mail_fts MATCH $match
 UNION ALL SELECT rowid,bm25(mail_quoted_fts,2,1,2,1) FROM mail_quoted_fts WHERE mail_quoted_fts MATCH $match)
 SELECT doc_id FROM emails JOIN hits ON id=doc_id WHERE store_id='pages' AND (subject='M402-X90' OR body_quoted='M402-X90')
 GROUP BY doc_id ORDER BY min(score),doc_id";
            cmd.Parameters.AddWithValue("$match", MailSearchQuery.Parse(request.Query).MatchExpression);
            using var rows = cmd.ExecuteReader();
            while (rows.Read()) expected.Add(rows.GetInt64(0));
        }
        var readRepo = new MailIndexRepository(reader);
        foreach(var mode in new[]{MailSortOrder.Newest,MailSortOrder.Oldest})
        {
            request.SortOrder=mode;
            var valid=records.Select((r,i)=>new {r,i}).Where(x=>x.r.Subject=="M402-X90" || x.r.BodyQuoted=="M402-X90");
            var ordered=(mode==MailSortOrder.Newest?valid.OrderByDescending(x=>x.r.ReceivedUtc):valid.OrderBy(x=>x.r.ReceivedUtc))
                .ThenBy(x=>x.i).Select(x=>x.r.EntryId).ToArray();
            using (var session=readRepo.OpenSearch(request))
            {
            var ids=session.ReadWindow(200,default).Select(m=>m.EntryId).ToList();
            Require(session.HasMore,"confirmed lookahead");
            while(session.HasMore)ids.AddRange(session.ReadWindow(13,default).Select(m=>m.EntryId));
            Require(ids.SequenceEqual(ordered),"chronological confirmed pagination");
            }
            using var exact=readRepo.OpenSearch(request);
            Require(exact.ReadWindow(ordered.Length,default).Count==ordered.Length && !exact.HasMore,"exact page EOF");
        }
        request.SortOrder=null;
        using (var pages = readRepo.OpenSearch(request))
        {
            var got = pages.ReadPage().Select(x => x.DocId).ToList();
            repo.DeleteByLocation("pages", "615");
            IReadOnlyList<MailSearchResult> page;
            while ((page = pages.ReadPage()).Count > 0) got.AddRange(page.Select(x => x.DocId));
            Require(expected.Count > 200 && got.SequenceEqual(expected), "snapshot and stable cursor");
        }
        Throws<OperationCanceledException>(() => readRepo.Search(request, new CancellationToken(true)));
    }

    private static void Throws<T>(Action action) where T : Exception
    {
        try { action(); }
        catch (T) { return; }
        throw new InvalidOperationException("Expected " + typeof(T).Name);
    }

    private static void Require(bool ok, string description)
    {
        if (!ok) throw new InvalidOperationException("Step 1A check failed: " + description);
    }
}
