using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using Microsoft.Data.Sqlite;
using OLS.Storage;

internal static class WriterOptimizationChecks
{
    private const string Store = "writer-optimization-fixture";
    private const string Address = "writer-hot@example.test";
    private static readonly string Digest = new string('a', 64);

    internal static void RunIsolated(string nativeDirectory, string nativeHash, string fixtureDirectory)
    {
        if (Directory.Exists(fixtureDirectory)) throw new ArgumentException("Use a new fixture directory.");
        Directory.CreateDirectory(fixtureDirectory);
        var key = new byte[32];
        using (var random = RandomNumberGenerator.Create()) random.GetBytes(key);
        try
        {
            var cipher = SqlCipherDatabase.Initialize(nativeDirectory, nativeHash);
            using var db = cipher.Open(Path.Combine(fixtureDirectory, "index.db"), SqliteOpenMode.ReadWriteCreate, key);
            MailIndexSchema.Initialize(db);
            Run(db);
            Console.WriteLine("PASS exact people aggregation, atomic ingest receipts, metadata snapshot and pending locations");
            MeasureHotDirectory(db);
            Execute(db, "PRAGMA wal_checkpoint(TRUNCATE)");
        }
        finally { Array.Clear(key, 0, key.Length); }
    }

    internal static void Run(SqliteConnection db)
    {
        var repository = new MailIndexRepository(db);
        CheckDirectory(db, repository);
        CheckReceipts(db, repository);
        CheckSnapshot(repository);
        CheckPendingLocation(db, repository);
        repository.ClearStore(Store);
    }

    private static void CheckDirectory(SqliteConnection db, MailIndexRepository repository)
    {
        var first = Message("directory-one", "ALLOWED", 10, 30,
            Person("FROM", "Alpha"), Person("TO", "Alpha"), Person("CC", "alpha"));
        var second = Message("directory-two", "ALLOWED", 15, 5,
            Person("FROM", "Alpha"), Person("TO", "Beta"));
        var third = Message("directory-three", "ALLOWED", 22, 31,
            Person("FROM", "Alpha"), Person("TO", "Beta"));
        repository.UpsertBatch(new[] { first });
        AssertDirectory(db, 1, 30, "Alpha|alpha");

        Execute(db, @"CREATE TEMP TRIGGER fixture_require_append BEFORE DELETE ON main.people_directory
 WHEN OLD.smtp_address='writer-hot@example.test' BEGIN SELECT RAISE(ABORT,'expected append'); END");
        repository.UpsertBatch(new[] { second, third });
        AssertDirectory(db, 3, 31, "Alpha|Beta|alpha");

        Execute(db, @"CREATE TEMP TRIGGER fixture_require_skip BEFORE UPDATE ON main.people_directory
 WHEN OLD.smtp_address='writer-hot@example.test' BEGIN SELECT RAISE(ABORT,'expected unchanged contribution'); END");
        second.Subject = "writer revised subject";
        second.ForceReindex = true;
        second.People[0].Role = "CC";
        repository.UpsertBatch(new[] { second });
        AssertDirectory(db, 3, 31, "Alpha|Beta|alpha");
        Require(repository.Search(new MailSearchRequest { StoreId = Store, Query = "revised subject" }).Count == 1,
            "directory skip prevented requested mail and FTS rewrite");
        Execute(db, "DROP TRIGGER temp.fixture_require_append; DROP TRIGGER temp.fixture_require_skip");

        third.ClassificationState = "RESTRICTED";
        third.Subject = "";
        third.People = Array.Empty<MailPerson>();
        var eligible = Message("directory-four", "ALLOWED", 8, 9, Person("BCC", "Gamma"));
        repository.UpsertBatch(new[] { eligible, third });
        AssertDirectory(db, 3, 30, "Alpha|Beta|Gamma|alpha");
        repository.DeleteByLocation(Store, first.EntryId);
        AssertDirectory(db, 2, 15, "Alpha|Beta|Gamma");
        repository.DeleteByLocation(Store, second.EntryId);
        AssertDirectory(db, 1, 9, "Gamma");
    }

    private static void CheckReceipts(SqliteConnection db, MailIndexRepository repository)
    {
        var stale = Message("receipt-stale", "PENDING", 1, 0);
        stale.DecisionVersion = "";
        repository.CommitManualBatch(Guid.NewGuid(), new[] { stale }, true, default);
        var demoted = Message("receipt-demoted", "PENDING", 1, 0);
        var live = Message("receipt-live", "ALLOWED", 10, 0);
        live.ForceReindex = true;
        var batch = new[] { live, stale, demoted };
        var operation = Guid.NewGuid();
        repository.IngestBatch(batch, default, operation, Digest);
        var confirmed = repository.GetIngestReceipt(operation, Digest.ToUpperInvariant());
        Require(confirmed != null && confirmed.ChangedCount == 2 &&
            confirmed.DemotedEntries.Single().EntryId == demoted.EntryId &&
            confirmed.StaleEntries.Single().EntryId == stale.EntryId,
            "lost-response receipt did not retain the committed subset and stale decisions");
        var current = repository.GetMailIndexStatus(new[] { new MailLocation { StoreId = Store, EntryId = live.EntryId } }, operation);
        Require(current.Single().Indexed && !current[0].ReceiptConfirmed, "mail status impersonated the ingest receipt");

        long unchanged = Changes(db);
        var replay = repository.IngestBatch(batch, default, operation, Digest);
        Require(Changes(db) == unchanged && replay.ChangedCount == 2 && replay.StaleEntries.Length == 1,
            "known replay rewrote rows or returned a zero-change replay as the original result");
        Throws<InvalidOperationException>(() => repository.IngestBatch(batch, default, operation, new string('b', 64)));
        Throws<InvalidOperationException>(() => repository.GetIngestReceipt(operation, new string('b', 64)));
        Require(Changes(db) == unchanged, "conflicting receipt digest mutated the index");

        live.ForceReindex = false;
        var noOp = Guid.NewGuid();
        Require(repository.IngestBatch(new[] { live }, default, noOp, Digest).ChangedCount == 0 &&
            Changes(db) == unchanged && repository.GetIngestReceipt(noOp, Digest) == null, "no-op wrote a durable receipt");

        var aborted = Guid.NewGuid();
        var rolledBack = Message("receipt-rolled-back", "ALLOWED", 10, 0);
        var invalid = Message("receipt-invalid", "ALLOWED", 11, 0);
        invalid.EntryId = "";
        Throws<ArgumentException>(() => repository.IngestBatch(new[] { rolledBack, invalid }, default, aborted, Digest));
        Throws<OperationCanceledException>(() => repository.IngestBatch(new[] { rolledBack },
            new CancellationToken(true), aborted, Digest));
        Require(repository.GetIngestReceipt(aborted, Digest) == null &&
            !repository.GetMailIndexStatus(new[] { new MailLocation { StoreId = Store, EntryId = rolledBack.EntryId } }).Single().Indexed,
            "rollback published a receipt or mail row");

        var expires = Guid.NewGuid();
        live.ForceReindex = true;
        repository.IngestBatch(new[] { live }, default, expires, Digest);
        Execute(db, @"UPDATE index_meta SET value=substr(value,1,2)||'0000000000000000'||substr(value,19) WHERE key=$key;
 UPDATE index_meta SET key='ingest_receipt_age:0000000000000000:'||substr(value,length('ingest_receipt:')+1)
 WHERE key GLOB 'ingest_receipt_age:*' AND value=$key",
            "ingest_receipt:" + expires.ToString("N"));
        Require(repository.GetIngestReceipt(expires, Digest) == null, "expired receipt still acknowledged");
        Throws<InvalidOperationException>(() => repository.IngestBatch(new[] { live }, default, expires, Digest));

        Execute(db, @"WITH RECURSIVE rows(n) AS (VALUES(1) UNION ALL SELECT n+1 FROM rows WHERE n<4096)
 INSERT INTO index_meta
 SELECT 'ingest_receipt:'||printf('%032x',n),(SELECT value FROM index_meta WHERE key=$key) FROM rows
 UNION ALL
 SELECT 'ingest_receipt_age:'||(SELECT substr(value,3,16) FROM index_meta WHERE key=$key)||':'||printf('%032x',n),
 'ingest_receipt:'||printf('%032x',n) FROM rows",
            "ingest_receipt:" + operation.ToString("N"));
        var latest = Guid.NewGuid();
        repository.IngestBatch(new[] { live }, default, latest, Digest);
        using var count = db.CreateCommand();
        count.CommandText = @"SELECT (SELECT count(*) FROM index_meta WHERE key GLOB 'ingest_receipt:*')=4096
 AND (SELECT count(*) FROM index_meta WHERE key GLOB 'ingest_receipt_age:*')=4096";
        Require((long)count.ExecuteScalar()! == 1 && repository.GetIngestReceipt(latest, Digest)?.ChangedCount == 1,
            "receipt cap did not evict old values and retain the current write");
    }

    private static void CheckSnapshot(MailIndexRepository repository)
    {
        var empty = repository.GetSyncSnapshot(Store, "fixture-folder");
        Require(empty == ((long?)null, (long?)null, 1, false, (long?)null), "new folder metadata defaults");
        repository.SaveSyncState(Store, "fixture-folder", 100, 99, 3, reverseReconciled: true);
        var saved = repository.GetSyncSnapshot(Store, "fixture-folder");
        Require(saved == ((long?)100, (long?)99, 3, true, (long?)null), "folder metadata not read from one snapshot");
    }

    private static void CheckPendingLocation(SqliteConnection db, MailIndexRepository repository)
    {
        const string term = "writerlocationfixture";
        string otherStore = Store + "-other";
        var target = Message("pending", "ALLOWED", 10, 0, Person("FROM", "Location"));
        target.Subject = term;
        target.Attachments = new[] { new MailAttachment { Filename = "fixture.pdf" } };
        var copy = Message(target.EntryId, "ALLOWED", 10, 0);
        copy.StoreId = otherStore;
        copy.Subject = term;
        var restricted = Message("pending-restricted", "RESTRICTED", 10, 0);
        var unreadable = Message("pending-unreadable", "ALLOWED", 10, 0);
        unreadable.IndexStatus = "UNREADABLE";
        repository.UpsertBatch(new[] { target, copy, restricted, unreadable });

        MailSearchResult Result(string store) =>
            repository.Search(new MailSearchRequest { StoreId = store, Query = term }).Single();
        Require(!Result(Store).LocationPending && repository.MarkLocationsPending(Store, "/other", new[] { target.EntryId }, default) == 0,
            "a pending marker crossed folder scope");
        int marked = repository.MarkLocationsPending(Store, "\\fixture\\",
            new[] { target.EntryId, restricted.EntryId, unreadable.EntryId, "not-present" }, default);
        var shown = Result(Store);
        Require(marked == 1 && shown.LocationPending && !Result(otherStore).LocationPending &&
            shown.SenderDisplayName == "Location" && shown.AttachmentNames.SequenceEqual(new[] { "fixture.pdf" }),
            "pending search projection changed result scope, sender or attachments");
        Require(repository.MarkLocationsPending(Store, "/fixture", new[] { target.EntryId }, default) == 0 &&
            repository.IngestBatch(new[] { target }, default).ChangedCount == 0 && Result(Store).LocationPending,
            "repeat mark or unverified replay modified pending evidence");

        target.LocationVerified = true;
        var verification = Guid.NewGuid();
        Require(repository.IngestBatch(new[] { target }, default, verification, Digest).ChangedCount == 1 &&
            repository.GetIngestReceipt(verification, Digest)?.ChangedCount == 1 && !Result(Store).LocationPending,
            "verified location-only change did not clear and receive a transactional receipt");
        Require(repository.MarkLocationsPending(Store, "/fixture", new[] { target.EntryId }, default) == 1 &&
            repository.MoveByLocation(Store, target.EntryId, Store, "pending-moved", "/verified-destination") && !Result(Store).LocationPending,
            "verified identity change retained the old location marker");

        // An older encrypted index can be opened read-only before the optional table is installed.
        Execute(db, @"DROP TRIGGER mail_location_pending_delete;
 DROP TRIGGER mail_location_pending_change;
 DROP TABLE mail_location_pending;");
        try
        {
            MailIndexSchema.Verify(db);
            shown = Result(Store);
            Require(shown.EntryId == "pending-moved" && !shown.LocationPending, "legacy schema could not project unknown location state");
        }
        finally { MailIndexSchema.Initialize(db); }
        repository.ClearStore(otherStore);
    }

    private static void MeasureHotDirectory(SqliteConnection db)
    {
        const int history = 50000;
        const int rounds = 32;
        Execute(db, @"WITH RECURSIVE n(i) AS (VALUES(1) UNION ALL SELECT i+1 FROM n WHERE i<50000)
 INSERT INTO emails(store_id,entry_id,folder_path,subject,body_top,body_quoted,content_hash,received_utc,sent_utc,
 has_real_attachment,classification_state,index_status)
 SELECT 'writer-pressure-fixture','historical-'||i,'/fixture','','','','',i,0,0,'ALLOWED','OK' FROM n;
 INSERT INTO email_people SELECT doc_id,'FROM','Alias','writer-hot@example.test' FROM emails
 WHERE store_id='writer-pressure-fixture';
 INSERT INTO people_directory VALUES('writer-hot@example.test',json_array('Alias'),50000,50000);");
        using (var plan = db.CreateCommand())
        {
            plan.CommandText = @"EXPLAIN QUERY PLAN
 SELECT json_group_array(DISTINCT p.display_name),max(max(e.received_utc,e.sent_utc)),count(DISTINCT e.doc_id)
 FROM email_people p JOIN emails e USING(doc_id)
 WHERE p.smtp_address=$a AND e.is_deleted=0 AND e.classification_state='ALLOWED' AND e.index_status='OK'";
            plan.Parameters.AddWithValue("$a", Address);
            using var reader = plan.ExecuteReader();
            while (reader.Read()) Console.WriteLine("WRITER_PLAN|" + reader.GetString(3));
        }

        var repo = new MailIndexRepository(db);
        var append = new List<double>(rounds);
        var recompute = new List<double>(rounds);
        int indexed = history;
        for (int round = -4; round < rounds; round++)
        {
            Measure((round & 1) == 0);
            Measure((round & 1) != 0);

            void Measure(bool forceAggregate)
            {
                // Invalidate only the derived count for the control case. The normal
                // fallback recomputes and restores it before accepting the next sample.
                if (forceAggregate)
                    Execute(db, "UPDATE people_directory SET interaction_count=0 WHERE smtp_address='writer-hot@example.test'");
                indexed++;
                var row = Message("pressure-"+indexed.ToString(CultureInfo.InvariantCulture), "ALLOWED", indexed, 0,
                    Person("FROM", "Alias"), Person("TO", "Alias"));
                var clock = Stopwatch.StartNew();
                repo.UpsertBatch(new[] { row });
                double milliseconds = clock.Elapsed.TotalMilliseconds;
                AssertDirectory(db, indexed, indexed, "Alias");
                if (round >= 0) (forceAggregate ? recompute : append).Add(milliseconds);
            }
        }
        Console.WriteLine(string.Format(CultureInfo.InvariantCulture,
            "WRITER_PRESSURE|History={0}|Samples={1}|AppendP95Ms={2:F3}|RecomputeP95Ms={3:F3}",
            history, rounds, P95(append), P95(recompute)));
    }

    private static double P95(List<double> samples)
    {
        samples.Sort();
        return samples[(int)Math.Ceiling(samples.Count * 0.95) - 1];
    }

    private static MailIndexRecord Message(string id, string state, long received, long sent, params MailPerson[] people) =>
        new MailIndexRecord { StoreId = Store, EntryId = id, FolderPath = "/fixture", ClassificationState = state,
            ReceivedUtc = received, SentUtc = sent, People = people };

    private static MailPerson Person(string role, string name) =>
        new MailPerson { Role = role, DisplayName = name, SmtpAddress = Address };

    private static void AssertDirectory(SqliteConnection db, long count, long lastSeen, string names)
    {
        using var command = db.CreateCommand();
        command.CommandText = @"SELECT interaction_count,last_seen_utc,
 (SELECT group_concat(value,'|') FROM (SELECT value FROM json_each(display_names_json) ORDER BY value COLLATE BINARY))
 FROM people_directory WHERE smtp_address=$address";
        command.Parameters.AddWithValue("$address", Address);
        using var reader = command.ExecuteReader();
        Require(reader.Read() && reader.GetInt64(0) == count && reader.GetInt64(1) == lastSeen &&
            reader.GetString(2) == names, "directory count, time or binary-distinct aliases changed");
    }

    private static long Changes(SqliteConnection db)
    {
        using var command = db.CreateCommand();
        command.CommandText = "SELECT total_changes()";
        return (long)command.ExecuteScalar()!;
    }

    private static void Execute(SqliteConnection db, string sql, string? key = null)
    {
        using var command = db.CreateCommand();
        command.CommandText = sql;
        if (key != null) command.Parameters.AddWithValue("$key", key);
        command.ExecuteNonQuery();
    }

    private static void Throws<T>(Action action) where T : Exception
    {
        try { action(); }
        catch (T) { return; }
        throw new InvalidOperationException("Expected " + typeof(T).Name);
    }

    private static void Require(bool result, string description)
    {
        if (!result) throw new InvalidOperationException("Writer optimization check failed: " + description);
    }
}
