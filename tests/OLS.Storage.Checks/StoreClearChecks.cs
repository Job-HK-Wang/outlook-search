using System;
using System.Threading;
using Microsoft.Data.Sqlite;
using OLS.Core;
using OLS.Storage;

internal static class StoreClearChecks
{
    internal static void Run(SqliteConnection db)
    {
        CheckOnlyStore();
        const string target = "clear-target", retained = "clear-retained";
        const string sharedAddress = "shared-clear@example.invalid";
        var repo = new MailIndexRepository(db);
        MailIndexRecord Record(string store, string id, string subject, string name, string address) => new MailIndexRecord
        {
            StoreId = store, EntryId = id, FolderPath = "Inbox", ClassificationState = "ALLOWED",
            Subject = subject, BodyTop = "fixture text", BodyQuoted = "quote payload", ReceivedUtc = 1,
            People = new[] { new MailPerson { Role = "TO", DisplayName = name, SmtpAddress = address } },
            Attachments = new[] { new MailAttachment { Filename = "clear-report.pdf" } }
        };
        var source = Record(target, "1", "Shared clear fixture", "Remove this name", sharedAddress);
        var other = Record(retained, "1", source.Subject, "Retain this name", sharedAddress);
        var orphan = Record(target, "2", "Orphan clear fixture", "Orphan Contact", "orphan-clear@example.invalid");
        repo.UpsertBatch(new[] { source, other, orphan });
        repo.SaveSyncState(target, "folder", 1, 1);
        repo.SaveSyncState(retained, "folder", 1, 1);
        foreach (var record in new[] { source, orphan })
            repo.UpsertContentVectors(ContentHash.Compute(record.Subject, record.BodyTop), "clear-fixture", new[]
            {
                new ContentVectorChunk { CharStart = 0, CharLength = 1, Packed = new byte[388] }
            });

        var operation = Guid.NewGuid();
        using (var cancellation = new CancellationTokenSource())
        {
            cancellation.Cancel();
            try
            {
                repo.ClearStore(target, operation, cancellation.Token);
                throw new InvalidOperationException("Cancelled store clear returned success.");
            }
            catch (OperationCanceledException) { }
        }
        Require(!repo.HasClearStoreReceipt(target, operation), "Cancelled clear published a receipt.");
        using var command = db.CreateCommand();
        command.CommandText = @"CREATE TEMP TRIGGER abort_store_clear BEFORE DELETE ON emails
 WHEN old.store_id='clear-target' BEGIN SELECT RAISE(ABORT,'test store clear interrupted'); END;";
        command.ExecuteNonQuery();
        try
        {
            repo.ClearStore(target, operation);
            throw new InvalidOperationException("Interrupted store clear returned success.");
        }
        catch (SqliteException) { }
        finally
        {
            command.CommandText = "DROP TRIGGER abort_store_clear";
            command.ExecuteNonQuery();
        }
        Require(!repo.HasClearStoreReceipt(target, operation) &&
            repo.CountMatches(new MailSearchRequest { StoreId = target, Query = "quote payload", IncludeQuoted = true }) == 2 &&
            repo.CountMatches(new MailSearchRequest { StoreId = target, AttachmentName = "clear-report" }) == 2,
            "Interrupted clear changed the source or receipt.");

        repo.ClearStore(target, operation);
        Require(repo.HasClearStoreReceipt(target, operation) && !repo.HasClearStoreReceipt(retained, operation), "Clear receipt was not scoped.");
        Require(!repo.GetSyncState(target, "folder").HasValue && repo.GetSyncState(retained, "folder").HasValue, "Clear changed the wrong sync state.");
        Require(repo.CountMatches(new MailSearchRequest { StoreId = target }) == 0 &&
            repo.CountMatches(new MailSearchRequest { StoreId = retained, Query = "quote payload", IncludeQuoted = true,
                AttachmentName = "clear-report" }) == 1, "Clear retained stale hits or removed the other store.");
        var contact = repo.ResolvePeople(sharedAddress);
        Require(contact.Count == 1 && contact[0].DisplayName == "Retain this name" &&
            repo.ResolvePeople("Orphan Contact").Count == 0, "Cleared contact metadata remained searchable.");
        command.CommandText = "SELECT count(*) FROM content_vectors WHERE model_version='clear-fixture'";
        Require(Convert.ToInt64(command.ExecuteScalar()) == 1, "Clear mishandled the shared and orphaned vectors.");

        repo.UpsertBatch(new[] { source });
        repo.ClearStore(target, operation);
        Require(repo.CountMatches(new MailSearchRequest { StoreId = target }) == 1, "Replay cleared newly ingested mail.");
        try
        {
            repo.ClearStore(retained, operation);
            throw new InvalidOperationException("Operation was reused for a different store.");
        }
        catch (ArgumentException) { }
        repo.ClearStore(target);
        repo.ClearStore(retained);
    }

    private static void CheckOnlyStore()
    {
        using var db = new SqliteConnection("Data Source=:memory:;Pooling=False");
        db.Open();
        MailIndexSchema.Initialize(db);
        var repo = new MailIndexRepository(db);
        var record = new MailIndexRecord { StoreId = "only", EntryId = "message", Subject = "soleclearfixture",
            BodyQuoted = "solequote", ClassificationState = "ALLOWED",
            Attachments = new[] { new MailAttachment { Filename = "soleclear.pdf" } } };
        repo.UpsertBatch(new[] { record });
        repo.SaveSyncState("other", "folder", 1, 1);
        var criteria = new MailSearchRequest { StoreId = "only", Query = "solequote", IncludeQuoted = true,
            AttachmentName = "soleclear.pdf" };
        long oldId = repo.Search(criteria)[0].DocId;
        using var command = db.CreateCommand();
        command.CommandText = "CREATE TEMP TRIGGER abort_only_store BEFORE DELETE ON emails " +
            "BEGIN SELECT RAISE(ABORT,'test only store clear interrupted'); END;";
        command.ExecuteNonQuery();
        var operation = Guid.NewGuid();
        try
        {
            repo.ClearStore("only", operation);
            throw new InvalidOperationException("Interrupted single-store clear returned success.");
        }
        catch (SqliteException) { }
        command.CommandText = "DROP TRIGGER abort_only_store";
        command.ExecuteNonQuery();
        Require(repo.Search(criteria).Count == 1 && !repo.HasClearStoreReceipt("only", operation),
            "Interrupted single-store clear failed to roll back the FTS schema or receipt.");
        repo.ClearStore("only", operation);
        Require(repo.Search(criteria).Count == 0 && repo.GetSyncState("other", "folder").HasValue &&
            repo.HasClearStoreReceipt("only", operation), "Single-store clear left hits or cleared another store's watermarks.");
        MailIndexSchema.Verify(db);
        repo.UpsertBatch(new[] { record });
        Require(repo.Search(criteria)[0].DocId > oldId, "Recreating FTS reset mail document IDs.");
    }

    private static void Require(bool value, string message)
    {
        if (!value) throw new InvalidOperationException(message);
    }
}
