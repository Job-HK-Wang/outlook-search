using System;
using System.Linq;
using Microsoft.Data.Sqlite;
using OLS.Storage;

internal static class NoOpIngestChecks
{
    internal static void Run(SqliteConnection connection)
    {
        const string store = "no-op-fixture";
        var repo = new MailIndexRepository(connection);
        long Changes()
        {
            using var command = connection.CreateCommand();
            command.CommandText = "SELECT total_changes()";
            return (long)command.ExecuteScalar()!;
        }

        var message = new MailIndexRecord
        {
            StoreId = store,
            EntryId = "source",
            FolderPath = @"Inbox\Test",
            SearchKey = new byte[] { 193, 65, 33 },
            InternetMessageId = "<noop@example.test>",
            ClassificationState = "ALLOWED",
            Subject = "noop-search-test",
            BodyQuoted = "original quote",
            ReceivedUtc = 125,
            SentUtc = 123,
            People = new[]
            {
                new MailPerson { Role = "FROM", DisplayName = "Synthetic", SmtpAddress = "Test@example.test" },
                new MailPerson { Role = "FROM", DisplayName = "Synthetic", SmtpAddress = "test@example.test" },
                new MailPerson { Role = "TO", DisplayName = "Target", SmtpAddress = "other@example.test" }
            },
            Attachments = new[]
            {
                new MailAttachment { Filename = "card.pdf" },
                new MailAttachment { Filename = "card.pdf" },
                new MailAttachment { Filename = "logo.png", IsInline = true }
            }
        };

        IngestResult Ingest() => repo.IngestBatch(new[] { message }, default);
        Check(Ingest().ChangedCount == 1, "reports a new message");
        long before = Changes();
        message.FolderPath = "Inbox/Test/";
        message.SearchKey = message.SearchKey!.ToArray();
        message.Attachments = message.Attachments.Reverse().ToArray();
        Check(Ingest().ChangedCount == 0 && Changes() == before, "matching canonical replay writes nothing");

        message.People[2].DisplayName = "Renamed";
        Check(Ingest().ChangedCount == 1, "detects recipient-only changes");
        message.Attachments[0].IsInline = false;
        Check(Ingest().ChangedCount == 1, "detects a change in attachment visibility");
        message.Attachments = message.Attachments.Take(2).ToArray();
        Check(Ingest().ChangedCount == 1, "detects a change in attachment multiplicity");
        message.BodyQuoted = "corrected quote";
        Check(Ingest().ChangedCount == 1, "detects history-only content updates");
        message.SentUtc++;
        Check(Ingest().ChangedCount == 1, "detects an updated sent date");

        message.ForceReindex = true;
        Check(Ingest().ChangedCount == 1, "forced refresh rebuilds equal derived indexes");
        message.ForceReindex = false;
        message.PreviousStoreId = store;
        message.PreviousEntryId = message.EntryId;
        message.EntryId = "destination";
        var request = new MailSearchRequest { StoreId = store };
        long originalId = repo.Search(request).Single().DocId;
        Check(Ingest().ChangedCount == 1 && repo.Search(request).Single().DocId == originalId &&
            repo.Search(request).Single().EntryId == message.EntryId, "counts a move even when fields otherwise match");
        before = Changes();
        Check(Ingest().ChangedCount == 0 && Changes() == before, "replay of a committed move writes nothing");
        message.PreviousStoreId = null;
        message.PreviousEntryId = null;

        message.ClassificationState = "RESTRICTED";
        message.Subject = message.BodyTop = message.BodyQuoted = "";
        message.People = Array.Empty<MailPerson>();
        message.Attachments = Array.Empty<MailAttachment>();
        var denied = Ingest();
        Check(denied.ChangedCount == 1 && denied.DemotedEntries.Length == 1 && repo.Search(request).Count == 0,
            "classification changes still revoke a visible message");
        before = Changes();
        denied = Ingest();
        Check(denied.ChangedCount == 0 && denied.DemotedEntries.Length == 0 && Changes() == before,
            "repeating an identical restriction has no durable change or new revocation");

        repo.SaveSyncState(store, "folder", 125, 124, 2, reverseReconciled: true);
        before = Changes();
        repo.SaveSyncState(store, "folder", 124, 123, 1, reverseReconciled: true);
        repo.SaveSyncState(store, "folder", 125);
        repo.SaveSyncState(store, "folder", 125, 124, 2, reverseReconciled: true);
        Check(Changes() == before, "identical and older sync checkpoints write nothing");
        repo.SaveSyncState(store, "folder", 125, 126);
        Check(repo.GetSyncState(store, "folder") == (125, 126), "new reconciliation can advance independently");
    }

    private static void Check(bool passed, string scenario)
    {
        if (!passed) throw new InvalidOperationException("No-op ingestion: " + scenario);
    }
}
