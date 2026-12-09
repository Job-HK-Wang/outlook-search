using System;
using System.IO;
using System.Linq;
using System.Threading;
using Microsoft.Data.Sqlite;
using OLS.Core;
using OLS.Storage;

internal static class LabelPolicyChecks
{
    private const string Store = "label-policy-fixture";
    private const string Folder = "Inbox";
    private const string Approval = "v1:aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa";
    private const string Label = @"{""TenantId"":""12345678-1234-1234-1234-123456789011"",
""LabelId"":""12345678-1234-1234-1234-123456789012""}";

    internal static void Run(SqlCipherDatabase cipher, string directory, byte[] key)
    {
        string file = Path.Combine(directory, Guid.NewGuid().ToString("N") + "-label-policy");
        string dbPath = file + ".db", rulesPath = file + ".json";
        try
        {
            using var db = cipher.Open(dbPath, SqliteOpenMode.ReadWriteCreate, key);
            MailIndexSchema.Initialize(db);
            var repository = new MailIndexRepository(db);
            repository.CommitManualBatch(Guid.NewGuid(), new[] { Row(null, "", Approval) }, false, default);

            // Recreate the v1 column layout with an existing row, FTS and approval.
            using (var cmd = db.CreateCommand())
            {
                cmd.CommandText = @"ALTER TABLE emails DROP COLUMN policy_epoch;
ALTER TABLE sync_state DROP COLUMN policy_epoch;
UPDATE index_meta SET value='1' WHERE key='schema_version';";
                cmd.ExecuteNonQuery();
            }
            MailIndexSchema.Initialize(db);
            MailIndexSchema.Verify(db);
            Require(repository.GetManualAllows(Store).Single().Fingerprint == Approval, "migration lost the approval");
            Require(!repository.ReadLabelPolicy().CanIndex && repository.Search(Query()).Count == 0,
                "migrated v1 material appeared before reclassification");

            File.WriteAllText(rulesPath, @"{""Allowed"":[" + Label + "]}");
            var snapshot = MailLabelPolicySnapshot.Load(rulesPath);
            Require(ReferenceEquals(snapshot, MailLabelPolicySnapshot.Load(rulesPath, snapshot)),
                "unchanged policy content was parsed again");
            DateTime stamp = File.GetLastWriteTimeUtc(rulesPath);
            string originalRules = File.ReadAllText(rulesPath);
            File.WriteAllText(rulesPath, originalRules.Replace("123456789012", "123456789013"));
            File.SetLastWriteTimeUtc(rulesPath, stamp);
            Require(MailLabelPolicySnapshot.Load(rulesPath, snapshot).Fingerprint != snapshot.Fingerprint,
                "a same-size same-timestamp policy replacement reused stale permissions");
            File.WriteAllText(rulesPath, "{");
            Require(!MailLabelPolicySnapshot.Load(rulesPath, snapshot).IsValid,
                "an unreadable policy reused cached permissions");
            File.WriteAllText(rulesPath, originalRules);
            var first = repository.UpdateLabelPolicy(snapshot);
            Require(first.Configured && first.CanIndex && first.Epoch > 1, "valid policy never became active");
            File.WriteAllText(rulesPath, @"{ ""Restricted"": [], ""Allowed"": [" + Label + "," + Label + "] }");
            Require(repository.UpdateLabelPolicy(MailLabelPolicySnapshot.Load(rulesPath)).Epoch == first.Epoch,
                "equivalent policy changed its epoch");
            var decision = repository.GetManualAllows(Store).Single();
            repository.UpsertBatch(new[] { Row(first.Fingerprint, decision.Version, Approval) });
            repository.SaveSyncState(Store, Folder, 200, policyEpoch: first.Epoch);
            Require(repository.GetSyncSnapshot(Store, Folder).PolicyEpoch == first.Epoch, "checkpoint was not durable");
            Require(repository.Search(Query()).Count == 1 && repository.ResolvePeople("epoch").Count == 1 &&
                repository.GetIndexStats().Single().Count == 1, "matching policy did not reveal the classified row");

            File.WriteAllText(rulesPath, @"{""Allowed"":[], ""Restricted"":[" + Label + "]}");
            var changed = repository.UpdateLabelPolicy(MailLabelPolicySnapshot.Load(rulesPath));
            Require(changed.Epoch > first.Epoch, "tightened policy did not advance");
            Require(repository.Search(Query()).Count == 0 && repository.ResolvePeople("epoch").Count == 0 &&
                repository.ResolvePeople("epoch", new[] { Store }).Count == 0 &&
                repository.GetIndexStats().Count == 0 &&
                repository.GetCentralFilterMatches(new CentralFilterRequest { Request = Query(), Limit = 50 }).Items.Length == 0,
                "stale data appeared in one of the projections");
            RejectStale(() => repository.UpsertBatch(new[] { Row(first.Fingerprint, decision.Version, Approval) }));
            RejectStale(() => repository.SaveSyncState(Store, Folder, 250, policyEpoch: first.Epoch));
            Require(repository.GetSyncSnapshot(Store, Folder).PolicyEpoch == first.Epoch, "stale batch advanced checkpoint");

            File.WriteAllText(rulesPath, "{");
            var invalid = repository.UpdateLabelPolicy(MailLabelPolicySnapshot.Load(rulesPath));
            Require(!invalid.CanIndex && invalid.Configured, "invalid policy did not seal the index");
            File.Delete(rulesPath); // This test owns this one generated synthetic file.
            var missing = repository.UpdateLabelPolicy(MailLabelPolicySnapshot.Load(rulesPath));
            Require(!missing.CanIndex && missing.Configured && missing.Epoch == invalid.Epoch,
                "a previously configured policy silently became the default after deletion");
            File.WriteAllText(rulesPath, @"{""Allowed"":[" + Label + "]}");
            var restored = repository.UpdateLabelPolicy(MailLabelPolicySnapshot.Load(rulesPath));
            Require(restored.Epoch > missing.Epoch && repository.Search(Query()).Count == 0,
                "reverting rules resurrected an old row without reclassification");
            Require(repository.GetManualAllows(Store).Single().Fingerprint == Approval, "policy transition removed the saved approval");
        }
        finally
        {
            File.Delete(rulesPath);
            File.Delete(dbPath);
            File.Delete(dbPath + "-wal");
            File.Delete(dbPath + "-shm");
        }
    }

    private static MailSearchRequest Query() => new MailSearchRequest
        { Query = "epochfixture", StoreId = Store, StoreIds = new[] { Store }, FolderPathExact = Folder };

    private static MailIndexRecord Row(string? fingerprint, string decision, string approval) => new MailIndexRecord
    {
        StoreId = Store, EntryId = "mail", FolderPath = Folder, Subject = "epochfixture",
        ClassificationState = "ALLOWED",
        PolicyFingerprint = fingerprint, DecisionVersion = decision, ManualAllowFingerprint = approval,
        People = new[] { new MailPerson { Role = "CC", DisplayName = "Epoch Person", SmtpAddress = "epoch@example.test" } }
    };

    private static void RejectStale(Action operation)
    {
        try { operation(); }
        catch (InvalidOperationException error) when (error.Message == "label_policy_changed") { return; }
        throw new InvalidOperationException("A stale policy batch was accepted.");
    }

    private static void Require(bool condition, string detail)
    {
        if (!condition) throw new InvalidOperationException("Label policy fixture: " + detail);
    }
}
