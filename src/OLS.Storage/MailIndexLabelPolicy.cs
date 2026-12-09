using System;
using System.Globalization;
using Microsoft.Data.Sqlite;
using OLS.Core;

namespace OLS.Storage
{
    public sealed class LabelPolicyState
    {
        public long Epoch { get; set; }
        public bool Configured { get; set; }
        public string Fingerprint { get; set; } = "";
        public bool CanIndex => Fingerprint.Length != 0;

        internal string EffectiveFingerprint(MailLabelPolicySnapshot snapshot) =>
            snapshot.IsValid && (snapshot.IsPresent || !Configured) ? snapshot.Fingerprint : "";

        internal bool Matches(MailLabelPolicySnapshot snapshot) =>
            Epoch > 0 && (Configured || !snapshot.IsPresent) && Fingerprint == EffectiveFingerprint(snapshot);
    }

    public sealed partial class MailIndexRepository
    {
        private const string PolicyEpochKey = "label_policy_epoch";
        private const string PolicyFingerprintKey = "label_policy_fingerprint";
        private const string PolicyConfiguredKey = "label_policy_configured";
        private const string ActivePolicyEpoch = "(SELECT CAST(value AS INTEGER) FROM index_meta WHERE key='label_policy_epoch')";

        // An ungoverned standalone database has neither an epoch nor stamped rows.
        // Every live Worker establishes the gate before accepting connections.
        internal static string PolicyVisibility(string prefix) =>
            prefix + "policy_epoch IS " + ActivePolicyEpoch +
            " AND coalesce((SELECT value FROM index_meta WHERE key='label_policy_fingerprint'),'standalone')<>''";

        private static LabelPolicyState ReadLabelPolicy(SqliteTransaction tx)
        {
            using var cmd = Command(tx, @"SELECT
 coalesce((SELECT CAST(value AS INTEGER) FROM index_meta WHERE key=$epoch),0),
 coalesce((SELECT value FROM index_meta WHERE key=$fingerprint),''),
 coalesce((SELECT value='1' FROM index_meta WHERE key=$configured),0)",
                ("$epoch", PolicyEpochKey), ("$fingerprint", PolicyFingerprintKey), ("$configured", PolicyConfiguredKey));
            using var rows = cmd.ExecuteReader();
            rows.Read();
            return new LabelPolicyState { Epoch = rows.GetInt64(0), Fingerprint = rows.GetString(1),
                Configured = rows.GetBoolean(2) };
        }

        public LabelPolicyState ReadLabelPolicy()
        {
            using var tx = _connection.BeginTransaction(deferred: true);
            return ReadLabelPolicy(tx);
        }

        public LabelPolicyState UpdateLabelPolicy(MailLabelPolicySnapshot snapshot)
        {
            using var tx = _connection.BeginTransaction();
            var state = ReadLabelPolicy(tx);
            if (!state.Matches(snapshot))
            {
                state.Configured |= snapshot.IsPresent;
                state.Fingerprint = state.EffectiveFingerprint(snapshot);
                state.Epoch = checked(state.Epoch + 1);
                SetMeta(tx, PolicyEpochKey, state.Epoch.ToString(CultureInfo.InvariantCulture));
                SetMeta(tx, PolicyFingerprintKey, state.Fingerprint);
                SetMeta(tx, PolicyConfiguredKey, state.Configured ? "1" : "0");
            }
            tx.Commit();
            return state;
        }

    }
}
