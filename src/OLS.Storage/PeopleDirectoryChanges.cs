using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using Microsoft.Data.Sqlite;

namespace OLS.Storage
{
    public sealed partial class MailIndexRepository
    {
        private sealed class DirectoryChange
        {
            internal bool Recompute;
            internal HashSet<long>? NewDocuments;
            internal long LastSeen = long.MinValue;

            internal void Append(long docId, long lastSeen)
            {
                (NewDocuments ??= new HashSet<long>()).Add(docId);
                LastSeen = Math.Max(LastSeen, lastSeen);
            }
        }

        private static DirectoryChange GetDirectoryChange(Dictionary<string, DirectoryChange> changes, string address)
        {
            if (!changes.TryGetValue(address, out var change))
            {
                change = new DirectoryChange();
                changes.Add(address, change);
            }
            return change;
        }

        private static List<(string Address, string Name, string? DirectoryAddress)> ReadDirectoryPeople(
            SqliteTransaction tx, long docId)
        {
            var people = new List<(string, string, string?)>();
            using var command = Command(tx, @"SELECT p.smtp_address,p.display_name,d.smtp_address
 FROM email_people p LEFT JOIN people_directory d ON d.smtp_address=p.smtp_address
 WHERE p.doc_id=$id AND p.smtp_address<>''", ("$id", docId));
            using var reader = command.ExecuteReader();
            while (reader.Read())
                people.Add((reader.GetString(0), reader.GetString(1), reader.IsDBNull(2) ? null : reader.GetString(2)));
            return people;
        }

        private static bool SameDirectoryPeople(
            List<(string Address, string Name, string? DirectoryAddress)> previous, MailPerson[] people)
        {
            var old = new HashSet<(string Address, string Name)>();
            foreach (var person in previous)
            {
                // Preserve the directory's outward address spelling. A missing row and any
                // non-ASCII collation ambiguity are handled by the full aggregate.
                if (!CanAppendAddress(person.Address) || person.Address != person.DirectoryAddress) return false;
                old.Add((person.Address, person.Name));
            }
            return old.SetEquals(people.Where(p => p.SmtpAddress.Length != 0)
                .Select(p => (p.SmtpAddress, p.DisplayName)));
        }

        private static bool CanAppendAddress(string address) => address.All(character => character >= 33 && character <= 126);

        private static void ApplyDirectoryChanges(SqliteTransaction tx, Dictionary<string, DirectoryChange> changes,
            CancellationToken cancellation)
        {
            foreach (var touched in changes)
            {
                cancellation.ThrowIfCancellationRequested();
                var change = touched.Value;
                if (change.Recompute ||
                    change.NewDocuments != null && !TryAppendDirectoryPeople(tx, touched.Key, change))
                    RefreshPeople(tx, new[] { touched.Key }, cancellation);
            }
        }

        private static bool TryAppendDirectoryPeople(SqliteTransaction tx, string address, DirectoryChange change)
        {
            var documents = change.NewDocuments!;
            string ids = "[" + string.Join(",", documents.Select(id => id.ToString(CultureInfo.InvariantCulture))) + "]";
            // The stored aggregate already accounts for older eligible documents. Only new
            // document IDs contribute to these additions. Deletions and changed contributions
            // are sent through the full aggregate, which also heals missing/invalid rows.
            using var command = Command(tx, @"UPDATE people_directory SET smtp_address=$a,
 display_names_json=(SELECT json_group_array(name) FROM (
 SELECT value COLLATE BINARY AS name FROM json_each(people_directory.display_names_json)
 UNION
 SELECT p.display_name FROM json_each($ids) AS added CROSS JOIN email_people p
 ON p.doc_id=added.value AND p.smtp_address=$a)),
 last_seen_utc=max(last_seen_utc,$latest),interaction_count=interaction_count+$count
 WHERE smtp_address=$a AND interaction_count>0 AND interaction_count<=$limit
 AND CASE WHEN json_valid(display_names_json) THEN
 json_type(display_names_json)='array' AND json_array_length(display_names_json)>0 AND
 NOT EXISTS(SELECT 1 FROM json_each(display_names_json) WHERE type<>'text')
 ELSE 0 END", ("$a", address), ("$ids", ids), ("$latest", change.LastSeen),
                ("$count", documents.Count), ("$limit", long.MaxValue - documents.Count));
            return command.ExecuteNonQuery() != 0;
        }
    }
}
