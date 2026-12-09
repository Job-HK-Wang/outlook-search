using System;
using System.Globalization;
using System.IO;
using Microsoft.Data.Sqlite;
using OLS.Core;

namespace OLS.Storage
{
    public static class MailIndexSchema
    {
        public const int CurrentSchemaVersion = 2;

        // Only the lease-holding writer may initialize. Readers call Verify on their open connection.
        public static void Initialize(SqliteConnection connection)
        {
            using var tx = connection.BeginTransaction();
            using var cmd = connection.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = "SELECT count(*) FROM sqlite_master WHERE name NOT LIKE 'sqlite_%'";
            if ((long)cmd.ExecuteScalar()! == 0)
            {
                cmd.CommandText = Tables + CreateFtsTablesSql +
                    "INSERT INTO index_meta VALUES('schema_version',$schema),('tokenizer_version',$tokenizer)";
                cmd.Parameters.AddWithValue("$schema", CurrentSchemaVersion);
                cmd.Parameters.AddWithValue("$tokenizer", MailTextTokenizer.Version);
                cmd.ExecuteNonQuery();
            }
            else
            {
                cmd.CommandText = "SELECT value FROM index_meta WHERE key='schema_version'";
                if (string.Equals(cmd.ExecuteScalar() as string, "1", StringComparison.Ordinal))
                {
                    cmd.CommandText = @"ALTER TABLE emails ADD COLUMN policy_epoch INTEGER;
ALTER TABLE sync_state ADD COLUMN policy_epoch INTEGER;
INSERT INTO index_meta VALUES('label_policy_epoch','1'),('label_policy_fingerprint','');
UPDATE index_meta SET value='2' WHERE key='schema_version';";
                    cmd.ExecuteNonQuery();
                }
            }
            Verify(connection, tx);
            cmd.Parameters.Clear();
            cmd.CommandText=@"CREATE INDEX IF NOT EXISTS emails_message_id ON emails(internet_msg_id) WHERE is_deleted=0;
CREATE INDEX IF NOT EXISTS emails_folder_date ON emails(store_id,folder_path,received_utc DESC,doc_id) WHERE is_deleted=0;
CREATE TABLE IF NOT EXISTS mail_location_pending(doc_id INTEGER PRIMARY KEY);
CREATE TRIGGER IF NOT EXISTS mail_location_pending_delete AFTER DELETE ON emails
BEGIN DELETE FROM mail_location_pending WHERE doc_id=old.doc_id; END;
CREATE TRIGGER IF NOT EXISTS mail_location_pending_change AFTER UPDATE OF store_id,entry_id,is_deleted ON emails
WHEN new.is_deleted<>0 OR old.store_id<>new.store_id OR old.entry_id<>new.entry_id
BEGIN DELETE FROM mail_location_pending WHERE doc_id=old.doc_id; END;";
            cmd.ExecuteNonQuery();
            tx.Commit();
        }

        public static void Verify(SqliteConnection connection, SqliteTransaction? transaction = null)
        {
            using var cmd = connection.CreateCommand();
            cmd.Transaction = transaction;
            cmd.CommandText = @"SELECT count(*) FROM index_meta WHERE
                (key='schema_version' AND value=$schema) OR (key='tokenizer_version' AND value=$tokenizer)";
            cmd.Parameters.AddWithValue("$schema", CurrentSchemaVersion.ToString(CultureInfo.InvariantCulture));
            cmd.Parameters.AddWithValue("$tokenizer", MailTextTokenizer.Version.ToString(CultureInfo.InvariantCulture));
            if ((long)cmd.ExecuteScalar()! != 2) throw new InvalidDataException("Unsupported mail index version.");
        }

        internal static string CreateFtsTablesSql =>
            "CREATE VIRTUAL TABLE attachments_fts USING fts5(filename_lower,tokenize='trigram');" +
            MailSearchIndexFields.CreateFtsTableSql +
            MailSearchIndexFields.CreateFtsTableSql.Replace("TABLE mail_fts ", "TABLE mail_quoted_fts ");

        private const string Tables = @"
CREATE TABLE index_meta(key TEXT PRIMARY KEY, value TEXT NOT NULL);
CREATE TABLE emails(
 doc_id INTEGER PRIMARY KEY AUTOINCREMENT, store_id TEXT NOT NULL, entry_id TEXT NOT NULL,
 search_key BLOB, internet_msg_id TEXT, folder_path TEXT NOT NULL,
 subject TEXT NOT NULL, body_top TEXT NOT NULL, body_quoted TEXT NOT NULL, content_hash TEXT NOT NULL,
 received_utc INTEGER NOT NULL, sent_utc INTEGER NOT NULL, has_real_attachment INTEGER NOT NULL,
 classification_state TEXT NOT NULL DEFAULT 'PENDING' CHECK(classification_state IN ('PENDING','RESTRICTED','ALLOWED')),
 index_status TEXT NOT NULL DEFAULT 'OK' CHECK(index_status IN ('OK','UNREADABLE')),
 is_deleted INTEGER NOT NULL DEFAULT 0, policy_epoch INTEGER, UNIQUE(store_id,entry_id));
CREATE INDEX emails_hash ON emails(content_hash) WHERE is_deleted=0;
CREATE INDEX emails_date ON emails(received_utc DESC,doc_id) WHERE is_deleted=0;
CREATE INDEX emails_folder ON emails(store_id,folder_path) WHERE is_deleted=0;
CREATE INDEX emails_search_key ON emails(search_key) WHERE is_deleted=0;
CREATE TABLE email_people(doc_id INTEGER NOT NULL,role TEXT NOT NULL CHECK(role IN ('FROM','TO','CC','BCC')),
 display_name TEXT NOT NULL,smtp_address TEXT COLLATE NOCASE NOT NULL,PRIMARY KEY(doc_id,role,smtp_address,display_name));
CREATE INDEX people_role_address ON email_people(role,smtp_address,doc_id);
CREATE INDEX people_role_name ON email_people(role,display_name COLLATE NOCASE,doc_id);
CREATE INDEX people_address ON email_people(smtp_address,doc_id);
CREATE TABLE people_directory(smtp_address TEXT COLLATE NOCASE PRIMARY KEY,display_names_json TEXT NOT NULL,
 last_seen_utc INTEGER NOT NULL,interaction_count INTEGER NOT NULL);
CREATE TABLE attachments(attach_id INTEGER PRIMARY KEY,doc_id INTEGER NOT NULL,filename TEXT NOT NULL,
 filename_lower TEXT NOT NULL,ext_lower TEXT NOT NULL,is_inline INTEGER NOT NULL);
CREATE INDEX attachments_doc ON attachments(doc_id,is_inline);
CREATE INDEX attachments_ext ON attachments(ext_lower,is_inline,doc_id);
CREATE TABLE content_vectors(content_hash TEXT NOT NULL, model_version TEXT NOT NULL, chunk_idx INTEGER NOT NULL,
 char_start INTEGER NOT NULL CHECK(char_start>=0), char_length INTEGER NOT NULL CHECK(char_length>=0),
 vec_int8 BLOB NOT NULL CHECK(typeof(vec_int8)='blob' AND length(vec_int8)=388),
 PRIMARY KEY(content_hash,model_version,chunk_idx));
CREATE TABLE sync_state(store_id TEXT NOT NULL,folder_entry_id TEXT NOT NULL,watermark_utc INTEGER NOT NULL,
 last_full_reconcile_utc INTEGER,policy_epoch INTEGER,PRIMARY KEY(store_id,folder_entry_id));
";
    }
}
