using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using Microsoft.Data.Sqlite;
using OLS.Storage;
using OLS.Core;

internal static class Step1bChecks
{
    private static void Check(bool value,string name)
    {
        if (!value) throw new InvalidOperationException("Step 1B: " + name);
    }

    internal static void Run(SqliteConnection db)
    {
        var clock = new DateTimeOffset(2026,11,25,0,0,0,TimeSpan.Zero);
        var feb = new DateTime(2024,2,29);
        bool Bounds(DateTime? first,DateTime? last,long? start,long? end) =>
            DateRangeFilter.TryGetBounds(ReceivedRange.Custom,clock,TimeZoneInfo.Utc,first,last,out var a,out var b) && a==start && b==end;
        Check(Bounds(null,feb,null,1709251200) && Bounds(feb,null,1709164800,null) && Bounds(feb,feb,1709164800,1709251200),"inclusive leap day");
        Check(Bounds(null,DateTime.MaxValue,null,null) && !Bounds(feb.AddDays(1),feb,null,null),"date boundaries");
        Check(DateRangeFilter.TryGetBounds(ReceivedRange.LastMonth,new DateTimeOffset(2026,1,7,0,0,0,TimeSpan.Zero),TimeZoneInfo.Utc,null,null,out var dec,out var jan) &&
            jan-dec==31*86400,"previous calendar year");
        const string query = "上個月副本給 Amy、有 PDF";
        var parsed = NaturalQueryParser.Parse(query,clock,TimeZoneInfo.Utc);
        Check(parsed.Original == query && parsed.Text == "" && parsed.Conditions.Count == 3,"conditions");
        Check(parsed.Conditions[0].FromUtc == new DateTimeOffset(2026,10,1,0,0,0,TimeSpan.Zero).ToUnixTimeSeconds(),"date");
        Check(parsed.Conditions[1].Kind == "cc" && parsed.Conditions[2].Value == ".pdf","role and attachment");
        Check(NaturalQueryParser.Parse("\"last month\" M402-X90",clock,TimeZoneInfo.Utc).Conditions.Count == 0,"literal");
        var roles = NaturalQueryParser.Parse("from:A to:B cc:C bcc:D .xlsx",clock,TimeZoneInfo.Utc);
        Check(roles.Conditions.Select(x=>x.Kind).SequenceEqual(new[]{"from","to","cc","bcc","attachment"}),"four roles");
        Check(parsed.Conditions.All(x=>query.Substring(x.Start,x.Length).Length == x.Length),"chip offsets");
        var watch = new Stopwatch();
        var times = new double[200];
        for (int i=0;i<times.Length;i++)
        {
            watch.Restart();
            NaturalQueryParser.Parse(query,clock,TimeZoneInfo.Utc);
            times[i] = watch.Elapsed.TotalMilliseconds;
        }
        Array.Sort(times);
        Check(times[189]<5,"parser P95");
        var body = EmailBodyStripper.Strip(null,"<div class='WordSection1'>new<blockquote>old</blockquote>inline</div>");
        Check(body.BodyTop.Contains("inline") && !body.BodyTop.Contains("old") && body.BodyQuoted == "old","HTML quotes");
        body = EmailBodyStripper.Strip("收到\n寄件者：Amy\n傳送時間：昨天\n舊信");
        Check(body.BodyTop == "收到" && body.BodyQuoted.Contains("舊信"),"plain quotes");
        var repo = new MailIndexRepository(db);
        MailIndexRecord Mail(string id) => new MailIndexRecord {
            EntryId=id, StoreId="1b", FolderPath="Inbox", Subject="npscheck", ReceivedUtc=123,
            InternetMessageId="same", ClassificationState="ALLOWED",
            People=new[]{new MailPerson {Role="FROM", DisplayName="Amy "+id,SmtpAddress=id+"@example.test"}},
            Attachments=new[]{new MailAttachment{Filename="card.pdf"},new MailAttachment{Filename="logo.png",IsInline=true}}};
        try { repo.UpsertBatch(new[]{Mail("cancelled")},new System.Threading.CancellationToken(true)); throw new InvalidOperationException("Expected cancellation"); }
        catch(OperationCanceledException) { Check(repo.Search(new MailSearchRequest{StoreId="1b"}).Count==0,"cancelled batch rollback"); }
        repo.UpsertBatch(new[]{Mail("first"),Mail("second")});
        Check(repo.Search(new MailSearchRequest{From="Amy"}).Count == 2,"literal name fragment");
        Check(repo.Search(new MailSearchRequest{Query="npscheck",From="cond",FromAddresses=new[]{"first@example.test"}}).Count==2,"mixed name and address OR");
        Check(repo.Search(new MailSearchRequest{StoreId="1b",From="FIRST@example.test、second@example.test",HasRealAttachment=true,DateFromUtc=123,DateToUtc=124}).Count==2,"filter only");
        Check(repo.Search(new MailSearchRequest{StoreId="1b",To="Amy"}).Count==0,"strict recipient role");
        Check(repo.Search(new MailSearchRequest{StoreId="1b",SubjectContains="PSCHe"}).Count==2 &&
            repo.Search(new MailSearchRequest{StoreId="1b",SubjectContains="card.pdf"}).Count==0,"subject-only filter");
        var people = repo.ResolvePeople("Amy");
        Check(people.Count == 2,"disambiguation");
        var page = repo.Search(new MailSearchRequest{Query="npscheck",FromAddresses=new[]{people[0].SmtpAddress}});
        Check(page.Count == 1 && page[0].SenderSmtp == people[0].SmtpAddress && page[0].ReceivedUtc == 123
            && page[0].FolderPath == "Inbox" && page[0].AttachmentNames.SequenceEqual(new[]{"card.pdf"}),"card");
        repo.SaveSyncState("1b","folder",123);
        repo.SaveSyncState("1b","folder",100);
        Check(repo.GetSyncState("1b","folder")?.WatermarkUtc == 123,"watermark");
        Check(repo.GetFolderMaintenanceState("1b", "folder") == (1, false), "legacy folder defaults to old extraction");
        repo.SaveSyncState("1b", "folder", 123, bodyStripperVersion: EmailBodyStripper.Version);
        Check(repo.GetFolderMaintenanceState("1b", "folder") == (EmailBodyStripper.Version, false),
            "completed extraction advances independently of reconciliation");
        Check(repo.GetFolderMaintenanceState("1b", "another-folder") == (1, false) &&
            repo.GetFolderMaintenanceState("another-store", "folder") == (1, false), "extraction progress is per folder and per store");
        repo.SaveSyncState("1b", "folder", 123, 130, bodyStripperVersion: 1, reverseReconciled: true);
        Check(repo.GetFolderMaintenanceState("1b", "folder") == (EmailBodyStripper.Version, true) &&
            repo.GetSyncState("1b", "folder")?.LastFullReconcileUtc == 130, "older extraction checkpoint cannot undo progress");
        Check(repo.FindMoveCandidatesByIdentity(null,"same").Count == 2,"ambiguous move");
        Check(repo.FindMoveCandidatesByIdentity(null, null).Count == 0 &&
            repo.FindMoveCandidatesByIdentity(Array.Empty<byte>(), "").Count == 0, "empty identity skip");
        using (var plan = db.CreateCommand())
        {
            plan.CommandText = @"EXPLAIN QUERY PLAN SELECT doc_id,store_id,entry_id FROM emails WHERE is_deleted=0 AND search_key=$k
 UNION SELECT doc_id,store_id,entry_id FROM emails WHERE is_deleted=0 AND internet_msg_id=$m ORDER BY doc_id";
            var steps = new List<string>();
            using (var r = plan.ExecuteReader()) while (r.Read()) steps.Add(r.GetString(3));
            string joined = string.Join(" | ", steps);
            Check(joined.Contains("emails_search_key") && joined.Contains("emails_message_id") && !joined.Contains("SCAN emails"),
                "move identity lookup uses indexes instead of full table scan: " + joined);
        }
        var uniqueMove = Mail("move-src");
        uniqueMove.SearchKey = new byte[] { 1, 2, 3 };
        uniqueMove.InternetMessageId = "<unique-move@example.test>";
        repo.UpsertBatch(new[] { uniqueMove });
        Check(repo.FindMoveCandidatesByIdentity(uniqueMove.SearchKey, uniqueMove.InternetMessageId).Count == 1, "deduplicated union move");
        var moved = Mail("move-dst");
        moved.PreviousStoreId = "1b";
        moved.PreviousEntryId = "move-src";
        moved.SearchKey = uniqueMove.SearchKey;
        moved.InternetMessageId = uniqueMove.InternetMessageId;
        moved.FolderPath = "Archive";
        repo.UpsertBatch(new[] { moved });
        Check(repo.FindMoveCandidatesByIdentity(uniqueMove.SearchKey, null).SequenceEqual(new[] { ("1b", "move-dst") }), "unique MoveForUpsert");
        Check(repo.ReconcileFolderDeletions("1b","Inbox",Array.Empty<string>(),false) == 0,"partial scan");
        Check(repo.ReconcileFolderDeletions("1b","Inbox",Array.Empty<string>(),true) == 2,"complete scan");
        Check(repo.ReconcileFolderDeletions("1b","Archive",Array.Empty<string>(),true) == 1,"cleanup moved");
        CheckMissingMailSearch(repo);
        NoOpIngestChecks.Run(db);
    }

    private static void CheckMissingMailSearch(MailIndexRepository repo)
    {
        const string store = "missing-mail-fixture";
        MailIndexRecord Mail(string id, string subject, long date = 1) => new MailIndexRecord
        {
            StoreId = store, EntryId = id, FolderPath = "Inbox", Subject = subject,
            ReceivedUtc = date, ClassificationState = "ALLOWED"
        };

        var table = Mail("table", "Review");
        (table.BodyTop, table.BodyQuoted) = EmailBodyStripper.Strip(null,
            "<h2>Supplier</h2><table><tr><th>Vendor</th><td>EMINENT</td><td>Confirmed</td></tr></table>");
        Check(table.BodyTop.Contains("Vendor EMINENT Confirmed") && table.BodyTop.StartsWith("Supplier" + Environment.NewLine, StringComparison.Ordinal),
            "visible HTML cell and heading boundaries");
        var inline = Mail("inline", "Review");
        (inline.BodyTop, inline.BodyQuoted) = EmailBodyStripper.Strip(null, "<p>Emi<span>nent</span><br><br>Report</p>");
        Check(inline.BodyTop == "Eminent" + Environment.NewLine + Environment.NewLine + "Report",
            "inline HTML preserves words and explicit line breaks");
        var quote = Mail("quote", "Review");
        (quote.BodyTop, quote.BodyQuoted) = EmailBodyStripper.Strip(null,
            "<p>Reply</p><blockquote><table><tr><td>Supplier</td><td>EMINENT</td></tr></table></blockquote>");

        var expected = Enumerable.Range(1, 6).Select(i => "match-" + i).ToArray();
        var restricted = Mail("restricted", "福委會限購");
        restricted.ClassificationState = "RESTRICTED";
        repo.UpsertBatch(expected.Select(id => Mail(id, "福委會限購")).Concat(new[]
        {
            table, inline, quote, restricted, Mail("simplified", "福委会限购 ＱＡ３２"), Mail("punctuation", "【福委會】限購"),
            Mail("space", "福委會 限購")
        }).ToArray());

        for (int first = 0; first < 250; first += 50)
            repo.UpsertBatch(Enumerable.Range(first, 50).Select(i => Mail("noise-" + i, "Monthly report", i + 2)).ToArray());

        var query = new MailSearchRequest { StoreId = store, Query = "eminent", SortOrder = MailSortOrder.Newest };
        Check(repo.Search(query).Select(m => m.EntryId).SequenceEqual(new[] { "table", "inline" }), "HTML fixtures enter FTS and confirm in current body");
        query.IncludeQuoted = true;
        var withQuotes = repo.Search(query);
        Check(withQuotes.Select(m => m.EntryId).SequenceEqual(new[] { "table", "inline", "quote" }) && withQuotes[2].FromQuotedText,
            "historical HTML fixture requires IncludeQuoted");

        query.IncludeQuoted = false;
        query.Query = "福委會限購";
        query.PageSize = 2;
        using (var session = repo.OpenSearch(query))
        {
            var ids = new List<string>();
            do { ids.AddRange(session.ReadWindow(query.PageSize, default).Select(m => m.EntryId)); }
            while (session.HasMore);
            Check(ids.SequenceEqual(expected.Concat(new[] { "simplified" })), "contiguous title results survive sparse first page and complete pagination");
        }

        query.PageSize = 20;
        query.Query = "福委會 限購";
        Check(repo.Search(query).Select(m => m.EntryId).SequenceEqual(expected.Concat(new[] { "simplified", "punctuation", "space" })),
            "split terms also find title punctuation and spaces");
        query.Query = null;
        query.SubjectContains = "委會限購 qa32";
        Check(repo.Search(query).Select(m => m.EntryId).SequenceEqual(new[] { "simplified" }),
            "subject filter folds a substring, simplified Chinese, fullwidth forms, and case");
    }
}
