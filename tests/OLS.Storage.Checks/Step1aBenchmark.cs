using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using Microsoft.Data.Sqlite;
using OLS.Core;
using OLS.Storage;

public sealed class QueryMeasurement
{
    public string Name { get; set; } = "";
    public int Samples { get; set; }
    public int ResultCountPerSample { get; set; }
    public double P95Milliseconds { get; set; }
    public double[] Milliseconds { get; set; } = Array.Empty<double>();
    public string[]? QueryPlan { get; set; }
}

public sealed class Step1aBenchmark
{
    public string Runtime { get; set; } = "";
    public int Indexed { get; set; }
    public int WarmupRounds { get; set; }
    public int ThresholdMilliseconds { get; set; }
    public bool Passed { get; set; }
    public double InsertSeconds { get; set; }
    public double ClearStoreMilliseconds { get; set; }
    public int ClearStoreTargetMilliseconds { get; set; } = 1000;
    public bool ClearStoreTargetMet { get; set; }
    public List<QueryMeasurement> Queries { get; set; } = new List<QueryMeasurement>();
    public CentralIndexComparison? CentralImportIndex { get; set; }

    private const string BenchmarkContact = "測試甲";

    internal static void Run(SqliteConnection db, SqliteConnection reader, Func<SqliteConnection> openColdReader, string reportPath)
    {
        var repo = new MailIndexRepository(db);
        const int count = 50000, size = 20, warmups = 5, samples = 40;
        var clock = Stopwatch.StartNew();
        for (int first = 0; first < count; first += 50)
        {
            var batch = new List<MailIndexRecord>(50);
            for (int j = first; j < first + 50; j++)
            {
                var mail = MakeMail(j);
                if (j >= 1 && j <= 60) mail.FolderPath = SparseFolder;
                else if (j >= 61 && j <= 120) mail.FolderPath = SparseFolder + "/子資料夾";
                else if (j >= 1000 && j < 19000) mail.FolderPath = CentralIndexComparison.DenseFolder;
                batch.Add(mail);
            }
            repo.UpsertBatch(batch);
        }
        using var countCommand = db.CreateCommand();
        countCommand.CommandText = "SELECT sqlite_compileoption_used('TEMP_STORE=3')";
        if (Convert.ToInt32(countCommand.ExecuteScalar()) != 1)
            throw new InvalidDataException("The packaged native SQLite build does not keep temp storage in memory.");
        countCommand.CommandText = "SELECT count(*) FROM emails";
        var report = new Step1aBenchmark {
            Runtime = "net10-x64 Release", Indexed = Convert.ToInt32(countCommand.ExecuteScalar()),
            InsertSeconds = clock.Elapsed.TotalSeconds, WarmupRounds = warmups, ThresholdMilliseconds = 300
        };
        if (report.Indexed != count) throw new InvalidDataException("Wrong benchmark population.");
        string shortContact = BenchmarkContact.Substring(0, 1);
        var cases = new List<(string Name, MailSearchRequest Filter, bool Continuation, int ExpectedCount)> {
            ("M402-X90", new MailSearchRequest { Query = "M402-X90" }, false, size),
            ("安規", new MailSearchRequest { Query = "安規" }, false, size),
            ("安規 / newest", new MailSearchRequest { Query = "安規", SortOrder = MailSortOrder.Newest, StoreIds = new[] { "bench" } }, false, size),
            ("安規 / newest second page", new MailSearchRequest { Query = "安規", SortOrder = MailSortOrder.Newest, StoreIds = new[] { "bench" } }, true, size),
            (shortContact, new MailSearchRequest { Query = shortContact }, false, size),
            (shortContact + " / newest", new MailSearchRequest { Query = shortContact, SortOrder=MailSortOrder.Newest, StoreIds=new[]{"bench"} }, false, size),
            ("PDF + CC Amy + UTC range", new MailSearchRequest { AttachmentName = ".pdf", Cc = "Amy",
                DateFromUtc = Epoch + 1000 * 60L, DateToUtc = Epoch + 40000 * 60L }, false, size),
            ("UL-report / second page",new MailSearchRequest { AttachmentName="UL-report", StoreIds=new[]{"bench"} },true, size),
            (shortContact + " / second page", new MailSearchRequest { Query = shortContact }, true, size),
            ("eminent / HTML table", new MailSearchRequest { Query = "eminent", SortOrder = MailSortOrder.Newest, StoreIds = new[] { "bench" } }, false, size),
            ("福委會限購 / folded subject, sparse", new MailSearchRequest { SubjectContains = "福委會限購 qa32", StoreIds = new[] { "bench" } }, false, size),
            ("Folded subject / zero matches", new MailSearchRequest { SubjectContains = "無命中 ＱＡ99", StoreIds = new[] { "bench" } }, false, 0),
            ("Folded subject / midword Latin, sparse", new MailSearchRequest { SubjectContains = "nentqaxy", StoreIds = new[] { "bench" } }, false, size)
        };
        foreach (bool includeChildren in new[] { false, true })
        {
            string name = includeChildren ? "Sparse old folder / subtree / " : "Sparse old folder / exact / ";
            var keyword = OldFolderRequest(includeChildren);
            keyword.Query = "qualification";
            cases.Add((name + "keyword", keyword, false, size));
            var attachment = OldFolderRequest(includeChildren);
            attachment.AttachmentName = "UL-report";
            cases.Add((name + "attachment", attachment, false, size));
            var date = OldFolderRequest(includeChildren);
            date.DateFromUtc = Epoch;
            date.DateToUtc = Epoch + count * 60L;
            cases.Add((name + "date", date, false, size));
        }
        var search = new MailIndexRepository(reader);
        var folderPlans = new Dictionary<string, string[]>();
        foreach (var test in cases.Where(c => c.Filter.FolderPathExact != null || c.Filter.FolderPathPrefix != null))
        {
            using var session = search.OpenSearch(test.Filter);
            folderPlans.Add(test.Name, session.ExplainFirstPageQueryPlan().ToArray());
        }
        using(var replay=search.OpenSearch(new MailSearchRequest {SortOrder=MailSortOrder.Newest,PageSize=20}))
        {
            var head=replay.ReadWindow(5000,default);
            var next=replay.ReadWindow(20,default);
            if(head.Count!=5000 || next.Count!=20 || head.Concat(next).Select(r=>r.DocId).Distinct().Count()!=5020)
                throw new InvalidOperationException("Large replay lost its cursor.");
        }
        var timings = cases.Select(_ => new List<double>(samples)).ToArray();
        for (int round = -warmups; round < samples; round++)
        for (int scenario = 0; scenario < cases.Count; scenario++)
        {
            var test = cases[scenario];
            IReadOnlyList<MailSearchResult> result;
            if (test.Continuation)
            {
                using var session = search.OpenSearch(test.Filter);
                var firstPage = session.ReadPage();
                clock.Restart();
                result = session.ReadPage();
                clock.Stop();
                if (firstPage.Select(x => x.DocId).Intersect(result.Select(x => x.DocId)).Any())
                    throw new InvalidOperationException("Duplicate on second page.");
            }
            else
            {
                clock.Restart();
                result = search.Search(test.Filter);
                clock.Stop();
            }
            if (result.Count != test.ExpectedCount) throw new InvalidDataException("Unexpected benchmark result count: " + test.Name);
            if (round >= 0) timings[scenario].Add(clock.Elapsed.TotalMilliseconds);
        }
        for (int i = 0; i < cases.Count; i++)
        {
            var sorted = timings[i].OrderBy(v => v).ToArray();
            string name = cases[i].Name;
            folderPlans.TryGetValue(name, out var plan);
            report.Queries.Add(new QueryMeasurement { Name = name, Samples = samples, ResultCountPerSample = cases[i].ExpectedCount,
                Milliseconds = timings[i].ToArray(), P95Milliseconds = sorted[(int)Math.Ceiling(0.95 * samples) - 1], QueryPlan = plan });
        }
        report.CentralImportIndex = CentralIndexComparison.Compare(db, reader, openColdReader, MakeMail);
        bool folderPlansPassed = folderPlans.All(plan => plan.Value.Length != 0 && plan.Value.All(step =>
            step.IndexOf("MATERIALIZE recent", StringComparison.OrdinalIgnoreCase) < 0 &&
            step.IndexOf("emails_date", StringComparison.OrdinalIgnoreCase) < 0));
        report.Passed = folderPlansPassed && report.Queries.All(q => q.P95Milliseconds <= report.ThresholdMilliseconds);
        var clearOperation = Guid.NewGuid();
        clock.Restart();
        repo.ClearStore("bench", clearOperation);
        clock.Stop();
        report.ClearStoreMilliseconds = clock.Elapsed.TotalMilliseconds;
        report.ClearStoreTargetMet = report.ClearStoreMilliseconds <= report.ClearStoreTargetMilliseconds;
        if (!repo.HasClearStoreReceipt("bench", clearOperation) || Convert.ToInt32(countCommand.ExecuteScalar()) != 0)
            throw new InvalidOperationException("Benchmark store did not clear and commit its receipt.");
        using (var file = new FileStream(reportPath, FileMode.CreateNew))
            new DataContractJsonSerializer(typeof(Step1aBenchmark)).WriteObject(file, report);
        if (!folderPlansPassed) throw new InvalidOperationException("Sparse folder query plan used the global recent/date path; see benchmark report.");
        if (!report.Passed) throw new InvalidOperationException("Warm P95 exceeded 300 ms; see benchmark report.");
    }

    private const string SparseFolder = "Archive/稀疏舊案";
    private static MailSearchRequest OldFolderRequest(bool includeChildren) => new MailSearchRequest
    {
        StoreId = "bench",
        StoreIds = new[] { "bench" },
        SortOrder = MailSortOrder.Newest,
        FolderPathExact = includeChildren ? null : SparseFolder,
        FolderPathPrefix = includeChildren ? SparseFolder : null
    };

    internal static void CreatePaneFixture(string nativeDirectory,string generation)
    {
        Guid id=Guid.ParseExact(generation,"N");
        string directory=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "OutlookLocalSearch","Benchmarks",id.ToString("N"));
        if(Directory.Exists(directory)) throw new IOException("Benchmark generation already exists.");
        Directory.CreateDirectory(directory);
        string database=Path.Combine(directory,"index.db");
        var cipher=SqlCipherDatabase.Initialize(nativeDirectory,"1100CE065015A1CCBD53FE2B7FD24DE4041F5D8CA1A7C400D011C1483E513031");
        byte[] key=DpapiKeyStore.LoadOrCreateForWriter(Path.Combine(directory,"key.dpapi"),database);
        try
        {
            using var db=cipher.Open(database,SqliteOpenMode.ReadWriteCreate,key);
            MailIndexSchema.Initialize(db);
            var repo=new MailIndexRepository(db);
            DateTime today=DateTime.Today;
            long epoch=new DateTimeOffset(new DateTime(today.Year,today.Month,1).AddMonths(-1)).ToUnixTimeSeconds();
            for(int i=0;i<50000;i+=50)
            {
                var batch=Enumerable.Range(i,50).Select(MakeMail).ToArray();
                foreach(var mail in batch)
                {
                    mail.SentUtc=mail.ReceivedUtc=epoch+(mail.ReceivedUtc-Epoch)/2;
                    if(mail.People.Length>0 && mail.ReceivedUtc%4==0)
                        mail.People[0].SmtpAddress="amy2@example.test";
                }
                repo.UpsertBatch(batch);
            }
            using var cmd=db.CreateCommand();cmd.CommandText="SELECT count(*) FROM emails";
            if(Convert.ToInt32(cmd.ExecuteScalar())!=50000) throw new InvalidDataException("Fixture count mismatch.");
        }
        finally { Array.Clear(key,0,key.Length); }
        File.WriteAllText(Path.Combine(directory,"ready-50000"),"50000");
    }
    private const long Epoch = 1700000000;
    private static MailIndexRecord MakeMail(int i)
    {
        string number = i.ToString(CultureInfo.InvariantCulture);
        string subject = i % 13 == 0 ? "M402-X90 engineering review " : "Project verification ";
        if (i == 0) subject = SqlCipherFixture.Subject + " " + SqlCipherFixture.Body;
        string body = (i % 5 == 0 ? $"{BenchmarkContact}協助確認。" : "") + (i % 7 == 0 ? "安規驗證進度。" : "") +
            "Please review the revised qualification schedule and return the test record. Sample " + number;
        if (i >= 1 && i <= 24)
        {
            subject += "福委会限购 ＱＡ３２ ＥＭＩＮＥＮＴＱＡＸＹＺ ";
            body += "\n" + EmailBodyStripper.Strip(null, "<table><tr><td>Supplier</td><td>EMINENT</td></tr></table>").BodyTop;
        }
        return new MailIndexRecord { StoreId = "bench", EntryId = number, FolderPath = "Inbox/Project" + (i % 50),
            Subject = subject + number, BodyTop = body, BodyQuoted = i % 8 == 0 ? "Earlier qualification schedule." : "",
            ReceivedUtc = Epoch + i * 60L, SentUtc = Epoch + i * 60L,
            ClassificationState = i % 97 == 0 ? "RESTRICTED" : "ALLOWED",
            People = i % 7 == 0 ? new[] { new MailPerson { Role = "CC", DisplayName = "Amy", SmtpAddress = "amy@example.test" } }
                : Array.Empty<MailPerson>(),
            Attachments = i % 3 == 0 ? new[] { new MailAttachment { Filename = "UL-report-" + number + ".pdf" } }
                : Array.Empty<MailAttachment>() };
    }
}
