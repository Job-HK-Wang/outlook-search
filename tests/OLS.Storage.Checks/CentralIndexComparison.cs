using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using Microsoft.Data.Sqlite;
using OLS.Storage;

public sealed class CentralIndexComparison
{
    internal const string DenseFolder = "Inbox/CentralDense";
    private const string Name = "emails_folder_date";
    private const string WriterStore = "central-index-write-fixture";
    private const string AddIndex = "CREATE INDEX emails_folder_date ON emails(store_id, folder_path, received_utc DESC, doc_id) WHERE is_deleted=0";
    private const string DropIndex = "DROP INDEX IF EXISTS emails_folder_date";

    public bool RecommendIndex { get; set; }
    public double WriterBaselineMedianMs { get; set; }
    public double WriterTrialMedianMs { get; set; }
    public long BaselineWalBytes { get; set; }
    public long TrialWalBytes { get; set; }
    public List<CentralIndexCase> Queries { get; set; } = new List<CentralIndexCase>();

    private sealed class Measurements
    {
        internal readonly List<double> Warm = new List<double>(), Cold = new List<double>();
        internal readonly List<double> WindowWarm = new List<double>(), WindowCold = new List<double>();
        internal string[] Plan = Array.Empty<string>();
        internal string[] WindowPlan = Array.Empty<string>();
        internal string? ExactResult;
    }

    internal static CentralIndexComparison Compare(SqliteConnection db, SqliteConnection reader,
        Func<SqliteConnection> openColdReader, Func<int,MailIndexRecord> makeMail)
    {
        var scenarios = new[]
        {
            (Name: "empty/50", Query: "", Quoted: false, Limit: 50),
            (Name: "empty/150", Query: "", Quoted: false, Limit: 150),
            (Name: "common/50", Query: "qualification", Quoted: false, Limit: 50),
            (Name: "common/150", Query: "qualification", Quoted: false, Limit: 150),
            (Name: "quoted/50", Query: "Earlier qualification", Quoted: true, Limit: 50),
            (Name: "quoted/150", Query: "Earlier qualification", Quoted: true, Limit: 150),
            (Name: "selective/50", Query: "M402-X90", Quoted: false, Limit: 50)
        };
        var matrix = new[] { scenarios.Select(_ => new Measurements()).ToArray(),
                             scenarios.Select(_ => new Measurements()).ToArray() };
        var writerTimes = new[] { new List<double>(), new List<double>() };
        var walBytes = new long[2];
        var write = new MailIndexRepository(db);
        var search = new MailIndexRepository(reader);
        bool hadIndex;
        using (var schema = db.CreateCommand())
        {
            schema.CommandText = "SELECT count(*) FROM sqlite_master WHERE type='index' AND name='emails_folder_date'";
            hadIndex = (long)schema.ExecuteScalar()! != 0;
        }

        // Counterbalance warm page/cache effects on the same encrypted database.
        try
        {
            foreach (int variant in new[] { 0, 1, 1, 0 })
            {
                Execute(db, DropIndex);
                if (variant == 1) Execute(db, AddIndex);
                for (int index = 0; index < scenarios.Length; index++)
                {
                    var c = scenarios[index];
                    var request = new CentralFilterRequest
                    {
                        Request = new MailSearchRequest
                        {
                            Query = c.Query, IncludeQuoted = c.Quoted, StoreId = "bench",
                            StoreIds = new[] { "bench" }, FolderPathExact = DenseFolder
                        },
                        Limit = c.Limit, StopAfterLimit = true
                    };
                    var measurement = matrix[variant][index];
                    // EXPLAIN itself does not necessarily reprepare a warmed read connection after DDL.
                    using (var planReader = openColdReader())
                    using (var session = new MailSearchSession(planReader, request.Request, MailSortOrder.Newest))
                    {
                        measurement.Plan = session.ExplainCentralCandidatePlan().ToArray();
                        if (variant == 1) measurement.WindowPlan = session.ExplainCentralDateWindowPlan().ToArray();
                    }
                    for (int warm = -3; warm < 15; warm++)
                    {
                        var watch = Stopwatch.StartNew();
                        var response = ReadVariant(reader, request, variant);
                        watch.Stop();
                        AssertSame(response, measurement);
                        if (warm >= 0) measurement.Warm.Add(watch.Elapsed.TotalMilliseconds);
                        if (variant == 1 && c.Query.Length != 0)
                        {
                            watch.Restart();
                            using var session = new MailSearchSession(reader,request.Request,MailSortOrder.Newest);
                            var trial = session.ReadCentralFilterMatches(c.Limit,true,default,useDateWindow:true);
                            watch.Stop();
                            AssertSame(trial,measurement);
                            if (warm >= 0) measurement.WindowWarm.Add(watch.Elapsed.TotalMilliseconds);
                        }
                    }
                    for (int cold = 0; cold < 3; cold++)
                    {
                        // Cold SQLCipher connection, without claiming a cold OS disk cache.
                        using var connection = openColdReader();
                        var watch = Stopwatch.StartNew();
                        var response = ReadVariant(connection, request, variant);
                        watch.Stop();
                        AssertSame(response, measurement);
                        measurement.Cold.Add(watch.Elapsed.TotalMilliseconds);
                        if (variant == 1 && c.Query.Length != 0)
                        {
                            using var windowReader = openColdReader();
                            watch.Restart();
                            using var session = new MailSearchSession(windowReader,request.Request,MailSortOrder.Newest);
                            var trial = session.ReadCentralFilterMatches(c.Limit,true,default,useDateWindow:true);
                            watch.Stop();
                            AssertSame(trial,measurement);
                            measurement.WindowCold.Add(watch.Elapsed.TotalMilliseconds);
                        }
                    }
                }

                Execute(db, "PRAGMA wal_checkpoint(TRUNCATE)");
                for (int batch = 0; batch < 6; batch++)
                {
                    var rows = Enumerable.Range(50000 + batch * 50, 50).Select(makeMail).ToArray();
                    foreach (var row in rows)
                    {
                        row.StoreId = WriterStore;
                        row.FolderPath = DenseFolder;
                    }
                    var watch = Stopwatch.StartNew();
                    write.UpsertBatch(rows);
                    watch.Stop();
                    writerTimes[variant].Add(watch.Elapsed.TotalMilliseconds);
                }
                var wal = new FileInfo(db.DataSource + "-wal");
                if (wal.Exists) walBytes[variant] = Math.Max(walBytes[variant], wal.Length);
                write.ClearStore(WriterStore, Guid.NewGuid());
            }
        }
        finally
        {
            Execute(db, DropIndex);
            if (hadIndex) Execute(db, AddIndex);
        }

        var result = new CentralIndexComparison
        {
            WriterBaselineMedianMs = Percentile(writerTimes[0], 0.50),
            WriterTrialMedianMs = Percentile(writerTimes[1], 0.50),
            BaselineWalBytes = walBytes[0], TrialWalBytes = walBytes[1]
        };
        for (int index = 0; index < scenarios.Length; index++)
        {
            var baseline = matrix[0][index];
            var trial = matrix[1][index];
            if (baseline.ExactResult != trial.ExactResult)
                throw new InvalidDataException("The candidate folder index changed EntryID membership or order.");
            result.Queries.Add(new CentralIndexCase
            {
                Name = scenarios[index].Name, BaselinePlan = baseline.Plan, TrialPlan = trial.Plan,
                BaselineMedianMs = Percentile(baseline.Warm, 0.50), TrialMedianMs = Percentile(trial.Warm, 0.50),
                BaselineP95Ms = Percentile(baseline.Warm, 0.95), TrialP95Ms = Percentile(trial.Warm, 0.95),
                BaselineColdMedianMs = Percentile(baseline.Cold, 0.50), TrialColdMedianMs = Percentile(trial.Cold, 0.50),
                DateWindowMedianMs = trial.WindowWarm.Count == 0 ? (double?)null : Percentile(trial.WindowWarm,0.50),
                DateWindowPlan = trial.WindowPlan,
                DateWindowP95Ms = trial.WindowWarm.Count == 0 ? (double?)null : Percentile(trial.WindowWarm,0.95),
                DateWindowColdMedianMs = trial.WindowCold.Count == 0 ? (double?)null : Percentile(trial.WindowCold,0.50)
            });
        }
        result.RecommendIndex = result.Queries.All(c => c.BaselinePlan.All(step => step.IndexOf(Name, StringComparison.Ordinal) < 0)) &&
            result.Queries.Take(2).All(c => c.TrialPlan.Any(step => step.IndexOf(Name, StringComparison.Ordinal) >= 0) &&
            c.TrialMedianMs <= c.BaselineMedianMs * 0.9 && c.TrialColdMedianMs <= c.BaselineColdMedianMs) &&
            result.Queries.All(c => c.TrialP95Ms <= c.BaselineP95Ms * 1.1) &&
            result.WriterTrialMedianMs <= result.WriterBaselineMedianMs * 1.1;
        CheckAdaptiveBoundaries(write, reader, makeMail);
        return result;
    }

    private static void CheckAdaptiveBoundaries(MailIndexRepository writer, SqliteConnection reader,
        Func<int, MailIndexRecord> makeMail)
    {
        const string store = "central-routing-boundaries";
        var records = Enumerable.Range(0, 360).Select(i =>
        {
            var row = makeMail(60000 + i);
            row.StoreId = store;
            row.FolderPath = DenseFolder;
            row.EntryId = "route-" + i;
            row.ReceivedUtc = 1700000000 + i / 4; // Exercise ties across both routing boundaries.
            row.Subject = "routing fixture";
            row.BodyTop = (i >= 300 ? "routedense " : "") +
                (i < 330 && i % 13 == 0 ? "routesparse " : "") + (i < 80 ? "routeold " : "");
            row.BodyQuoted = i % 7 == 0 ? "routequote" : "";
            return row;
        }).ToArray();
        for (int offset = 0; offset < records.Length; offset += 50)
            writer.UpsertBatch(records.Skip(offset).Take(50).ToArray());
        foreach (string word in new[] { "routedense", "routesparse", "routeold", "routemissing", "routequote" })
        foreach (int limit in new[] { 19, 50, 150 })
        {
            var request = new CentralFilterRequest
            {
                Request = new MailSearchRequest { Query = word, StoreId = store, StoreIds = new[] { store },
                    FolderPathExact = DenseFolder, IncludeQuoted = word == "routequote" },
                Limit = limit, StopAfterLimit = true
            };
            CentralFilterMatches expected;
            using (var exact = new MailSearchSession(reader, request.Request, MailSortOrder.Newest))
                expected = exact.ReadCentralFilterMatches(limit, true, default);
            var actual = new MailIndexRepository(reader).GetCentralFilterMatches(request);
            if (actual.TotalCount != expected.TotalCount || actual.HasMore != expected.HasMore ||
                !actual.Items.Select(item => item.EntryId).SequenceEqual(expected.Items.Select(item => item.EntryId)))
                throw new InvalidDataException("Production central routing skipped, duplicated or reordered a boundary result.");
        }
        writer.ClearStore(store);
    }

    private static CentralFilterMatches ReadVariant(SqliteConnection connection, CentralFilterRequest request, int variant)
    {
        // The no-index baseline must keep using the original query. The indexed trial
        // goes through the public repository entry point, including production routing.
        if (variant == 1) return new MailIndexRepository(connection).GetCentralFilterMatches(request);
        using var session = new MailSearchSession(connection, request.Request, MailSortOrder.Newest);
        return session.ReadCentralFilterMatches(request.Limit, request.StopAfterLimit, default);
    }

    private static void AssertSame(CentralFilterMatches result, Measurements measurement)
    {
        string identity = result.TotalCount + " " + result.HasMore + " " + string.Join(",", result.Items.Select(item => item.EntryId));
        if (result.Items.Length == 0 || measurement.ExactResult != null && identity != measurement.ExactResult)
            throw new InvalidDataException("The synthetic central query changed membership or order between samples.");
        measurement.ExactResult = identity;
    }

    private static double Percentile(List<double> times, double fraction) =>
        times.OrderBy(time => time).ElementAt((int)Math.Ceiling(times.Count * fraction) - 1);

    private static void Execute(SqliteConnection db, string sql)
    {
        using var command = db.CreateCommand();
        command.CommandText = sql;
        command.ExecuteNonQuery();
    }
}

public sealed class CentralIndexCase
{
    public string Name { get; set; } = "";
    public string[] BaselinePlan { get; set; } = Array.Empty<string>();
    public string[] TrialPlan { get; set; } = Array.Empty<string>();
    public double BaselineMedianMs { get; set; }
    public double TrialMedianMs { get; set; }
    public double BaselineP95Ms { get; set; }
    public double TrialP95Ms { get; set; }
    public double BaselineColdMedianMs { get; set; }
    public double TrialColdMedianMs { get; set; }
    public double? DateWindowMedianMs { get; set; }
    public string[] DateWindowPlan { get; set; } = Array.Empty<string>();
    public double? DateWindowP95Ms { get; set; }
    public double? DateWindowColdMedianMs { get; set; }
}
