using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Microsoft.Data.Sqlite;
using OLS.Core;
using SQLitePCL;

namespace OLS.Storage
{
    /// <summary>Owns a read snapshot across pages. Dispose when the search is cancelled or replaced.</summary>
    public sealed class MailSearchSession : IDisposable
    {
        private readonly SqliteTransaction _tx;
        private readonly MailSearchQuery _query;
        private readonly List<(string, object?)> _args = new List<(string, object?)>();
        private readonly string _prefix;
        private readonly string? _recentFilters;
        private readonly string? _recentTextMembership;
        private readonly string? _centralWindowFilters, _centralWindowMembership;
        private readonly int _pageSize;
        private readonly bool _quoted, _filename, _dateFiltered;
        private readonly HashSet<string> _modelKeys;
        private const int RecentCandidateLimit = 200;
        private bool _finished, _hasCursor;
        private long _id;
        private double _score;
        private long _timeKey;
        private readonly string _order;
        private bool? _hasPendingLocations;
        private MailSearchResult? _next;
        public bool HasMore => _next != null;
        public int PageSize => _pageSize;

        internal MailSearchSession(SqliteConnection connection, MailSearchRequest request, string? orderOverride = null)
        {
            if (request.PageSize <= 0) throw new ArgumentOutOfRangeException(nameof(request.PageSize));
            _pageSize = request.PageSize;
            _query = MailSearchQuery.Parse(request.Query);
            _order = orderOverride ?? (string.IsNullOrEmpty(request.SortOrder)
                ? (_query.IsEmpty ? MailSortOrder.Newest : MailSortOrder.Relevance) : request.SortOrder!);
            if (_order == MailSortOrder.Relevance && _query.IsEmpty) _order = MailSortOrder.Newest;
            if (_order != MailSortOrder.Newest && _order != MailSortOrder.Oldest && _order != MailSortOrder.Relevance)
                throw new ArgumentException("Unknown sort order.");
            _modelKeys = new HashSet<string>(MailTextTokenizer.Tokenize(request.Query).CodeKeys.Select(k => k.Term),
                StringComparer.Ordinal);
            _quoted = request.IncludeQuoted;
            _dateFiltered = _query.IsEmpty && (request.DateFromUtc.HasValue || request.DateToUtc.HasValue);
            _filename = !string.IsNullOrEmpty(request.AttachmentName);
            var filters = new List<string> { "m.is_deleted=0", "m.classification_state='ALLOWED'", "m.index_status='OK'",
                MailIndexRepository.PolicyVisibility("m.") };
            if (_query.IsEmpty && !string.IsNullOrWhiteSpace(request.Query)) filters.Add("0");
            if (request.StoreIds != null)
                filters.Add(MailIndexRepository.SourceFilter("m.store_id", request.StoreIds, _args));
            if (!string.IsNullOrWhiteSpace(request.SubjectContains))
            {
                string subject = MailTextTokenizer.Fold(ContentHash.Repair(request.SubjectContains!.Trim()));
                AddFilter(filters, "instr(ols_fold(m.subject),$subject)>0", "$subject", subject);
                AddFilter(filters, "m.doc_id IN (SELECT rowid FROM mail_fts WHERE mail_fts MATCH $subjectMatch)",
                    "$subjectMatch", MailSearchQuery.SubjectSubstringCandidate(subject));
            }
            AddFilter(filters, "m.store_id=$store", "$store", request.StoreId);
            AddFilter(filters, "m.received_utc >= $start", "$start", request.DateFromUtc);
            AddFilter(filters, "m.received_utc < $end", "$end", request.DateToUtc);
            AddFilter(filters, "m.has_real_attachment=$attached", "$attached", request.HasRealAttachment);
            bool folderScoped = !string.IsNullOrEmpty(request.FolderPathExact) || !string.IsNullOrEmpty(request.FolderPathPrefix);
            if (!string.IsNullOrEmpty(request.FolderPathExact))
                AddFilter(filters, "m.folder_path=$exactFolder", "$exactFolder", MailIndexRepository.Folder(request.FolderPathExact!));
            if (!string.IsNullOrEmpty(request.FolderPathPrefix))
            {
                string folder = MailIndexRepository.Folder(request.FolderPathPrefix!);
                AddFilter(filters, "(m.folder_path=$folder OR instr(m.folder_path,$folder || '/')=1)", "$folder", folder);
            }
            AddPerson(filters, "FROM", request.From, request.FromAddresses);
            AddPerson(filters, "TO", request.To, request.ToAddresses);
            AddPerson(filters, "CC", request.Cc, request.CcAddresses);
            AddPerson(filters, "BCC", request.Bcc, request.BccAddresses);
            if (_filename)
            {
                string beforeAttachment = string.Join(" AND ",filters);
                AddAttachment(filters, request.AttachmentName!);
                if (!folderScoped && _order == MailSortOrder.Newest && _query.IsEmpty && _args.Any(a=>a.Item1=="$trigram"))
                    _recentFilters=beforeAttachment;
            }
            string conditions = string.Join(" AND ", filters);
            if (_order != MailSortOrder.Relevance)
            {
                if (!_query.IsEmpty)
                {
                    _args.Add(("$match", _query.MatchExpression));
                    string CandidateIds(string bound)
                    {
                        string main = "SELECT rowid FROM mail_fts WHERE mail_fts MATCH $match" + bound;
                        return _quoted ? main + " UNION SELECT rowid FROM mail_quoted_fts WHERE mail_quoted_fts MATCH $match" + bound : main;
                    }
                    var hits = CandidateIds("");
                    if (!folderScoped && _order == MailSortOrder.Newest)
                    {
                        _recentFilters = conditions;
                        // For a compact recent window, the rowid bounds let FTS skip old matches.
                        // Keep the full FTS path for scattered IDs and intersect by ID in either case.
                        const string bound = " AND rowid BETWEEN (SELECT lo FROM recent_bounds) AND (SELECT hi FROM recent_bounds)";
                        const int maxIdSpan = RecentCandidateLimit * 8;
                        _recentTextMembership = "CASE WHEN (SELECT hi-lo<=" + maxIdSpan + " FROM recent_bounds) THEN r.doc_id IN (" +
                            CandidateIds(bound) + ") ELSE r.doc_id IN (" + hits + ") END";
                    }
                    if (_order == MailSortOrder.Newest && !string.IsNullOrEmpty(request.StoreId) &&
                        !string.IsNullOrEmpty(request.FolderPathExact) && string.IsNullOrEmpty(request.FolderPathPrefix))
                    {
                        _centralWindowFilters = conditions;
                        const string bounded = " AND rowid BETWEEN (SELECT lo FROM window_bounds) AND (SELECT hi FROM window_bounds)";
                        _centralWindowMembership = "r.doc_id IN (" + CandidateIds(bounded) + ")";
                    }
                    conditions += " AND m.doc_id IN (" + hits + ")";
                }
                _prefix = "WITH ranked AS (SELECT doc_id,m.received_utc AS score FROM emails m" +
                    (_dateFiltered && !folderScoped ? " INDEXED BY emails_date" : "") + " WHERE " + conditions + ") ";
            }
            else
            {
                _args.Add(("$match", _query.MatchExpression));
                string main = FtsBranch("mail_fts", conditions);
                _prefix = _quoted
                    ? "WITH hits AS MATERIALIZED (" + main + " UNION ALL " + FtsBranch("mail_quoted_fts", conditions) +
                      "), ranked AS (SELECT doc_id,min(score) AS score FROM hits GROUP BY doc_id) "
                    : "WITH ranked AS (" + main + ") ";
            }
            _tx = connection.BeginTransaction(deferred: true);
        }

        private static string FtsBranch(string table, string filters) =>
            "SELECT m.doc_id,bm25(" + table + ",2.0,1.0,2.0,1.0) AS score FROM " + table +
            " JOIN emails m ON m.doc_id=" + table + ".rowid WHERE " + table + " MATCH $match AND " + filters;

        private void AddFilter(List<string> clauses, string sql, string name, object? value)
        {
            if (value == null) return;
            clauses.Add(sql);
            _args.Add((name, value));
        }

        private void AddPerson(List<string> clauses, string role, string? value, string[]? addresses)
        {
            var alternatives = new List<string>();
            var exact = new HashSet<string>(addresses ?? Array.Empty<string>(), StringComparer.OrdinalIgnoreCase);
            int index = 0;
            string Bind(string term)
            {
                string key = "$person" + role + index++;
                _args.Add((key, term));
                return key;
            }
            foreach (string term in (value ?? "").Split(',', ';', '、').Select(t => t.Trim())
                .Where(t => t.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (term.Contains("@")) exact.Add(term);
                else
                {
                    string key = Bind(term);
                    alternatives.Add("(instr(lower(display_name),lower(" + key + "))>0 OR instr(lower(smtp_address),lower(" + key + "))>0)");
                }
            }
            if (exact.Count > 0)
                alternatives.Add("smtp_address IN (" + string.Join(",", exact.Select(Bind)) + ")");
            if (alternatives.Count == 0) return;
            string matches = "role='" + role + "' AND (" + string.Join(" OR ", alternatives) + ")";
            clauses.Add(_dateFiltered
                ? "EXISTS (SELECT 1 FROM email_people p WHERE p.doc_id=m.doc_id AND " + matches + ")"
                : "m.doc_id IN (SELECT doc_id FROM email_people WHERE " + matches + ")");
        }

        private void AddAttachment(List<string> clauses, string value)
        {
            string name = MailTextTokenizer.Fold(ContentHash.Repair(value));
            string predicate;
            if (name.Length > 1 && name[0] == '.' && name.IndexOf('.', 1) < 0)
                predicate = "ext_lower=$filename";
            else
            {
                predicate = "instr(filename_lower,$filename)>0";
                int codePoints = name.Length - name.Count(char.IsLowSurrogate);
                if (codePoints >= 3 && name.IndexOf('\0') < 0)
                {
                    predicate += " AND attach_id IN (SELECT rowid FROM attachments_fts WHERE attachments_fts MATCH $trigram)";
                    _args.Add(("$trigram", "\"" + name.Replace("\"", "\"\"") + "\""));
                }
            }
            string attachmentFilter = _dateFiltered
                ? "EXISTS (SELECT 1 FROM attachments a WHERE a.doc_id=m.doc_id AND a.is_inline=0 AND " + predicate + ")"
                : "m.doc_id IN (SELECT doc_id FROM attachments WHERE is_inline=0 AND " + predicate + ")";
            AddFilter(clauses, attachmentFilter, "$filename", name);
        }

        public IReadOnlyList<MailSearchResult> ReadPage(CancellationToken cancellationToken = default) =>
            ReadRows(_pageSize, cancellationToken);

        public IReadOnlyList<MailSearchResult> ReadWindow(int count, CancellationToken token)
        {
            if (count < 1 || count > 5000) throw new ArgumentOutOfRangeException(nameof(count));
            var rows = new List<MailSearchResult>();
            if (_next != null) rows.Add(_next);
            rows.AddRange(ReadRows(count + 1 - rows.Count, token));
            _next = rows.Count > count ? rows[count] : null;
            if (_next != null) rows.RemoveAt(count);
            return rows;
        }

        private IReadOnlyList<MailSearchResult> ReadRows(int limit, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var results = new List<MailSearchResult>();
            var handle = _tx.Connection?.Handle ?? throw new ObjectDisposedException(nameof(MailSearchSession));
            using var interrupt = cancellationToken.Register(() => raw.sqlite3_interrupt(handle));
            var initial = (_hasCursor, _score, _id, _finished, _timeKey);
            try
            {
                // Bound the first date-index walk for common keywords and filenames.
                // Sparse terms then resume the complete FTS search at the last inspected match.
                bool tryRecent = _recentFilters != null;
                while (!_finished && results.Count < limit)
                {
                    using var cmd = CreatePageCommand(tryRecent);
                    using var reader = cmd.ExecuteReader();
                    int inspected = 0;
                    while (results.Count < limit && reader.Read())
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        inspected++;
                        _hasCursor = true;
                        _id = reader.GetInt64(0);
                        if (_order == MailSortOrder.Relevance) _score = reader.GetDouble(1);
                        else { _timeKey = reader.GetInt64(1); _score = _order == MailSortOrder.Newest ? -_timeKey : _timeKey; }
                        var result = Confirm(reader);
                        if (result != null) results.Add(result);
                    }
                    if (!tryRecent && results.Count < limit && inspected < 200) _finished = true;
                    tryRecent=false;
                }
                PopulateCards(results, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                return results;
            }
            catch (SqliteException) when (cancellationToken.IsCancellationRequested)
            {
                (_hasCursor, _score, _id, _finished, _timeKey) = initial;
                throw new OperationCanceledException(cancellationToken);
            }
            catch (OperationCanceledException)
            {
                (_hasCursor, _score, _id, _finished, _timeKey) = initial;
                throw;
            }
        }

        internal CentralFilterMatches ReadCentralFilterMatches(int limit, bool stopAfterLimit, CancellationToken cancellationToken,
            bool useDateWindow = false)
        {
            var matches = new List<CentralFilterMatch>(limit);
            var result = new CentralFilterMatches();
            long total = ReadCentralFilterCandidates(matches, limit, stopAfterLimit, cancellationToken, result,useDateWindow);
            result.Items = matches.ToArray();
            result.TotalCount = total;
            result.HasMore = total > limit;
            return result;
        }

        internal long CountCentralFilterMatches(CancellationToken cancellationToken) =>
            ReadCentralFilterCandidates(null, 0, false, cancellationToken);

        private long ReadCentralFilterCandidates(List<CentralFilterMatch>? matches, int limit, bool stopAfterLimit,
            CancellationToken cancellationToken, CentralFilterMatches? metrics = null,bool useDateWindow = false)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var handle = _tx.Connection?.Handle ?? throw new ObjectDisposedException(nameof(MailSearchSession));
            using var interrupt = cancellationToken.Register(() => raw.sqlite3_interrupt(handle));
            try
            {
                if (matches == null && _query.IsEmpty)
                {
                    using var count = MailIndexRepository.Command(_tx, _prefix + " SELECT count(*) FROM ranked", _args.ToArray());
                    long exact = (long)count.ExecuteScalar()!;
                    cancellationToken.ThrowIfCancellationRequested();
                    return exact;
                }

                long total = 0;
                bool Enough() => stopAfterLimit && total > limit;
                string bodyColumn = _query.IsEmpty ? "''" : "m.body_top";
                string quotedColumn = _quoted && !_query.IsEmpty ? "m.body_quoted" : "''";
                string projection = matches == null ? "" :
                    ", m.store_id,m.entry_id,m.internet_msg_id,m.received_utc," + PendingLocationProjection("m.doc_id");
                const int batchSize = 64;
                var candidateIds = new List<long>(batchSize);
                double Milliseconds(long start) => (System.Diagnostics.Stopwatch.GetTimestamp() - start) * 1000d /
                    System.Diagnostics.Stopwatch.Frequency;
                void ConfirmCandidates()
                {
                    if (candidateIds.Count == 0) return;
                    long started = metrics == null ? 0 : System.Diagnostics.Stopwatch.GetTimestamp();
                    bool readIdentities = matches != null && matches.Count < limit;
                    if (_query.IsEmpty && !readIdentities)
                    {
                        total += stopAfterLimit ? Math.Min(candidateIds.Count, limit + 1L - total) : candidateIds.Count;
                        candidateIds.Clear();
                        if (metrics != null) metrics.SqlConfirmMs += Milliseconds(started);
                        return;
                    }

                    // The outer cursor sorts only integer keys. Do not put the bodies of all
                    // candidates in an ORDER BY temporary table just to count confirmed hits.
                    var ids = string.Join(",", candidateIds.Select(id => id.ToString(System.Globalization.CultureInfo.InvariantCulture)));
                    using var page = MailIndexRepository.Command(_tx,
                        $"SELECT m.subject,{bodyColumn},{quotedColumn}" + (readIdentities ? projection : "") +
                        $" FROM emails m WHERE m.doc_id IN ({ids})" +
                        (readIdentities ? " ORDER BY m.received_utc DESC,m.doc_id" : ""));
                    using var reader = page.ExecuteReader();
                    while (!Enough() && reader.Read())
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        string subject = reader.GetString(0);
                        if (!_query.IsEmpty)
                        {
                            string body = reader.GetString(1);
                            if (ConfirmText(reader, subject, ref body, out _, quotedColumn: 2).Count == 0) continue;
                        }

                        total++;
                        if (matches == null || matches.Count == limit) continue;
                        matches.Add(new CentralFilterMatch
                        {
                            StoreId = reader.GetString(3), EntryId = reader.GetString(4),
                            InternetMessageId = reader.IsDBNull(5) ? null : reader.GetString(5),
                            ReceivedUtc = reader.GetInt64(6), Subject = subject,
                            LocationPending = reader.GetBoolean(7)
                        });
                    }
                    candidateIds.Clear();
                    if (metrics != null) metrics.SqlConfirmMs += Milliseconds(started);
                }

                long queryStarted = metrics == null ? 0 : System.Diagnostics.Stopwatch.GetTimestamp();
                long? resumeDate = null;
                long resumeId = 0;
                if (useDateWindow && !_quoted && stopAfterLimit && matches != null && _centralWindowFilters != null)
                {
                    // Read a small indexed date window before asking the full FTS path for older
                    // results. Keep the last scanned key even if that row was not a text match.
                    using var window = CreateCentralDateWindowCommand();
                    using var recent = window.ExecuteReader();
                    int windowRows = 0;
                    while (!Enough() && recent.Read())
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        windowRows++;
                        resumeId = recent.GetInt64(0);
                        resumeDate = recent.GetInt64(1);
                        if (recent.GetBoolean(2)) candidateIds.Add(resumeId);
                        if (candidateIds.Count == batchSize) ConfirmCandidates();
                        if (windowRows == 32)
                        {
                            ConfirmCandidates();
                            // Estimate using confirmed matches, including all text and policy checks.
                            // A sparse window resumes the exact FTS path behind the last inspected key.
                            if (total * RecentCandidateLimit < (limit + 1L) * windowRows) break;
                        }
                    }
                    ConfirmCandidates();
                    if (metrics != null) metrics.SqlCandidateReadMs += Math.Max(0,Milliseconds(queryStarted) - metrics.SqlConfirmMs);
                    if (Enough()) return total;
                    queryStarted = metrics == null ? 0 : System.Diagnostics.Stopwatch.GetTimestamp();
                }
                using var command = CreateCentralKeysCommand(matches != null,resumeDate,resumeId);
                using var candidates = command.ExecuteReader();
                bool hasRow = candidates.Read();
                if (metrics != null) metrics.SqlFirstRowMs = Milliseconds(queryStarted);
                while (hasRow)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    candidateIds.Add(candidates.GetInt64(0));
                    if (candidateIds.Count == batchSize) ConfirmCandidates();
                    if (Enough()) break;
                    long readStarted = metrics == null ? 0 : System.Diagnostics.Stopwatch.GetTimestamp();
                    hasRow = candidates.Read();
                    if (metrics != null) metrics.SqlCandidateReadMs += Milliseconds(readStarted);
                }
                ConfirmCandidates();

                cancellationToken.ThrowIfCancellationRequested();
                return total;
            }
            catch (SqliteException) when (cancellationToken.IsCancellationRequested)
            {
                throw new OperationCanceledException(cancellationToken);
            }
        }

        private SqliteCommand CreateCentralKeysCommand(bool ordered,long? before = null,long id = 0)
        {
            var command = MailIndexRepository.Command(_tx,_prefix + " SELECT doc_id FROM ranked" +
                (before.HasValue ? " WHERE (score < $resumeDate OR (score=$resumeDate AND doc_id > $resumeId))" : "") +
                (ordered ? " ORDER BY score DESC,doc_id" : ""),_args.ToArray());
            if (before.HasValue)
            {
                command.Parameters.AddWithValue("$resumeDate",before.Value);
                command.Parameters.AddWithValue("$resumeId",id);
            }
            return command;
        }

        private SqliteCommand CreateCentralDateWindowCommand() => MailIndexRepository.Command(_tx,
            "WITH recent AS MATERIALIZED (SELECT m.doc_id,m.received_utc FROM emails m INDEXED BY emails_folder_date WHERE " +
            _centralWindowFilters + " ORDER BY m.received_utc DESC,m.doc_id LIMIT " + RecentCandidateLimit + ")," +
            " window_bounds AS MATERIALIZED (SELECT min(doc_id) AS lo,max(doc_id) AS hi FROM recent)" +
            " SELECT r.doc_id,r.received_utc," + _centralWindowMembership + " FROM recent r ORDER BY r.received_utc DESC,r.doc_id",
            _args.ToArray());

        internal IReadOnlyList<string> ExplainCentralCandidatePlan()
        {
            using var command = CreateCentralKeysCommand(true);
            command.CommandText = "EXPLAIN QUERY PLAN " + command.CommandText;
            using var reader = command.ExecuteReader();
            var plan = new List<string>();
            while (reader.Read()) plan.Add(reader.GetString(3));
            return plan;
        }

        internal IReadOnlyList<string> ExplainCentralDateWindowPlan()
        {
            if (_centralWindowFilters == null) return Array.Empty<string>();
            using var command = CreateCentralDateWindowCommand();
            command.CommandText = "EXPLAIN QUERY PLAN " + command.CommandText;
            using var reader = command.ExecuteReader();
            var plan = new List<string>();
            while (reader.Read()) plan.Add(reader.GetString(3));
            return plan;
        }

        private SqliteCommand CreatePageCommand(bool tryRecent)
        {
            bool newest = _order == MailSortOrder.Newest;
            string cursor = "";
            if (_hasCursor && !tryRecent)
                cursor = newest
                    ? " WHERE (r.score<$afterScore OR (r.score=$afterScore AND r.doc_id>$afterId))"
                    : " WHERE (r.score,r.doc_id)>($afterScore,$afterId)";
            string prefix = _prefix;
            if (tryRecent)
            {
                string after = _hasCursor
                    ? " AND (m.received_utc < $afterUtc OR (m.received_utc=$afterUtc AND m.doc_id>$afterId))" : "";
                string membership = _recentTextMembership ?? @"EXISTS
 (SELECT 1 FROM attachments a WHERE a.doc_id=r.doc_id AND a.is_inline=0 AND instr(a.filename_lower,$filename)>0)";
                prefix = @"WITH recent AS MATERIALIZED (SELECT m.doc_id,m.received_utc FROM emails m INDEXED BY emails_date
 WHERE " + _recentFilters + after + @" ORDER BY m.received_utc DESC,m.doc_id LIMIT " + RecentCandidateLimit + ")," +
                    (_recentTextMembership == null ? "" :
                        "recent_bounds AS MATERIALIZED (SELECT min(doc_id) AS lo,max(doc_id) AS hi FROM recent),") +
                    "ranked AS (SELECT r.doc_id,r.received_utc AS score FROM recent r WHERE " + membership + ") ";
            }
            string order = " ORDER BY r.score " + (newest ? "DESC" : "ASC") + ",r.doc_id";
            // Sort keys alone. Fetch large bodies only for the selected 200 candidate IDs.
            string sql = prefix + ", page AS MATERIALIZED (SELECT r.doc_id,r.score FROM ranked r" +
                cursor + order + " LIMIT 200)" + @" SELECT r.doc_id,r.score,m.store_id,m.entry_id,m.subject,m.body_top," +
                (_quoted ? "m.body_quoted" : "''") + @" FROM page r JOIN emails m ON m.doc_id=r.doc_id" + order;
            var parameters = tryRecent && _recentTextMembership == null
                ? _args.Where(a => a.Item1 != "$trigram").ToArray() : _args.ToArray();
            var command = MailIndexRepository.Command(_tx, sql, parameters);
            if (_hasCursor)
            {
                if (tryRecent) command.Parameters.AddWithValue("$afterUtc", _timeKey);
                else command.Parameters.AddWithValue("$afterScore", _order == MailSortOrder.Relevance ? (object)_score : _timeKey);
                command.Parameters.AddWithValue("$afterId", _id);
            }
            return command;
        }

        internal IReadOnlyList<string> ExplainFirstPageQueryPlan()
        {
            if (_hasCursor) throw new InvalidOperationException("The search has already read a page.");
            using var command = CreatePageCommand(_recentFilters != null);
            command.CommandText = "EXPLAIN QUERY PLAN " + command.CommandText;
            using var reader = command.ExecuteReader();
            var plan = new List<string>();
            while (reader.Read()) plan.Add(reader.GetString(3));
            return plan;
        }

        private string PendingLocationProjection(string docId)
        {
            if (!_hasPendingLocations.HasValue)
            {
                using var feature = MailIndexRepository.Command(_tx,
                    "SELECT EXISTS(SELECT 1 FROM sqlite_master WHERE type='table' AND name='mail_location_pending')");
                _hasPendingLocations = (long)feature.ExecuteScalar()! == 1;
            }
            return _hasPendingLocations.Value ? "EXISTS(SELECT 1 FROM mail_location_pending u WHERE u.doc_id=" + docId + ")" : "0";
        }

        private void PopulateCards(List<MailSearchResult> page, CancellationToken cancellation)
        {
            if (page.Count == 0) return;
            string locationProjection = PendingLocationProjection("s.doc_id");
            for (int offset = 0; offset < page.Count; offset += 200)
            {
                var items = page.Skip(offset).Take(200).ToDictionary(item => item.DocId);
                // IDs originate exclusively from the confirmed rows of this snapshot.
                var ids = string.Join(",", items.Keys.Select(id => id.ToString(System.Globalization.CultureInfo.InvariantCulture)));
                using var command = MailIndexRepository.Command(_tx, $@"WITH selected AS
 (SELECT doc_id,received_utc,folder_path FROM emails WHERE doc_id IN ({ids}))
 SELECT s.doc_id,s.received_utc,s.folder_path,p.display_name,p.smtp_address,NULL AS filename,
        {locationProjection}
 FROM selected s LEFT JOIN email_people p ON p.doc_id=s.doc_id AND p.role='FROM'
 UNION ALL SELECT a.doc_id,0,'',NULL,NULL,a.filename,0 FROM attachments a
 JOIN selected s ON s.doc_id=a.doc_id WHERE a.is_inline=0 ORDER BY 1,5,4,6");
                using var reader = command.ExecuteReader();
                var attachments = new Dictionary<long,List<string>>();
                while (reader.Read())
                {
                    cancellation.ThrowIfCancellationRequested();
                    var item = items[reader.GetInt64(0)];
                    if (reader.IsDBNull(5))
                    {
                        item.ReceivedUtc = reader.GetInt64(1);
                        item.FolderPath = reader.GetString(2);
                        item.LocationPending = reader.GetBoolean(6);
                        if (!reader.IsDBNull(3))
                        {
                            item.SenderDisplayName = reader.GetString(3);
                            item.SenderSmtp = reader.GetString(4);
                        }
                    }
                    else
                    {
                        if (!attachments.TryGetValue(item.DocId, out var names))
                            attachments[item.DocId] = names = new List<string>();
                        names.Add(reader.GetString(5));
                        item.AttachmentNames = names;
                    }
                }
            }
        }

        private IReadOnlyList<MailSearchHit> ConfirmText(SqliteDataReader reader, string subject, ref string body, out bool fromQuote,
            int quotedColumn = 6)
        {
            fromQuote = false;
            var hits = _query.Confirm(subject, body);
            if (!_query.IsEmpty && hits.Count == 0 && _quoted)
            {
                body = reader.GetString(quotedColumn);
                hits = _query.Confirm("", body);
                fromQuote = hits.Count > 0;
            }
            return hits;
        }

        private MailSearchResult? Confirm(SqliteDataReader reader)
        {
            string subject = reader.GetString(4);
            string body = reader.GetString(5);
            var hits = ConfirmText(reader, subject, ref body, out bool fromQuote);
            if (!_query.IsEmpty && hits.Count == 0) return null;

            string reason = _filename ? "附件檔名" : "欄位條件";
            int start = 0;
            int length = Math.Min(160, body.Length);
            if (hits.Count != 0)
            {
                var hit = hits[0];
                bool title = hit.Field == MailSearchField.Subject;
                reason = fromQuote ? "命中引文" : title ? "主旨精準" : "主文精準";
                if (title)
                {
                    body = subject;
                    foreach (var titleHit in hits)
                    {
                        if (_modelKeys.Count == 0 || titleHit.Field != MailSearchField.Subject) break;
                        var folded = MailTextTokenizer.Fold(subject.Substring(titleHit.Start, titleHit.Length));
                        var key = new string(folded.Where(c => c != '-' && c != '_' && c != '.' && c != '/' && c != ' ').ToArray());
                        if (_modelKeys.Contains(key)) { hit = titleHit; reason = "主旨型號"; break; }
                    }
                }
                start = Math.Max(0, hit.Start - 80);
                length = Math.Min(body.Length - start, hit.Start - start + hit.Length + 80);
            }
            if (start > 0 && char.IsSurrogatePair(body, start - 1)) { start--; length++; }
            if (start + length < body.Length && length > 0 && char.IsSurrogatePair(body, start + length - 1)) length++;
            return new MailSearchResult(_id, reader.GetString(2), reader.GetString(3), subject, _score,
                reason, fromQuote, hits, body.Substring(start, length), start, hits.Count == 0 ? MailSearchField.Body : hits[0].Field);
        }

        internal SqliteTransaction Transaction => _tx;

        public void TrimReadCache()
        {
            using var command = _tx.Connection!.CreateCommand();
            command.Transaction = _tx;
            command.CommandText = "PRAGMA shrink_memory";
            command.ExecuteNonQuery();
        }

        public void Dispose() => _tx.Dispose();
    }
}
