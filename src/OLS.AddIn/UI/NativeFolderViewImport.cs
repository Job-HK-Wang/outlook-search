using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Threading;
using OLS.Storage;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OLS.AddIn
{
    internal sealed partial class NativeFolderView
    {
        // Raise this only after the Exchange/OST and PST capacity checks pass.
        internal const int CentralImportLimit = 50;
        internal const int CentralCandidateLimit = 150;
        private const int MaxPreflightReads = 3;
        private const int FollowupBudgetMs = 2500;
        private const long DateBucketSpan = 90L * 24 * 60 * 60;

        private sealed class ImportClause
        {
            internal string Predicate, Window;
            internal readonly HashSet<string> Entries = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        }

        private sealed class ImportProof
        {
            internal object Revision;
            internal long CriteriaVersion, RevocationEpoch;
            internal CentralFilterMatch[] Candidates;
            internal HashSet<string> Entries;
        }

        private ImportProof importProof;

        internal async Task<int> ImportOlsMatches(string store, string folderId, CentralFilterMatch[] matches,
            Func<bool> currentRequest, Action<string> report, Action<int> recordPreflight, Action showApplying,
            CentralImportTiming timing, long criteriaVersion, long revocationEpoch,
            Func<int, Task<CentralFilterMatch[]>> supplement, Func<Task<bool>> verifyPolicy)
        {
            timing.BatchVerification = PaneTiming.BatchViewVerificationEnabled();
            var before = CurrentSnapshot();
            if (before == null || before.Store != store || before.Folder != folderId || !currentRequest()) return 0;
            if (shared(before.Store, before.Folder, before.View))
            {
                report("另一個 Outlook 視窗正在使用此檢視。");
                return 0;
            }

            ReleaseDepartedOlsFilter(before);
            var revision = olsFilter;
            if (revision == null && journal != null && BareFilter(before.Filter).Length != 0)
            {
                ViewFilterJournal.Entry[] entries = null;
                if (!UpdateJournal(() => entries = journal.Entries()))
                {
                    timing.StopReason = "journal_unavailable";
                    report("無法核對中央清單的原始篩選，請稍後再試。");
                    return 0;
                }
                if (HasForeignJournalFilter(entries, before.Store, before.Folder, before.View, before.Filter))
                {
                    RecoveryPending = true;
                    timing.StopReason = "foreign_view_filter";
                    report("目前檢視仍帶有其他資料夾的 OLS 篩選。請回原資料夾還原清單，再試一次。");
                    return 0;
                }
            }
            timing.FirstApply = revision == null;
            string original = revision?.Original.Filter ?? before.Filter;
            bool Current() => currentRequest() && ReferenceEquals(olsFilter, revision);
            long started = Stopwatch.GetTimestamp();
            bool CanProbe() => timing.PreflightReads < MaxPreflightReads &&
                (timing.PreflightReads == 0 || ElapsedImportMilliseconds(started) < FollowupBudgetMs) && Current();

            HashSet<string> ReadView(ISet<string> expected, CentralReadTiming phases, Snapshot applied)
            {
                HashSet<string> found = null;
                Inspect((observed, view) =>
                {
                    if (applied == null || !applied.MatchesFilter(observed)) return;
                    Outlook.Table table = null;
                    try
                    {
                        long lookup = Stopwatch.GetTimestamp();
                        try { table = view.GetTable(); }
                        finally { phases.TableMs += ElapsedImportMilliseconds(lookup); }
                        found = table == null ? null : ReadImportEntries(table, expected, phases,
                            namedFirst: !timing.BatchVerification);
                    }
                    finally { MailExtractor.Release(table); }
                }, false);
                return found;
            }

            var prior = importProof;
            importProof = null;
            bool suspectOwnedView = false;
            if (prior != null && revision != null && !revision.Single && ReferenceEquals(prior.Revision, revision) &&
                prior.CriteriaVersion == criteriaVersion && prior.RevocationEpoch == revocationEpoch &&
                SameCandidatePrefix(prior.Candidates, matches) && Current())
            {
                // There is no native write on this path. A fresh read of the owned, live view
                // still checks every EntryID against the earlier proof.
                timing.PreflightReads++;
                long probeStarted = Stopwatch.GetTimestamp();
                HashSet<string> observed;
                try { observed = ReadView(prior.Entries, timing.Preflight, revision.Applied); }
                catch (COMException error) when (!MailExtractor.Denied(error.HResult)) { observed = null; }
                finally { timing.PreflightMs += ElapsedImportMilliseconds(probeStarted); }
                if (Current() && observed != null && prior.Entries.SetEquals(observed))
                {
                    if (!await verifyPolicy() || !Current()) return 0;
                    timing.Reused = true;
                    timing.Skipped = matches.Length - observed.Count;
                    importProof = prior;
                    recordPreflight(observed.Count);
                    return observed.Count;
                }
                suspectOwnedView = true;
            }

            Outlook.MAPIFolder folder = null;
            try
            {
                folder = explorer.CurrentFolder;
                if (folder == null || folder.StoreID != store || folder.EntryID != folderId) return 0;
                var known = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var proven = new List<ImportClause>();
                var candidateOrder = new List<string>();
                int examined = 0;
                var culture = CultureInfo.CurrentCulture;

                void Accept(ImportClause[] clauses)
                {
                    if (clauses.Length == 0 || !CanProbe()) return;
                    var expected = EntriesOf(clauses);
                    timing.PreflightReads++;
                    long lookupStarted = Stopwatch.GetTimestamp();
                    Outlook.Table table = null;
                    HashSet<string> present = null;
                    try
                    {
                        long lookup = Stopwatch.GetTimestamp();
                        try { table = folder.GetTable(DaslPrefix + ComposeOlsFilter(original, Union(clauses))); }
                        finally { timing.Preflight.TableMs += ElapsedImportMilliseconds(lookup); }
                        if (table != null) present = ReadImportEntries(table, expected, timing.Preflight);
                    }
                    catch (COMException error) when (!MailExtractor.Denied(error.HResult)) { }
                    finally
                    {
                        MailExtractor.Release(table);
                        timing.PreflightMs += ElapsedImportMilliseconds(lookupStarted);
                    }
                    if (!Current() || present == null) return;
                    foreach (var clause in clauses)
                    {
                        clause.Entries.IntersectWith(present);
                        if (clause.Entries.Count > 0) proven.Add(clause);
                    }
                    known.UnionWith(present);
                }

                CentralFilterMatch[] Eligible(IEnumerable<CentralFilterMatch> items)
                {
                    var result = items.Where(match => match != null && match.StoreId == store && !match.LocationPending &&
                        !string.IsNullOrWhiteSpace(match.EntryId) && !string.IsNullOrEmpty(BuildImportPredicate(match, culture))).ToArray();
                    candidateOrder.AddRange(result.Select(match => match.EntryId));
                    return result;
                }

                var initial = matches.Take(CentralImportLimit).ToArray();
                examined += initial.Length;
                var candidates = Eligible(initial);
                var date = BuildImportClauses(candidates, culture, dated: true);
                timing.DatePruned = date != null && date.Length != 0;
                Accept(date ?? BuildImportClauses(candidates, culture, dated: false));
                if (timing.DatePruned && candidates.Any(candidate => !known.Contains(candidate.EntryId)) && CanProbe())
                {
                    await Dispatcher.Yield(DispatcherPriority.Background);
                    if (CanProbe())
                    {
                        timing.DateFallback = true;
                        // Retain date-qualified proof already obtained. Only read missing
                        // identity groups without the date constraint, including known IDs
                        // sharing that identity so an unrelated provider row still fails.
                        var missing = MissingIdentityClauses(candidates, known, culture);
                        Accept(missing);
                    }
                }

                if (known.Count < CentralImportLimit && supplement != null && CanProbe())
                {
                    await Dispatcher.Yield(DispatcherPriority.Background);
                    if (CanProbe())
                    {
                        timing.Supplemented = true;
                        int remaining = Math.Max(1, FollowupBudgetMs - (int)ElapsedImportMilliseconds(started));
                        var extended = await supplement(remaining);
                        if (extended != null && extended.Length > initial.Length &&
                            SameCandidatePrefix(initial, extended.Take(initial.Length).ToArray()) && CanProbe())
                        {
                            var extras = extended.Skip(initial.Length).Take(CentralCandidateLimit - initial.Length).ToArray();
                            examined += extras.Length;
                            var extraCandidates = Eligible(extras);
                            Accept(BuildImportClauses(extraCandidates, culture, dated: true) ??
                                BuildImportClauses(extraCandidates, culture, dated: false));
                        }
                    }
                }

                var selected = SelectVerified(proven, candidateOrder);
                var selectedEntries = EntriesOf(selected);
                timing.Skipped = Math.Max(0, examined - known.Count);
                if (Current()) recordPreflight(selectedEntries.Count);
                if (!Current() || selectedEntries.Count == 0)
                {
                    if (Current())
                    {
                        if (!suspectOwnedView || RestoreOlsFilter(report))
                            report("目前檢視沒有可確認的 OLS 搜尋結果。");
                    }
                    return 0;
                }

                HashSet<string> visible = null;
                bool VerifyAppliedView()
                {
                    if (!currentRequest()) return false;
                    timing.VerifyReads++;
                    long verifying = Stopwatch.GetTimestamp();
                    try
                    {
                        visible = ReadView(selectedEntries, timing.Verify, olsFilter?.Applied);
                        return visible != null && visible.Count > 0;
                    }
                    finally { timing.VerifyMs += ElapsedImportMilliseconds(verifying); }
                }

                if (!await verifyPolicy()) return 0;
                showApplying();
                if (!Current())
                {
                    if (timing.StopReason == null) timing.StopReason = "view_ownership_changed";
                    return 0;
                }
                long applyingStarted = Stopwatch.GetTimestamp();
                try
                {
                    if (!ApplyOlsFilter(Union(selected), before, false, report, currentRequest, VerifyAppliedView)) return 0;
                    timing.Skipped += selectedEntries.Count - visible.Count;
                    if (!timing.Supplemented && selectedEntries.SetEquals(visible))
                        importProof = new ImportProof
                        {
                            Revision = olsFilter, CriteriaVersion = criteriaVersion, RevocationEpoch = revocationEpoch,
                            Candidates = initial, Entries = visible
                        };
                    return visible.Count;
                }
                finally { timing.ApplyMs = Math.Max(0, ElapsedImportMilliseconds(applyingStarted) - timing.VerifyMs); }
            }
            catch (COMException error) when (!MailExtractor.Denied(error.HResult))
            {
                error.Data["OlsOutlookOperation"] = "TableView.ImportOlsFilter";
                throw;
            }
            finally { MailExtractor.Release(folder); }
        }

        internal static bool SameCandidatePrefix(CentralFilterMatch[] first, CentralFilterMatch[] current)
        {
            if (first.Length != current.Length) return false;
            for (int index = 0; index < first.Length; index++)
            {
                var left = first[index];
                var right = current[index];
                if (left == null || right == null)
                {
                    if (left != right) return false;
                    continue;
                }
                if (left.StoreId != right.StoreId || left.EntryId != right.EntryId ||
                    left.InternetMessageId != right.InternetMessageId || left.ReceivedUtc != right.ReceivedUtc ||
                    left.LocationPending != right.LocationPending || left.Subject != right.Subject) return false;
            }
            return true;
        }

        private static ImportClause[] SelectVerified(List<ImportClause> verified, List<string> order)
        {
            var rank = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < order.Count; index++)
                if (!rank.ContainsKey(order[index])) rank.Add(order[index], index);
            var chosen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var selected = new List<ImportClause>();
            foreach (var clause in verified.OrderBy(clause => clause.Entries.Min(id => rank[id])))
            {
                int added = clause.Entries.Count(id => !chosen.Contains(id));
                if (added == 0 || chosen.Count + added > CentralImportLimit) continue;
                selected.Add(clause);
                chosen.UnionWith(clause.Entries);
            }
            return selected.ToArray();
        }

        private static HashSet<string> EntriesOf(IEnumerable<ImportClause> clauses) =>
            new HashSet<string>(clauses.SelectMany(clause => clause.Entries), StringComparer.OrdinalIgnoreCase);

        internal static string BuildImportDatePredicate(CentralFilterMatch[] matches, CultureInfo culture)
        {
            if (matches.Length == 0) return null;
            var clauses = BuildImportClauses(matches, culture, dated: true);
            return clauses == null ? null : Union(clauses);
        }

        private static ImportClause[] MissingIdentityClauses(CentralFilterMatch[] candidates, ISet<string> known,
            CultureInfo culture) => BuildImportClauses(candidates, culture, dated: false)
                .Where(clause => clause.Entries.Any(id => !known.Contains(id))).ToArray();

        internal static string BuildMissingIdentityPredicate(CentralFilterMatch[] candidates, ISet<string> known,
            CultureInfo culture) => Union(MissingIdentityClauses(candidates, known, culture));

        private static ImportClause[] BuildImportClauses(CentralFilterMatch[] matches, CultureInfo culture, bool dated)
        {
            if (!dated) return BuildWindow(matches, null, culture);
            if (matches.Length == 0) return Array.Empty<ImportClause>();
            if (matches.Any(match => match == null ||
                match.ReceivedUtc < -2208988800L || match.ReceivedUtc >= 253370764800L)) return null;

            var ordered = matches.OrderBy(match => match.ReceivedUtc).ToArray();
            var cuts = new List<int> { 0, ordered.Length };
            if (ordered[ordered.Length - 1].ReceivedUtc - ordered[0].ReceivedUtc > DateBucketSpan)
            {
                cuts.AddRange(Enumerable.Range(1, ordered.Length - 1)
                    .Where(i => ordered[i].ReceivedUtc != ordered[i - 1].ReceivedUtc)
                    .OrderByDescending(i => ordered[i].ReceivedUtc - ordered[i - 1].ReceivedUtc)
                    .ThenBy(i => i).Take(2));
                cuts.Sort();
            }

            var parts = new List<ImportClause>(ordered.Length);
            for (int i = 0; i < cuts.Count - 1; i++)
            {
                int first = cuts[i], last = cuts[i + 1] - 1;
                var window = DaslFilterBuilder.BuildReceivedWindow(
                    DateTimeOffset.FromUnixTimeSeconds(ordered[first].ReceivedUtc).UtcDateTime,
                    DateTimeOffset.FromUnixTimeSeconds(ordered[last].ReceivedUtc).UtcDateTime, culture);
                if (window == null) return null;
                var group = BuildWindow(ordered.Skip(first).Take(last - first + 1), window, culture);
                if (group == null) return null;
                parts.AddRange(group);
            }
            return parts.ToArray();
        }

        private static ImportClause[] BuildWindow(IEnumerable<CentralFilterMatch> matches, string window, CultureInfo culture)
        {
            var clauses = new Dictionary<string, ImportClause>(StringComparer.Ordinal);
            foreach (var match in matches)
            {
                string predicate = BuildImportPredicate(match, culture);
                if (string.IsNullOrEmpty(predicate)) return null;
                if (!clauses.TryGetValue(predicate, out var clause))
                    clauses.Add(predicate, clause = new ImportClause { Predicate = predicate, Window = window });
                clause.Entries.Add(match.EntryId);
            }
            return clauses.Values.ToArray();
        }

        private static double ElapsedImportMilliseconds(long started) =>
            (Stopwatch.GetTimestamp() - started) * 1000d / Stopwatch.Frequency;

        private static string BuildImportPredicate(CentralFilterMatch match, CultureInfo culture)
        {
            if (!string.IsNullOrWhiteSpace(match.InternetMessageId))
                return DaslFilterBuilder.BuildSingleMailFilter(match.InternetMessageId, null, null, culture);
            if (match.ReceivedUtc < -2208988800L || match.ReceivedUtc >= 253370764800L) return null;
            return BuildDatedSubjectFilter(
                DateTimeOffset.FromUnixTimeSeconds(match.ReceivedUtc).UtcDateTime, match.Subject, culture);
        }

        private static string Union(IEnumerable<ImportClause> items) =>
            string.Join(" OR ", items.GroupBy(item => item.Window, StringComparer.Ordinal).Select(group => "(" +
                ComposeOlsFilter(group.Key, string.Join(" OR ", group.Select(item => "(" + item.Predicate + ")"))) + ")"));

        private static HashSet<string> ReadImportEntries(Outlook.Table table, ISet<string> expected,
            CentralReadTiming timing,bool namedFirst = false)
        {
            if (namedFirst)
            {
                try { return ReadNamedImportEntries(table,expected,timing); }
                catch (COMException error) when (!MailExtractor.Denied(error.HResult)) { table.MoveToStart(); }
            }
            Outlook.Columns columns = null;
            Outlook.Column entry = null;
            int columnCount = 0;
            bool defaultProjection = false;
            long started = Stopwatch.GetTimestamp();
            try
            {
                columns = table.Columns;
                columnCount = columns.Count;
                if (columnCount > 0)
                {
                    entry = columns[1];
                    defaultProjection = string.Equals(entry.Name, "EntryID", StringComparison.OrdinalIgnoreCase);
                }
            }
            catch (COMException error) when (!MailExtractor.Denied(error.HResult)) { }
            finally
            {
                timing.ColumnsMs += ElapsedImportMilliseconds(started);
                MailExtractor.Release(entry);
                MailExtractor.Release(columns);
            }

            if (table.EndOfTable) return new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (defaultProjection)
            {
                started = Stopwatch.GetTimestamp();
                Array rows = null;
                try { rows = table.GetArray(expected.Count + 1) as Array; }
                catch (COMException error) when (!MailExtractor.Denied(error.HResult)) { }
                finally { timing.ArrayMs += ElapsedImportMilliseconds(started); }
                // Outlook documents GetArray as [column, row]. Use the named read
                // for a provider whose returned shape cannot be verified.
                if (rows != null && rows.Rank == 2 && rows.GetLength(0) == columnCount)
                {
                    if (!table.EndOfTable) return null;
                    started = Stopwatch.GetTimestamp();
                    try { return ValidateImportEntryRows(rows, expected, columnCount); }
                    finally { timing.EntryCheckMs += ElapsedImportMilliseconds(started); }
                }
                table.MoveToStart();
            }

            return ReadNamedImportEntries(table,expected,timing);
        }

        private static HashSet<string> ReadNamedImportEntries(Outlook.Table table,ISet<string> expected,CentralReadTiming timing)
        {
            long started = Stopwatch.GetTimestamp();
            try
            {
                var hits = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                bool first = true;
                while (true)
                {
                    Outlook.Row row = null;
                    string id = null;
                    bool end;
                    long reading = Stopwatch.GetTimestamp();
                    try
                    {
                        end = table.EndOfTable;
                        if (!end)
                        {
                            row = table.GetNextRow();
                            id = row?["EntryID"] as string;
                        }
                    }
                    finally
                    {
                        double elapsed = ElapsedImportMilliseconds(reading);
                        if (first) timing.FirstReadMs += elapsed;
                        else timing.RemainingReadMs += elapsed;
                        MailExtractor.Release(row);
                    }
                    first = false;
                    if (end) return hits;
                    long checking = Stopwatch.GetTimestamp();
                    try
                    {
                        if (id == null || !expected.Contains(id) || !hits.Add(id)) return null;
                    }
                    finally { timing.EntryCheckMs += ElapsedImportMilliseconds(checking); }
                    // The extra row detects a provider returning more than the allowed identities.
                    if (hits.Count > expected.Count) return null;
                }
            }
            finally { timing.NamedReadMs += ElapsedImportMilliseconds(started); }
        }
        internal static HashSet<string> ValidateImportEntries(Array rows, ISet<string> expected) =>
            ValidateImportEntryRows(rows, expected, 1);

        internal static HashSet<string> ValidateImportEntryRows(Array rows, ISet<string> expected, int columnCount)
        {
            if (rows == null || columnCount < 1 ||
                (rows.Rank == 2 ? rows.GetLength(0) != columnCount : rows.Rank != 1 || columnCount != 1)) return null;
            int count = rows.Length / columnCount;
            if (count > expected.Count) return null;
            var hits = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (rows.Rank == 1)
            {
                foreach (object cell in rows)
                    if (!(cell is string id) || !expected.Contains(id) || !hits.Add(id)) return null;
            }
            else
            {
                for (int row = rows.GetLowerBound(1); row <= rows.GetUpperBound(1); row++)
                    if (!(rows.GetValue(rows.GetLowerBound(0), row) is string id) || !expected.Contains(id) || !hits.Add(id))
                        return null;
            }
            return hits;
        }
    }
}
