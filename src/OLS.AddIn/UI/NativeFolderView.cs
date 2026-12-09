using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Security.Cryptography;
using System.Threading.Tasks;
using System.Windows.Threading;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OLS.AddIn
{
    internal sealed partial class NativeFolderView
    {
        private readonly Outlook.Explorer explorer;
        private readonly Func<string, string, string, bool> shared;
        private readonly Action<string> status;
        private readonly ViewFilterJournal journal;
        private readonly Action<Exception> diagnostic;
        private Snapshot undo;
        private bool applying;
        private OlsFilterState olsFilter;
        private long menuSample;
        private (bool CanClear, bool CanRestore) menuActions;

        private sealed class Snapshot
        {
            internal string Store, Folder, View, Filter, Xml;
            internal bool SameView(Snapshot other) =>
                other != null && Store == other.Store && Folder == other.Folder &&
                string.Equals(View, other.View, StringComparison.OrdinalIgnoreCase);
            internal bool Matches(Snapshot other) => SameView(other) && Filter == other.Filter && Xml == other.Xml;
            internal bool MatchesFilter(Snapshot other) => SameView(other) && BareFilter(Filter) == BareFilter(other.Filter);
        }

        private sealed class OlsFilterState
        {
            internal readonly Snapshot Original, Applied, Manual;
            internal readonly bool Single;

            internal OlsFilterState(Snapshot original, Snapshot applied, bool single, Snapshot manual)
            {
                Original = original;
                Applied = applied;
                Single = single;
                Manual = manual;
            }
        }

        internal bool HasOlsFilter => olsFilter != null;
        internal bool HasOlsSingleFilter => olsFilter?.Single == true;
        internal bool HasOlsManualFilter => olsFilter?.Manual != null;
        internal object OlsFilterRevision => olsFilter;
        internal bool ApplyingOlsFilter { get; private set; }
        internal bool RecoveryPending { get; private set; }
        internal void MarkRecoveryPending() => RecoveryPending = true;
        internal bool OwnsRecoveryEntry(ViewFilterJournal.Entry entry) =>
            olsFilter != null && entry.SameView(olsFilter.Applied.Store,olsFilter.Applied.Folder,olsFilter.Applied.View);

        internal NativeFolderView(Outlook.Explorer explorer, Func<string, string, string, bool> shared, Action<string> status,
            ViewFilterJournal journal = null, Action<Exception> diagnostic = null)
        {
            this.explorer = explorer;
            this.shared = shared;
            this.status = status;
            this.journal = journal;
            this.diagnostic = diagnostic;
        }

        private Snapshot Read(Outlook.MAPIFolder folder, Outlook.TableView view, bool withXml) =>
            new Snapshot { Store = folder.StoreID, Folder = folder.EntryID, View = view.Name, Filter = view.Filter ?? "", Xml = withXml ? view.XML : null };

        internal void Invalidate() { undo = null; savedFilter = null; menuSample = 0; }
        internal void OnViewSwitch()
        {
            menuSample = 0;
            if (ApplyingOlsFilter) return;
            DiscardStaleOlsFilter();
            if (!applying && !HasOlsFilter && undo != null) Inspect((current, view) =>
            {
                if (!undo.Matches(current)) Invalidate();
            });
        }

        private void Inspect(Action<Snapshot, Outlook.TableView> inspect, bool withXml = true)
        {
            Outlook.MAPIFolder folder = null;
            object view = null;
            try
            {
                folder = explorer.CurrentFolder;
                view = explorer.CurrentView;
                if (folder != null && view is Outlook.TableView table) inspect(Read(folder, table, withXml), table);
            }
            finally { MailExtractor.Release(view); MailExtractor.Release(folder); }
        }

        private Snapshot CurrentSnapshot()
        {
            Snapshot current = null;
            Inspect((snapshot, _) => current = snapshot, false);
            return current;
        }

        private void DiscardStaleOlsFilter(Snapshot current)
        {
            // If Outlook has already left this view, retain the snapshot for a later
            // retry. Never use a snapshot to write into a different view.
            if (olsFilter != null && olsFilter.Applied.SameView(current) && !olsFilter.Applied.MatchesFilter(current))
            {
                olsFilter = null;
                ForgetJournal(current);
            }
        }

        internal void DiscardStaleOlsFilter()
        {
            if (!ApplyingOlsFilter && HasOlsFilter) DiscardStaleOlsFilter(CurrentSnapshot());
        }

        internal bool OlsViewMatches(NativeFolderView other)
        {
            var applied = olsFilter?.Applied;
            return applied != null && other != null && other.Uses(applied.Store, applied.Folder, applied.View);
        }

        internal void AbandonOlsFilterOwnership()
        {
            if (ApplyingOlsFilter) return;
            olsFilter = null;
            importProof = null;
            menuSample = 0;
        }

        private void ReleaseDepartedOlsFilter(Snapshot current)
        {
            if (current == null || ApplyingOlsFilter) return;
            if (olsFilter != null && !olsFilter.Applied.SameView(current)) AbandonOlsFilterOwnership();
            else DiscardStaleOlsFilter(current);
        }

        private const string DaslPrefix = "@SQL=";

        internal static string BareFilter(string filter)
        {
            string value = filter?.Trim() ?? "";
            return value.StartsWith(DaslPrefix, StringComparison.OrdinalIgnoreCase)
                ? value.Substring(DaslPrefix.Length).TrimStart()
                : value;
        }

        internal static string ComposeOlsFilter(string originalFilter, string predicate)
        {
            string original = BareFilter(originalFilter);
            string added = BareFilter(predicate);
            if (original.Length == 0) return added;
            return added.Length == 0 ? original : "(" + original + ") AND (" + added + ")";
        }

        private static bool MatchesRequestedFilter(Snapshot before, Snapshot readback, string filter) =>
            before.SameView(readback) && BareFilter(readback.Filter) == BareFilter(filter);

        private bool SetOlsFilter(Snapshot before, Outlook.TableView view, string filter, Action<Snapshot> remember,
            string operation = "TableView.Apply.OlsFilter")
        {
            try
            {
                view.Filter = filter;
                var assigned = new Snapshot { Store = before.Store, Folder = before.Folder, View = view.Name,
                    Filter = view.Filter ?? "" };
                if (!MatchesRequestedFilter(before, assigned, filter)) return false;
                remember(assigned);
                view.Apply();
                var applied = CurrentSnapshot();
                if (!MatchesRequestedFilter(before, applied, filter)) return false;
                remember(applied);
                return true;
            }
            catch (COMException error)
            {
                error.Data["OlsOutlookOperation"] = operation;
                if (MailExtractor.Denied(error.HResult)) throw;
                diagnostic?.Invoke(error);
                try
                {
                    var partial = CurrentSnapshot();
                    if (MatchesRequestedFilter(before, partial, filter))
                        remember(partial);
                }
                catch (COMException readError) when (!MailExtractor.Denied(readError.HResult)) { }
                return false;
            }
        }

        internal bool ApplyOlsFilter(string predicate, Action<string> report) =>
            ApplyOlsFilter(predicate, null, false, report, () => true);

        private bool ApplyOlsFilter(string predicate, Snapshot expected, bool single, Action<string> report,
            Func<bool> currentRequest, Func<bool> verify = null)
        {
            if (ApplyingOlsFilter || BareFilter(predicate).Length == 0 || !currentRequest()) return false;
            bool changed = false;
            string message = "目前檢視無法套用中央篩選。";
            Inspect((current, view) =>
            {
                if (expected != null && !expected.MatchesFilter(current)) return;
                DiscardStaleOlsFilter(current);
                var previous = olsFilter;
                if (previous != null && !previous.Applied.MatchesFilter(current))
                {
                    message = "請先回到先前的檢視並還原清單。";
                    return;
                }
                if (shared(current.Store, current.Folder, current.View))
                {
                    message = "另一個 Outlook 視窗正在使用此檢視。";
                    return;
                }
                if (!currentRequest()) return;

                var original = previous?.Original ?? current;
                string filter = ComposeOlsFilter(original.Filter, predicate);
                if (BareFilter(current.Filter) == filter)
                {
                    if (verify?.Invoke() != false)
                    {
                        if (previous != null) olsFilter = new OlsFilterState(original, current, single,
                            single ? previous.Manual : current);
                        changed = true;
                        message = "中央清單已符合此篩選。";
                    }
                    return;
                }

                if (!RememberJournal(original, current.Filter, filter, newOwner: previous == null))
                {
                    message = "無法記錄復原資訊，中央篩選未變更。";
                    return;
                }

                ApplyingOlsFilter = true;
                menuSample = 0;
                try
                {
                    changed = SetOlsFilter(current, view, filter,
                        applied => olsFilter = new OlsFilterState(original, applied, single,
                            single ? previous?.Manual : applied));
                    if (changed && verify != null)
                    {
                        try { changed = verify(); }
                        catch (COMException error) when (!MailExtractor.Denied(error.HResult))
                        {
                            error.Data["OlsOutlookOperation"] = "TableView.GetTable.OlsVerify";
                            diagnostic?.Invoke(error);
                            changed = false;
                        }
                    }
                    if (changed)
                    {
                        RememberJournal(original, olsFilter.Applied.Filter, null);
                        message = "已套用中央篩選。";
                        return;
                    }
                    var written = olsFilter;
                    var visible = CurrentSnapshot();
                    if (current.MatchesFilter(visible))
                    {
                        olsFilter = previous;
                        CommitRollbackJournal(current, previous);
                    }
                    else if (written != null && written != previous && written.Applied.MatchesFilter(visible) &&
                        !shared(current.Store, current.Folder, current.View) &&
                        RememberJournal(original, visible.Filter, current.Filter))
                    {
                        var rollbackSingle = previous?.Single == true;
                        bool rolledBack = SetOlsFilter(visible, view, current.Filter, restored =>
                            olsFilter = new OlsFilterState(original, restored, rollbackSingle,
                                rollbackSingle ? previous.Manual : previous != null ? restored : null), "TableView.Apply.OlsRollback");
                        if (rolledBack)
                        {
                            if (previous == null) olsFilter = null;
                            CommitRollbackJournal(current, previous);
                        }
                    }
                    if (olsFilter != previous) message = "無法確認中央篩選，請使用「還原清單」。";
                }
                finally { ApplyingOlsFilter = false; }
            }, false);
            report?.Invoke(message);
            return changed;
        }

        internal bool RestoreOlsFilter(Action<string> report = null, bool allowSharedRollback = false, bool allLayers = false)
        {
            if (!HasOlsFilter) return true;
            if (ApplyingOlsFilter) return false;
            bool restored = false;
            string message = "請回到套用篩選的 Outlook 檢視，再還原清單。";
            Inspect((current, view) =>
            {
                var state = olsFilter;
                if (!state.Applied.SameView(current)) return;
                if (!state.Applied.MatchesFilter(current))
                {
                    olsFilter = null;
                    ForgetJournal(current);
                    restored = true;
                    message = "檢視條件已變更，已保留目前清單。";
                    return;
                }
                if (!allowSharedRollback && shared(current.Store, current.Folder, current.View))
                {
                    message = "另一個 Outlook 視窗正在使用此檢視。";
                    return;
                }
                // An explicit owner rollback can also undo a filter that a newly
                // opened Explorer already inherited from this view.
                bool resumeManual = !allLayers && state.Single && state.Manual != null;
                string target = resumeManual ? state.Manual.Filter : state.Original.Filter;
                if (!RememberJournal(state.Original, current.Filter, target))
                {
                    message = "無法記錄復原資訊，請再試一次。";
                    return;
                }
                ApplyingOlsFilter = true;
                menuSample = 0;
                try
                {
                    restored = SetOlsFilter(current, view, target,
                        applied => olsFilter = new OlsFilterState(state.Original, applied, state.Single, state.Manual),
                        "TableView.Apply.OlsRestore");
                    if (restored)
                    {
                        if (resumeManual)
                        {
                            var applied = olsFilter.Applied;
                            olsFilter = new OlsFilterState(state.Original, applied, false, applied);
                            RememberJournal(state.Original, applied.Filter, null);
                        }
                        else
                        {
                            olsFilter = null;
                            ForgetJournal(current);
                        }
                    }
                    message = !restored ? "無法確認清單已還原，請再試一次。" :
                        resumeManual ? "已回到導入的中央篩選。" : "已還原原本的清單。";
                }
                finally { ApplyingOlsFilter = false; }
            }, false);
            report?.Invoke(message);
            return restored;
        }

        private bool UpdateJournal(Action write)
        {
            if (journal == null) return true;
            try { write(); return true; }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException ||
                error is CryptographicException || error is SerializationException)
            {
                ReportJournalError(error);
                return false;
            }
        }

        private void ReportJournalError(Exception error)
        {
            var failure = new InvalidOperationException("Unable to access the view-filter journal.", error);
            failure.Data["OlsOutlookOperation"] = "CentralFilter.Journal";
            diagnostic?.Invoke(failure);
        }

        private bool RememberJournal(Snapshot original, string applied, string pending, bool newOwner = false)
        {
            bool written = true;
            return UpdateJournal(() => written = journal.Record(original.Store, original.Folder, original.View,
                original.Filter, applied, pending, newOwner)) && written;
        }

        private void ForgetJournal(Snapshot view) => UpdateJournal(() => journal.Remove(view.Store, view.Folder, view.View));

        private void CommitRollbackJournal(Snapshot current, OlsFilterState previous)
        {
            if (previous == null) ForgetJournal(current);
            else RememberJournal(previous.Original, current.Filter, null);
        }

        private static bool OwnsJournalFilter(ViewFilterJournal.Entry entry, string filter) =>
            BareFilter(entry.Applied) == BareFilter(filter) ||
            (entry.Pending != null && BareFilter(entry.Pending) == BareFilter(filter));

        internal static bool HasForeignJournalFilter(ViewFilterJournal.Entry[] entries, string store, string folder,
            string view, string filter)
        {
            string predicate = BareFilter(filter);
            if (predicate.Length == 0 || entries.Any(entry => entry.SameView(store, folder, view) &&
                BareFilter(entry.Original) == predicate)) return false;
            return entries.Any(entry => !entry.SameView(store, folder, view) &&
                string.Equals(entry.View, view, StringComparison.OrdinalIgnoreCase) &&
                BareFilter(entry.Original) != predicate && OwnsJournalFilter(entry, predicate));
        }

        internal void RecoverOlsFilters(Outlook.NameSpace session, bool detached = true,
            Func<ViewFilterJournal.Entry,bool> activelyOwned = null)
        {
            if (journal == null || ApplyingOlsFilter || (!HasOlsFilter && !RecoveryPending && !journal.RecoveryFileExists)) return;
            ViewFilterJournal.Entry[] entries = null;
            if (!UpdateJournal(() => entries = journal.Entries()))
            {
                RecoveryPending = true;
                return;
            }
            RecoveryPending = false;
            Snapshot here = entries.Length == 0 && olsFilter == null ? null : CurrentSnapshot();
            ReleaseDepartedOlsFilter(here);
            if (entries.Length == 0) return;

            foreach (var entry in entries)
            {
                try
                {
                    if (activelyOwned?.Invoke(entry) == true) continue;
                    if (shared(entry.Store, entry.Folder, entry.View)) continue;
                    if (here != null && entry.SameView(here.Store, here.Folder, here.View))
                    {
                        if (!HasOlsFilter) RecoverActiveFilter(entry);
                    }
                    else if (detached && session != null) RecoverDetachedFilter(session, entry);
                }
                catch (COMException error)
                {
                    if (error.Data["OlsOutlookOperation"] == null)
                        error.Data["OlsOutlookOperation"] = "TableView.Recover.OlsFilter";
                    if (MailExtractor.Denied(error.HResult)) throw;
                    diagnostic?.Invoke(error);
                }
            }
            RecoveryPending = !UpdateJournal(() => entries = journal.Entries()) ||
                entries.Any(entry => !OwnsRecoveryEntry(entry) && activelyOwned?.Invoke(entry) != true);
        }

        private void RecoverActiveFilter(ViewFilterJournal.Entry entry)
        {
            Inspect((current, view) =>
            {
                if (!entry.SameView(current.Store, current.Folder, current.View) ||
                    shared(current.Store, current.Folder, current.View)) return;
                if (BareFilter(entry.Original) == BareFilter(current.Filter) || !OwnsJournalFilter(entry, current.Filter))
                {
                    ForgetJournal(current);
                    return;
                }

                ApplyingOlsFilter = true;
                try
                {
                    if (SetOlsFilter(current, view, entry.Original, _ => { }, "TableView.Apply.OlsRecover"))
                        ForgetJournal(current);
                }
                finally { ApplyingOlsFilter = false; }
            }, false);
        }

        private void RecoverDetachedFilter(Outlook.NameSpace session, ViewFilterJournal.Entry entry)
        {
            Outlook.MAPIFolder folder = null;
            Outlook.Views views = null;
            Outlook.View item = null;
            try
            {
                folder = session.GetFolderFromID(entry.Folder, entry.Store);
                if (folder == null || folder.StoreID != entry.Store ||
                    !session.CompareEntryIDs(folder.EntryID, entry.Folder)) return;
                views = folder.Views;
                item = views[entry.View];
                if (!(item is Outlook.TableView view) || !CanRestoreDetached(view, entry) ||
                    !OwnsJournalFilter(entry, view.Filter)) return;
                if (BareFilter(view.Filter) != BareFilter(entry.Original))
                {
                    view.Filter = entry.Original;
                    if (BareFilter(view.Filter) != BareFilter(entry.Original) || !CanRestoreDetached(view, entry)) return;
                    MailExtractor.Read("TableView.Save.OlsRecover", () => { view.Save(); return true; });
                }

                MailExtractor.Release(item);
                item = null;
                item = views[entry.View];
                if (item is Outlook.TableView reloaded && CanRestoreDetached(reloaded, entry) &&
                    BareFilter(reloaded.Filter) == BareFilter(entry.Original))
                    UpdateJournal(() => journal.Remove(entry.Store, entry.Folder, entry.View));
            }
            finally { MailExtractor.Release(item); MailExtractor.Release(views); MailExtractor.Release(folder); }
        }

        private bool CanRestoreDetached(Outlook.TableView view, ViewFilterJournal.Entry entry) =>
            !view.Standard && view.SaveOption == Outlook.OlViewSaveOption.olViewSaveOptionThisFolderOnlyMe &&
            string.Equals(view.Name, entry.View, StringComparison.OrdinalIgnoreCase) &&
            !Uses(entry.Store, entry.Folder, entry.View) && !shared(entry.Store, entry.Folder, entry.View);

        private static string ReadInternetMessageId(Outlook.MailItem mail)
        {
            Outlook.PropertyAccessor accessor = null;
            try
            {
                accessor = mail.PropertyAccessor;
                return accessor.GetProperty(DaslFilterBuilder.InternetMessageId) as string;
            }
            catch (COMException error) when (error.HResult == MailExtractor.NotFound) { return null; }
            finally { MailExtractor.Release(accessor); }
        }

        internal bool TryApplySingleOlsFilter(string store, string folder, Outlook.MailItem mail,
            Func<string, string, bool> sameEntry, Func<bool> current)
        {
            if (ApplyingOlsFilter || !current()) return false;
            Outlook.MAPIFolder target = null;
            Outlook.Table candidates = null, filtered = null;
            try
            {
                var before = CurrentSnapshot();
                if (before == null || before.Store != store || !sameEntry(before.Folder, folder) ||
                    shared(before.Store, before.Folder, before.View) || !current()) return false;
                DiscardStaleOlsFilter(before);
                var state = olsFilter;
                if (state != null && !state.Applied.MatchesFilter(before)) return false;

                string id = ReadInternetMessageId(mail);
                if (!current()) return false;
                bool hasMessageId = !string.IsNullOrWhiteSpace(id);
                string predicate = !hasMessageId
                    ? BuildDatedSubjectFilter(OutlookDateToUtc(mail, mail.ReceivedTime), mail.Subject, CultureInfo.CurrentCulture)
                    : DaslFilterBuilder.BuildSingleMailFilter(id, null, null, CultureInfo.CurrentCulture);
                if (string.IsNullOrEmpty(predicate) || !current()) return false;
                string entry = mail.EntryID;
                if (!current()) return false;
                target = explorer.CurrentFolder;
                if (target == null || target.StoreID != store || !sameEntry(target.EntryID, folder) ||
                    !current()) return false;
                string original = BareFilter(state?.Original.Filter ?? before.Filter);
                string[] ReadCandidates(string filter)
                {
                    MailExtractor.Release(candidates);
                    candidates = null;
                    candidates = MailExtractor.Read("Folder.GetTable.OlsSingle", () => target.GetTable(DaslPrefix + filter));
                    return candidates == null ? null : ReadCandidateEntryIds(candidates, 10);
                }

                DateTime? receivedUtc = null;
                string[] ids = null;
                bool narrowed = false;
                if (hasMessageId)
                {
                    try
                    {
                        receivedUtc = OutlookDateToUtc(mail, mail.ReceivedTime);
                        string window = DaslFilterBuilder.BuildReceivedWindow(receivedUtc.Value,
                            receivedUtc.Value, CultureInfo.CurrentCulture);
                        if (window != null && current())
                        {
                            string datedIdentity = ComposeOlsFilter(window, predicate);
                            ids = ReadCandidates(datedIdentity);
                            if (current() && ContainsOriginal(ids, entry, sameEntry, true))
                            {
                                predicate = datedIdentity;
                                narrowed = true;
                            }
                        }
                    }
                    catch (COMException error) when (!MailExtractor.Denied(error.HResult)) { }
                }

                if (!current()) return false;
                if (!narrowed) ids = ReadCandidates(predicate);
                if (!current() || !ContainsOriginal(ids, entry, sameEntry, hasMessageId)) return false;

                if (ids.Length > 1)
                {
                    // Keep true duplicates (same transport ID, received time band and subject).
                    // Reused transport IDs alone are not proof that rows are related.
                    string dated = BuildDatedSubjectFilter(receivedUtc ?? OutlookDateToUtc(mail, mail.ReceivedTime), mail.Subject,
                        CultureInfo.CurrentCulture);
                    if (dated == null || !current()) return false;
                    predicate = ComposeOlsFilter(predicate, dated);
                    ids = ReadCandidates(predicate);
                    if (!current() || !ContainsOriginal(ids, entry, sameEntry, true)) return false;
                }

                if (original.Length != 0)
                {
                    if (!current()) return false;
                    filtered = candidates.Restrict(DaslPrefix + original);
                    ids = ReadCandidateEntryIds(filtered, 10);
                    if (!current() || !ContainsOriginal(ids, entry, sameEntry, true)) return false;
                }

                return ApplyOlsFilter(predicate, before, true, null, current, () =>
                {
                    string[] visible = null;
                    Inspect((observed, table) =>
                    {
                        if (!before.SameView(observed)) return;
                        Outlook.Table applied = null;
                        try
                        {
                            applied = table.GetTable();
                            visible = ReadCandidateEntryIds(applied, 10);
                        }
                        finally { MailExtractor.Release(applied); }
                    }, false);
                    if (!ContainsOriginal(visible, entry, sameEntry, true)) return false;
                    foreach (string observed in visible)
                    {
                        bool known = false;
                        foreach (string expected in ids) if (sameEntry(observed, expected)) { known = true; break; }
                        if (!known) return false;
                    }
                    return true;
                });
            }
            catch (COMException error)
            {
                if (error.Data["OlsOutlookOperation"] == null)
                    error.Data["OlsOutlookOperation"] = "TableView.Find.OlsSingle";
                if (MailExtractor.Denied(error.HResult)) throw;
                diagnostic?.Invoke(error);
                return false;
            }
            finally { MailExtractor.Release(filtered); MailExtractor.Release(candidates); MailExtractor.Release(target); }
        }

        internal static bool IsUniqueOriginal(Array rows, string entry, Func<string, string, bool> sameEntry)
        {
            if (rows?.Length != 1 || string.IsNullOrEmpty(entry)) return false;
            foreach (var cell in rows)
                return cell is string id && id.Length != 0 && sameEntry(id, entry);
            return false;
        }

        internal static bool ContainsOriginal(string[] entries, string target, Func<string, string, bool> sameEntry,
            bool allowDuplicates)
        {
            if (entries == null || entries.Length == 0 || entries.Length > (allowDuplicates ? 10 : 1) ||
                string.IsNullOrEmpty(target)) return false;
            foreach (string entry in entries) if (sameEntry(entry, target)) return true;
            return false;
        }

        private static string BuildDatedSubjectFilter(DateTime utc, string subject, CultureInfo culture)
        {
            if (!string.IsNullOrEmpty(subject)) return DaslFilterBuilder.BuildSingleMailFilter(null, utc, subject, culture);
            if (utc.Kind != DateTimeKind.Utc || utc.Year < 1900 || utc.Year >= 9999) return null;
            var minute = utc.AddTicks(-(utc.Ticks % TimeSpan.TicksPerMinute));
            string start = FormatDaslUtcMinute(minute.AddMinutes(-1), culture);
            string end = FormatDaslUtcMinute(minute.AddMinutes(2), culture);
            const string name = "\"urn:schemas:httpmail:subject\"";
            const string received = "\"urn:schemas:httpmail:datereceived\"";
            return "(" + name + " IS NULL OR " + name + " = '') AND " +
                received + " >= '" + start + "' AND " + received + " < '" + end + "'";
        }

        private static string[] ReadCandidateEntryIds(Outlook.Table table, int maximum)
        {
            Outlook.Columns columns = null;
            Outlook.Column column = null;
            try
            {
                columns = table.Columns;
                columns.RemoveAll();
                column = columns.Add("EntryID");
                if (table.EndOfTable) return Array.Empty<string>();
                if (!(table.GetArray(maximum + 1) is Array entries) || entries.Length > maximum || !table.EndOfTable)
                    return null;
                var ids = new string[entries.Length];
                int i = 0;
                foreach (object cell in entries)
                {
                    if (!(cell is string id) || string.IsNullOrEmpty(id)) return null;
                    ids[i++] = id;
                }
                return ids;
            }
            finally { MailExtractor.Release(column); MailExtractor.Release(columns); }
        }

        internal bool Uses(string store, string entry, string name)
        {
            bool matches = false;
            Inspect((current, view) => matches = current.Store == store && current.Folder == entry &&
                string.Equals(current.View, name, StringComparison.OrdinalIgnoreCase), false);
            return matches;
        }

        internal (bool CanClear, bool CanRestore) Actions()
        {
            long now = Stopwatch.GetTimestamp();
            if (menuSample != 0 && now - menuSample < Stopwatch.Frequency / 8) return menuActions;
            bool clear = false, restore = false;
            Inspect((current, view) =>
            {
                if (ApplyingOlsFilter) return;
                DiscardStaleOlsFilter(current);
                if (HasOlsFilter) return;
                if (undo != null && !undo.Matches(current)) Invalidate();
                clear = !string.IsNullOrEmpty(current.Filter);
                restore = undo != null;
            }, undo != null || HasOlsFilter);
            menuSample = now;
            return menuActions = (clear, restore);
        }

        internal static string FormatDaslUtcMinute(DateTime utc, CultureInfo culture)
        {
            var format = culture.DateTimeFormat;
            // Custom Windows short-time formats can include seconds.
            string time = format.ShortTimePattern;
            if (time.IndexOf('s') >= 0) time = time.IndexOf('t') >= 0 ? "h:mm tt" : "HH:mm";
            return utc.ToString(format.ShortDatePattern + " " + time, culture).Replace("'", "''");
        }

        private static DateTime OutlookDateToUtc(Outlook.MailItem mail, DateTime timestamp)
        {
            if (timestamp.Kind != DateTimeKind.Unspecified) return timestamp.ToUniversalTime();
            Outlook.PropertyAccessor accessor = null;
            try
            {
                accessor = mail.PropertyAccessor;
                return DateTime.SpecifyKind(accessor.LocalTimeToUTC(timestamp), DateTimeKind.Utc);
            }
            catch (System.Runtime.InteropServices.COMException error) when (!MailExtractor.Denied(error.HResult))
            {
                return DateTime.SpecifyKind(timestamp, DateTimeKind.Local).ToUniversalTime();
            }
            finally { MailExtractor.Release(accessor); }
        }

        // Outlook's DASL date literals have minute precision. Count a range so tied
        // dates and secondary sort fields do not imply an exact row.
        internal readonly struct DateRank
        {
            internal readonly int First, Last, Total;
            internal readonly DateTime TargetLocal;
            internal readonly bool Descending, Sent;
            internal DateRank(int first, int last, int total, DateTime targetLocal, bool descending, bool sent)
            {
                First = first;
                Last = last;
                Total = total;
                TargetLocal = targetLocal;
                Descending = descending;
                Sent = sent;
            }
        }

        internal static (int First, int Last, int Total)? ReadDateRank(DateTime minute, bool descending,
            int total, Func<DateTime, int> count, Func<bool> current)
        {
            var start = minute;
            var end = minute.AddMinutes(1);
            for (int attempt = 0; attempt < 2 && current(); attempt++)
            {
                int first = count(descending ? end : start);
                if (!current() || first < 0 || first > total) return null;
                int after = count(descending ? start : end);
                if (!current() || after < 0 || after > total) return null;
                if (after > first) return (first, after - 1, total);
                start = start.AddMinutes(-1);
                end = end.AddMinutes(1);
            }
            return null;
        }

        internal DateRank? EstimateDateRank(Outlook.MailItem mail, Func<bool> current)
        {
            object view = null;
            Outlook.OrderFields sorts = null;
            Outlook.OrderField sort = null;
            Outlook.Table table = null;
            try
            {
                if (!current()) return null;
                view = explorer.CurrentView;
                if (!(view is Outlook.TableView tableView) || !current()) return null;
                sorts = tableView.SortFields;
                if (sorts.Count < 1 || !current()) return null;
                sort = sorts[1];
                const string received = "urn:schemas:httpmail:datereceived";
                const string sent = "urn:schemas:httpmail:date";
                string field = sort.ViewXMLSchemaName;
                bool bySent = string.Equals(field, sent, StringComparison.OrdinalIgnoreCase);
                DateTime timestamp;
                if (string.Equals(field,received,StringComparison.OrdinalIgnoreCase)) timestamp = mail.ReceivedTime;
                else if (bySent) timestamp = mail.SentOn;
                else return null;
                if (!current()) return null;

                DateTime utc = OutlookDateToUtc(mail, timestamp);
                if (utc.Year >= 9999 || utc.Year < 1900) return null;
                DateTime minute = utc.AddTicks(-(utc.Ticks % TimeSpan.TicksPerMinute));
                bool descending = sort.IsDescending;
                string comparison = descending ? ">=" : "<";
                string Filter(DateTime boundary) =>
                    "@SQL=\"" + field + "\" " + comparison + " '" +
                    FormatDaslUtcMinute(boundary, CultureInfo.CurrentCulture) + "'";
                if (!current()) return null;
                table = tableView.GetTable();
                if (!current()) return null;
                int total = table.GetRowCount();
                if (total <= 1 || !current()) return null;
                int Count(DateTime boundary)
                {
                    Outlook.Table narrowed = null;
                    try
                    {
                        narrowed = table.Restrict(Filter(boundary));
                        return current() ? narrowed.GetRowCount() : -1;
                    }
                    finally { MailExtractor.Release(narrowed); }
                }
                var band = ReadDateRank(minute, descending, total, Count, current);
                return band.HasValue
                    ? new DateRank(band.Value.First, band.Value.Last, band.Value.Total, utc.ToLocalTime(), descending, bySent)
                    : (DateRank?)null;
            }
            catch (System.Runtime.InteropServices.COMException error) when (!MailExtractor.Denied(error.HResult))
            {
                return null;
            }
            finally
            {
                MailExtractor.Release(table);
                MailExtractor.Release(sort);
                MailExtractor.Release(sorts);
                MailExtractor.Release(view);
            }
        }

        internal bool ExpandGroupsForLocation(string store, string folder)
        {
            bool expanded = false;
            Inspect((current, _) =>
            {
                if (current.Store != store || current.Folder != folder || current.Filter.Length != 0 ||
                    shared(store,folder,current.View)) return;
                Microsoft.Office.Core.CommandBars bars = null;
                try
                {
                    bars = explorer.CommandBars;
                    if (!bars.GetEnabledMso("ExpandAllGroups")) return;
                    bars.ExecuteMso("ExpandAllGroups");
                    expanded = true;
                }
                finally { MailExtractor.Release(bars); }
            }, false);
            return expanded;
        }

        // A transport ID narrows the candidate set but is never used as the mail identity.
        // Establish that the table exposes the canonical EntryID before treating its absence
        // in the restricted table as evidence. This also handles duplicate transport IDs.
        internal async Task<bool> ConfirmFilterExcludes(string store, string folder, Outlook.MailItem mail,
            Func<bool> currentRequest, Func<bool> confirm)
        {
            if (HasOlsFilter) return false;
            Snapshot before = null;
            Inspect((current, view) =>
            {
                if (current.Store == store && current.Folder == folder && current.Filter.Length != 0 &&
                    !shared(current.Store, current.Folder, current.View)) before = current;
            });
            if (before == null || !currentRequest()) return false;

            string id = ReadInternetMessageId(mail);
            string narrow = string.IsNullOrEmpty(id) ? null :
                DaslPrefix + "\"" + DaslFilterBuilder.InternetMessageId + "\" = '" + id.Replace("'", "''") + "'";

            string entry = mail.EntryID;
            Outlook.MAPIFolder target = null;
            Outlook.Table candidates = null, filtered = null;
            try
            {
                target = explorer.CurrentFolder;
                if (target == null || target.StoreID != store || target.EntryID != folder) return false;
                candidates = narrow == null ? target.GetTable() : target.GetTable(narrow);
                string filter = before.Filter.StartsWith("@SQL=", StringComparison.OrdinalIgnoreCase) ?
                    before.Filter : "@SQL=" + before.Filter;
                filtered = candidates.Restrict(filter);
                if (await ContainsEntry(candidates, entry, currentRequest) != true ||
                    await ContainsEntry(filtered, entry, currentRequest) != false) return false;
            }
            finally { MailExtractor.Release(filtered); MailExtractor.Release(candidates); MailExtractor.Release(target); }
            return currentRequest() && confirm() && Change(false, before, status);
        }

        private static async Task<bool?> ContainsEntry(Outlook.Table table, string entry, Func<bool> current)
        {
            Outlook.Columns columns = null;
            Outlook.Column column = null;
            try
            {
                columns = table.Columns;
                columns.RemoveAll();
                column = columns.Add("EntryID");
                while (current() && !table.EndOfTable)
                {
                    Array rows = table.GetArray(128) as Array;
                    if (rows == null || rows.Length == 0) return null;
                    foreach (object value in rows)
                    {
                        if (!(value is string id) || id.Length == 0) return null;
                        if (string.Equals(id, entry, StringComparison.OrdinalIgnoreCase)) return true;
                    }
                    await Dispatcher.Yield(DispatcherPriority.Background);
                }
                return current() ? false : (bool?)null;
            }
            finally { MailExtractor.Release(column); MailExtractor.Release(columns); }
        }

        internal bool Change(bool restore, Action<string> report = null) => Change(restore, null, report ?? status);

        private bool Change(bool restore, Snapshot expected, Action<string> report)
        {
            if (HasOlsFilter || ApplyingOlsFilter) return false;
            menuSample = 0;
            bool changed = false;
            string message = restore ? "目前沒有可還原的篩選。" : "目前檢視沒有可清除的篩選。";
            Inspect((current, view) =>
            {
                if (expected != null && !expected.Matches(current))
                {
                    message = "檢視條件已變更，請重新定位。";
                    return;
                }
                if (shared(current.Store, current.Folder, current.View))
                {
                    message = "另一個 Outlook 視窗正在使用此檢視。";
                    return;
                }
                if (restore && (undo == null || !undo.Matches(current)))
                {
                    Invalidate();
                    message = "檢視條件已變更，無法還原。";
                    return;
                }
                if (!restore && current.Filter.Length == 0) return;
                string filter = restore ? savedFilter : "";
                applying = true;
                try
                {
                    view.Filter = filter;
                    view.Apply();
                    Inspect((applied, appliedView) =>
                    {
                        changed = current.SameView(applied) && applied.Filter == filter;
                        if (changed && !restore)
                        {
                            savedFilter = current.Filter;
                            undo = applied;
                        }
                        else Invalidate();
                    });
                    message = changed ? (restore ? "已還原檢視篩選。" : "已清除檢視篩選。") : "無法確認檢視篩選已套用。";
                }
                catch
                {
                    Invalidate();
                    throw;
                }
                finally { applying = false; }
            });
            report(message);
            return changed;
        }

        private string savedFilter;
    }
}
