using System.Linq;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using OLS.Core;
using static OLS.AddIn.MailExtractor;
using OLS.Protocol;
using OLS.Storage;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OLS.AddIn
{
    public sealed class ProbeBatch { public bool Detailed {get;set;} public MailIndexRecord[] Messages {get;set;} }
    public sealed class ProbeQuery { public long Sequence {get;set;} public bool Envelope {get;set;} public string SearchId {get;set;} public MailSearchRequest Request {get;set;} public bool Measure {get;set;} }
    public sealed class ProbeCard { public string StoreId {get;set;} public string EntryId {get;set;} }
    public sealed class EmptyArgs {}

    internal sealed class InboxProbe
    {
        private readonly IMailSearchClient _client;
        private readonly Action<Exception> onDenied;
        private readonly Action<string,IEnumerable<string>> revoke;
        public InboxProbe(IMailSearchClient client,Action<Exception> onDenied=null,Action<string,IEnumerable<string>> revoke=null) { this.revoke=revoke; _client = client; this.onDenied=onDenied; }

        internal async Task<string> Run(Outlook.NameSpace session,Stopwatch watch,long startupMs,CancellationToken token)
        {
            Outlook.MAPIFolder folder = null;
            Outlook.Table table = null;
            var extractor = new MailExtractor();
            var counts = new ProbeReport { startupHandlerMs = startupMs };
            var visible = new Dictionary<string,string>(StringComparer.Ordinal);
            try
            {
                var policy = await _client.CallAsync<EmptyArgs,LabelPolicyState>("GetLabelPolicyState",new EmptyArgs(),token);
                if (!policy.CanIndex || policy.Fingerprint != extractor.PolicyFingerprint)
                    return OutlookIndex.PolicyUnavailableMessage;
                folder = Read("NameSpace.GetDefaultFolder", () => session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox));
                string store = Read("Folder.StoreID", () => folder.StoreID), path = Read("Folder.FolderPath", () => folder.FolderPath);
                await extractor.ReadDecisions(store,_client,token);
                table = Read("Folder.GetTable", () => folder.GetTable());
                Read("Table.Sort", () => { table.Sort("[ReceivedTime]",true); return true; });
                var batch = new List<MailIndexRecord>();
                var slice = Stopwatch.StartNew();
                while (counts.scanned < 500 && !Read("Table.EndOfTable", () => table.EndOfTable))
                {
                    token.ThrowIfCancellationRequested();
                    Outlook.Row row = null;
                    object opened = null;
                    string entry = null;
                    row = Read("Table.GetNextRow", () => table.GetNextRow());
                    counts.scanned++;
                    try
                    {
                        entry = Read("Row.Item.EntryID", () => (string)row["EntryID"]);
                        try { opened = Read("NameSpace.GetItemFromID.Scan", () => session.GetItemFromID(entry,store)); }
                        catch (COMException ex) when (ex.ErrorCode == OutlookIndex.InvalidReconcileEntryId)
                        {
                            counts.unreadable++;
                            continue;
                        }
                        catch (COMException ex) when (ex.ErrorCode == NotFound)
                        {
                            await _client.CallAsync<ProbeCard,bool>("DeleteMail",new ProbeCard{StoreId=store,EntryId=entry},token);
                            revoke?.Invoke(store,new[]{entry});counts.unreadable++;
                            continue;
                        }
                        if (opened is Outlook.MailItem item)
                        {
                            var record = extractor.Extract(item,store,entry,path);
                            record.LocationVerified = true;
                            string expectedId = record.ClassificationState == "ALLOWED"
                                ? Read("MailItem.EntryID.Scan", () => item.EntryID) : null;
                            batch.Add(record);
                            switch (record.ClassificationState)
                            {
                                case "ALLOWED": counts.allowed++; visible.Add(entry, expectedId); break;
                                case "PENDING": counts.pending++; break;
                                default: counts.restricted++; break;
                            }
                        }
                        else counts.nonMail++;
                    }
                    catch (Exception ex) when (!Denied(ex.HResult) && (ex is COMException || ex is UnreadablePropertyException || ex.HResult == unchecked((int)0x8007000E)))
                    {
                        counts.unreadable++;
                        if (!string.IsNullOrEmpty(entry))
                            batch.Add(extractor.Unreadable(store,entry,path));
                    }
                    finally { Release(opened); Release(row); }
                    if (batch.Count == 50)
                    {
                        await Commit(batch,token);
                        batch.Clear();
                    }
                    if (slice.ElapsedMilliseconds >= 40)
                    {
                        await Task.Delay(1,token);
                        slice.Restart();
                    }
                }
                if (batch.Count != 0) { await Commit(batch,token); }

                // Read back only the current probe's locations. Opening an inspector for every row would alter read state.
                var query = new ProbeQuery {SearchId=Guid.NewGuid().ToString("N"),
                    Request=new MailSearchRequest {StoreId=store,FolderPathPrefix=path,PageSize=50}};
                string method = "Search";
                string locationFailure = null;

                try
                {
                    while (visible.Count > 0)
                    {
                        var page = await _client.CallAsync<ProbeQuery,ProbeCard[]>(method,query,token);
                        if (page.Length == 0) break;
                        foreach (var card in page)
                        {
                            if (card.EntryId == null || !string.Equals(store,card.StoreId,StringComparison.Ordinal) ||
                                !visible.TryGetValue(card.EntryId,out string expectedId)) continue;
                            visible.Remove(card.EntryId);
                            object original = null;
                            try
                            {
                                original = Read("NameSpace.GetItemFromID.Verify", () => session.GetItemFromID(card.EntryId,card.StoreId));
                                // Compare two opened MailItems. The table's EntryID is a lookup key.
                                string reopenedId = original is Outlook.MailItem mail
                                    ? Read("MailItem.EntryID.Verify", () => mail.EntryID) : null;
                                if (!string.IsNullOrEmpty(expectedId) && !string.IsNullOrEmpty(reopenedId) &&
                                    (string.Equals(expectedId,reopenedId,StringComparison.Ordinal) ||
                                     Read("NameSpace.CompareEntryIDs.Verify", () => session.CompareEntryIDs(expectedId,reopenedId))))
                                    counts.located++;
                                else locationFailure = "MailItem.EntryID.Verify";
                            }
                            catch (COMException error) when (error.ErrorCode == NotFound)
                            { locationFailure = "NameSpace.GetItemFromID.Verify"; await _client.CallAsync<ProbeCard,bool>("DeleteMail",card,token);revoke?.Invoke(card.StoreId,new[]{card.EntryId}); }
                            finally { Release(original); }
                            if (slice.ElapsedMilliseconds >= 40) { await Task.Delay(1,token); slice.Restart(); }
                        }
                        method = "ReadNextPage";
                    }
                    if (counts.located != counts.allowed)
                        counts.errorOperation = locationFailure ?? "Search.VerifyIndexedLocations";
                }
                finally
                {
                    using var timeout = new CancellationTokenSource(150);
                    try { await _client.CallAsync<ProbeQuery,bool>("CancelSearch",query,timeout.Token); }
                    catch (Exception) { /* Worker drops any remaining cursor at next search or shutdown. */ }
                }
            }
            catch (Exception error) when (Denied(error.HResult))
            {
                onDenied?.Invoke(error);
                counts.outcome = "security_abort";
                counts.errorCode = error.HResult.ToString("X8");
                counts.errorOperation = error.Data["OlsOutlookOperation"] as string;
            }
            catch (Exception error)
            {
                counts.outcome = error is OperationCanceledException ? "cancelled" : "failed";
                counts.errorCode = error.HResult.ToString("X8");
                counts.errorOperation = error.Data["OlsOutlookOperation"] as string;
            }
            finally { Release(table); Release(folder); }
            counts.elapsedMs = watch.ElapsedMilliseconds;
            return counts.Finish();
        }

        private async Task Commit(List<MailIndexRecord> batch,CancellationToken token)
        {
            var result=await WorkerTransport.IngestWithConfirmation(_client,batch.ToArray(),revoke,token);
            foreach(var g in result.DemotedEntries.GroupBy(m=>m.StoreId))revoke?.Invoke(g.Key,g.Select(m=>m.EntryId));
            if(result.StaleEntries.Length!=0)throw new InvalidOperationException("probe_decision_changed");
        }

    }
}
