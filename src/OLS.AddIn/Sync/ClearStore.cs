using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using System.Threading;
using System.Threading.Tasks;
using OLS.Protocol;
using static OLS.AddIn.MailExtractor;

namespace OLS.AddIn
{
    public sealed class StoreClearRequest
    {
        public string StoreId, OperationId;
        public bool Rebuild;
    }

    internal sealed partial class OutlookIndex
    {
        internal const string StoreClearPendingMessage = "正在確認來源索引清除狀態";
        private readonly Dictionary<string, StoreClearRequest> pendingStoreClears =
            new Dictionary<string, StoreClearRequest>(StringComparer.Ordinal);

        private string PendingStoreClearsPath => Path.Combine(Path.GetDirectoryName(settings), "pending-store-clears.json");
        internal bool StoreClearPending(string storeId) => pendingStoreClears.ContainsKey(storeId);
        internal string[] SearchableStores => Active.Where(store => !StoreClearPending(store)).ToArray();

        private void LoadPendingStoreClears()
        {
            if (!File.Exists(PendingStoreClearsPath)) return;
            using var stream = File.OpenRead(PendingStoreClearsPath);
            var requests = (StoreClearRequest[])new DataContractJsonSerializer(typeof(StoreClearRequest[])).ReadObject(stream);
            foreach (var request in requests)
            {
                if (string.IsNullOrEmpty(request.StoreId) || !Guid.TryParseExact(request.OperationId, "N", out Guid id) || id == Guid.Empty)
                    throw new InvalidDataException("Invalid store clear receipt request.");
                pendingStoreClears.Add(request.StoreId, request);
            }
        }

        private void SavePendingStoreClears()
        {
            string path = PendingStoreClearsPath;
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    new DataContractJsonSerializer(typeof(StoreClearRequest[])).WriteObject(stream, pendingStoreClears.Values.ToArray());
                    stream.Flush(true);
                }
                if (File.Exists(path)) File.Replace(temp, path, null); else File.Move(temp, path);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }

        private async Task<bool> MaintainStore(string store, bool rebuild)
        {
            BeginProgress(OLS.Core.SyncPhase.Clearing, "正在清除所選來源索引…");
            bool start = !pendingStoreClears.TryGetValue(store, out var request);
            if (start)
            {
                request = new StoreClearRequest { StoreId = store, OperationId = Guid.NewGuid().ToString("N"), Rebuild = rebuild };
                pendingStoreClears.Add(store, request);
                try { SavePendingStoreClears(); }
                catch { pendingStoreClears.Remove(store); throw; }
                Revoke(store, null);
                PublishChanged();
            }
            PublishStatus(StoreClearPendingMessage);
            return await ConfirmStoreClear(request, start, CancellationToken.None);
        }

        private async Task ResolvePendingStoreClears(CancellationToken token)
        {
            foreach (var request in pendingStoreClears.Values.Where(request => Active.Contains(request.StoreId)).ToArray())
                await ConfirmStoreClear(request, false, token);
        }

        private async Task<bool> ConfirmStoreClear(StoreClearRequest request, bool start, CancellationToken token)
        {
            try
            {
                bool committed = await ReadStoreClearOutcome(client, request, start, token);
                if (Stopped) return false;
                if (committed)
                {
                    watermarks.ForgetStore(request.StoreId);
                    resourceGovernor.NoteSyncActivity();
                }
                if (committed && !request.Rebuild && selected.Contains(request.StoreId)) Select(request.StoreId, false);
                pendingStoreClears.Remove(request.StoreId);
                try { SavePendingStoreClears(); }
                catch { pendingStoreClears.Add(request.StoreId, request); throw; }
                Revoke(request.StoreId, null);
                PublishChanged();
                if (!committed) PublishStatus("已確認來源索引未清除。如需清除，請再按一次。");
                return committed;
            }
            catch (OperationCanceledException) when (token.IsCancellationRequested) { throw; }
            catch (Exception error)
            {
                Failure(error);
                if (!Stopped) PublishStatus(StoreClearPendingMessage);
                return false;
            }
        }

        internal static async Task<bool> ReadStoreClearOutcome(IMailSearchClient transport, StoreClearRequest request,
            bool start, CancellationToken token)
        {
            string method = start ? "ClearStore" : "GetClearStoreReceipt";
            try
            {
                if (start)
                {
                    try { return await transport.CallAsync<StoreClearRequest, bool>(method, request, token); }
                    catch (Exception error) when (!token.IsCancellationRequested && !Denied(error.HResult) &&
                        (error is IOException || error is TimeoutException || error is OperationCanceledException))
                    {
                        method = "GetClearStoreReceipt";
                    }
                }
                return await transport.CallAsync<StoreClearRequest, bool>(method, request, token);
            }
            catch (Exception error)
            {
                if (!error.Data.Contains("OlsOutlookOperation")) error.Data["OlsOutlookOperation"] = "Pipe." + method;
                throw;
            }
        }
    }
}
