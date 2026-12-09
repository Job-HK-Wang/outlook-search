using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using OLS.Protocol;
using OLS.Storage;

namespace OLS.AddIn
{
    internal sealed class WorkerTransport : IMailSearchClient
    {
        private readonly Func<CancellationToken,Task<IMailSearchClient>> connect;
        private readonly CancellationToken lifetime;
        private readonly int outlookPid;

        internal WorkerTransport(Func<CancellationToken,Task<IMailSearchClient>> connect, CancellationToken lifetime,
            int outlookPid)
        {
            this.connect = connect;
            this.lifetime = lifetime;
            this.outlookPid = outlookPid;
        }

        internal static bool Disconnected(Exception error) =>
            !MailExtractor.Denied(error.HResult) &&
            (error is TimeoutException || error is IOException && !(error is InvalidDataException));

        private static bool Busy(Exception error) => error is PipeRpcException &&
            (error.Message == "deadline_exceeded" || error.Message == "server_busy");

        internal static bool RetryableSyncFault(Exception error) => Disconnected(error) || Busy(error);

        private static bool CanRetry(string method)
        {
            switch (method)
            {
                case "GetStatus":
                case "GetSyncState":
                case "ResolvePeople":
                case "LocateMoves":
                case "GetManualAllows":
                case "GetMailIndexStatus":
                case "GetIngestReceipt":
                case "GetClearStoreReceipt":
                    return true;
                default:
                    return false;
            }
        }

        public Task<TResult> CallAsync<TArgs,TResult>(string method,TArgs parameters,CancellationToken cancellation) =>
            CallAsync<TArgs,TResult>(method,parameters,cancellation,null);

        private async Task VerifyWorkerAsync(CancellationToken cancellation)
        {
            using var handshake = CancellationTokenSource.CreateLinkedTokenSource(cancellation,lifetime);
            handshake.CancelAfter(2000);
            try
            {
                var transport = await connect(handshake.Token).ConfigureAwait(false);
                var hello = await transport.CallAsync<EmptyArgs,WorkerHello>("Handshake",new EmptyArgs(),handshake.Token)
                    .ConfigureAwait(false);
                if (hello?.OutlookPid != outlookPid) throw new UnauthorizedAccessException("worker_identity_mismatch");
            }
            catch (OperationCanceledException) when (!cancellation.IsCancellationRequested && !lifetime.IsCancellationRequested)
            { throw new TimeoutException("worker_receipt_handshake_timeout"); }
        }

        internal static async Task<IngestResult> IngestWithConfirmation(IMailSearchClient client, MailIndexRecord[] records,
            Action<string,IEnumerable<string>> revoke,CancellationToken token,Action<Exception> recovered=null)
        {
            var operation=IngestOperationPayload.Create(records);
            try { return await client.CallAsync<IngestOperationPayload,IngestResult>("IngestBatch",operation,token); }
            catch (Exception error) when (!token.IsCancellationRequested && (Disconnected(error) ||
                error is PipeRpcException && error.Message == "deadline_exceeded"))
            {
                error.Data["OlsOutlookOperation"]="Pipe.IngestBatch";
                error.Data["OlsIngestReceiptState"]="unknown";
                // A lost acknowledgement can hide a committed move or demotion from the pane.
                foreach (var group in records.GroupBy(mail => mail.StoreId)) revoke?.Invoke(group.Key,group.Select(mail => mail.EntryId));
                foreach (var group in records.Where(mail => mail.PreviousEntryId != null).GroupBy(mail => mail.PreviousStoreId))
                    revoke?.Invoke(group.Key,group.Select(mail => mail.PreviousEntryId));
                try
                {
                    if (client is WorkerTransport transport) await transport.VerifyWorkerAsync(token);
                    var receipt=await client.CallAsync<IngestReceiptRequest,IngestResult>("GetIngestReceipt",new IngestReceiptRequest {
                        OperationId=operation.OperationId, PayloadSha256=operation.PayloadSha256
                    },token);
                    if (receipt != null)
                    {
                        error.Data["OlsIngestReceiptState"]="committed";
                        recovered?.Invoke(error);
                        return receipt;
                    }
                }
                catch (Exception lookupError) when (!token.IsCancellationRequested && RetryableSyncFault(lookupError)) { }
                // The outer scanner can extract a fresh batch, but never replay this payload after an unknown result.
                throw;
            }
        }

        internal async Task<TResult> CallAsync<TArgs,TResult>(string method,TArgs parameters,CancellationToken cancellation,
            Action connected, Action completed=null)
        {
            using var call = CancellationTokenSource.CreateLinkedTokenSource(cancellation,lifetime);
            if (CanRetry(method)) call.CancelAfter(12000);
            var token = call.Token;
            for (int retry = 0; ; retry++)
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    if (retry > 0) await Task.Delay(retry * 75,token).ConfigureAwait(false);
                    var transport = await connect(token).ConfigureAwait(false);
                    if (retry > 0)
                    {
                        using var handshake = CancellationTokenSource.CreateLinkedTokenSource(token);
                        handshake.CancelAfter(750);
                        WorkerHello hello;
                        try
                        {
                            hello = await transport.CallAsync<EmptyArgs,WorkerHello>("Handshake",new EmptyArgs(),handshake.Token)
                                .ConfigureAwait(false);
                        }
                        catch (OperationCanceledException) when (!token.IsCancellationRequested)
                        {
                            throw new TimeoutException("worker_handshake_timeout");
                        }
                        if (hello?.OutlookPid != outlookPid) throw new UnauthorizedAccessException("worker_identity_mismatch");
                    }
                    if (transport is PipeMailSearchClient pipe)
                        return await pipe.CallAsync<TArgs,TResult>(method,parameters,token,connected,completed).ConfigureAwait(false);
                    return await transport.CallAsync<TArgs,TResult>(method,parameters,token).ConfigureAwait(false);
                }
                catch (OperationCanceledException error) when (token.IsCancellationRequested &&
                    !cancellation.IsCancellationRequested && !lifetime.IsCancellationRequested)
                {
                    var timeout = new TimeoutException("worker_read_budget",error);
                    timeout.Data["OlsOutlookOperation"] = "Pipe." + method;
                    throw timeout;
                }
                catch (Exception error) when (!token.IsCancellationRequested && RetryableSyncFault(error))
                {
                    // A successful read may already have advanced the Worker cursor before its reply was lost.
                    if (method == "ReadNextPage") throw new InvalidOperationException("unknown_cursor");
                    if (retry >= 2 || !CanRetry(method))
                    {
                        error.Data["OlsOutlookOperation"] = "Pipe." + method;
                        throw;
                    }
                }
            }
        }
    }
}
