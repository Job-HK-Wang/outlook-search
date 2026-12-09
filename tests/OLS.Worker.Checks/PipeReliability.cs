using System.IO.Pipes;
using System.Security.Principal;
using System.Text;
using System.Text.Json;
using OLS.Protocol;

public static partial class Program
{
    public sealed class SyncSnapshotRequest
    {
        public string StoreId { get; set; } = "synthetic";
        public string FolderEntryId { get; set; } = "no-sync-state";
        public long? WatermarkUtc { get; set; }
    }

    public sealed class SyncSnapshotReply
    {
        public long? WatermarkUtc { get; set; }
    }

    public sealed class RpcManualDecision
    {
        public string EntryId { get; set; } = "";
    }

    public sealed class IngestReply
    {
        public int? ChangedCount { get; set; }
    }

    private static async Task VerifyPipeReceipts(string executable)
    {
        const string store = "pipe-receipt-fixture";
        string profile = Guid.NewGuid().ToString("N");
        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(25));
        var payload = IngestOperationPayload.Create(new[] { new Record {
            StoreId = store, EntryId = "deferred-original", Subject = "Recover \"臺灣\" \\ / mail",
            BodyTop = "quoted\r\nline \"text\" ☕" } });
        var receiptRequest = new IngestReceiptRequest { OperationId = payload.OperationId, PayloadSha256 = payload.PayloadSha256 };

        using (var worker = Start(executable,profile+" "+Environment.ProcessId+" --synthetic"))
        {
            var client = Client(profile,worker.Id);
            // Both requests are queued before the cold process finishes opening storage.
            var handshakes = await Task.WhenAll(
                client.CallAsync<Arguments,Handshake>("Handshake",new(),deadline.Token),
                client.CallAsync<Arguments,Handshake>("Handshake",new(),deadline.Token));
            if (handshakes.Any(reply => reply.OutlookPid != Environment.ProcessId))
                throw new Exception("Concurrent Worker startup handshakes failed.");

            string name = PipeNames.ForWorker(WindowsIdentity.GetCurrent().User!.Value,
                worker.SessionId,profile,worker.Id);
            using (var lostReply = new NamedPipeClientStream(".",name,PipeDirection.InOut,PipeOptions.Asynchronous))
            {
                await lostReply.ConnectAsync(4000,deadline.Token);
                await Frames.WriteAsync(lostReply,payload.EncodeRequest(Guid.NewGuid().ToString("N")),deadline.Token);
                IngestReply? receipt;
                do
                {
                    receipt = await client.CallAsync<IngestReceiptRequest,IngestReply?>("GetIngestReceipt",receiptRequest,deadline.Token);
                    if (receipt == null) await Task.Delay(25,deadline.Token);
                } while (receipt == null);
                if (receipt.ChangedCount != 1) throw new Exception("The original ingestion was not committed once.");
                // Intentionally never read the write reply, even though its receipt was committed.
            }

            using (var altered = new NamedPipeClientStream(".",name,PipeDirection.InOut,PipeOptions.Asynchronous))
            {
                await altered.ConnectAsync(4000,deadline.Token);
                string id = Guid.NewGuid().ToString("N");
                string request = Encoding.UTF8.GetString(payload.EncodeRequest(id));
                string changed = request.Replace("deferred-original","deferred-altered",StringComparison.Ordinal);
                if (changed == request) throw new Exception("Could not alter fixture payload.");
                await Frames.WriteAsync(altered,Encoding.UTF8.GetBytes(changed),deadline.Token);
                using var response = JsonDocument.Parse(await Frames.ReadAsync(altered,deadline.Token));
                var error = response.RootElement.GetProperty("error");
                if (response.RootElement.GetProperty("id").GetString() != id ||
                    error.GetProperty("message").GetString() != "ingest_receipt_mismatch" ||
                    error.GetProperty("phase").GetString() != "execute" ||
                    error.GetProperty("queueMs").GetDouble() < 0 || error.GetProperty("executionMs").GetDouble() < 0)
                    throw new Exception("Worker accepted altered bytes under the same request digest.");
            }

            await client.CallAsync<Arguments,bool>("Shutdown",new(),deadline.Token);
            if (!worker.WaitForExit(1500) || worker.ExitCode != 0) throw new Exception("Receipt fixture failed to shut down.");
        }

        using var restarted = Start(executable,profile+" "+Environment.ProcessId+" --synthetic");
        var resumed = Client(profile,restarted.Id);
        await resumed.CallAsync<Arguments,Handshake>("Handshake",new(),deadline.Token);
        var previous = await resumed.CallAsync<IngestReceiptRequest,IngestReply?>("GetIngestReceipt",receiptRequest,deadline.Token);
        var replay = await resumed.CallAsync<IngestOperationPayload,IngestReply>("IngestBatch",payload,deadline.Token);
        var totals = await resumed.CallAsync<Arguments,StoreStat[]>("GetStatus",new Arguments {StoreIds=new[] {store}},deadline.Token);
        if (previous?.ChangedCount != 1 || replay.ChangedCount != previous.ChangedCount || totals.Single().Count != 1)
            throw new Exception("Committed acknowledgment was not durable and idempotent after Worker restart.");
        await resumed.CallAsync<Arguments,bool>("Shutdown",new(),deadline.Token);
        if (!restarted.WaitForExit(1500) || restarted.ExitCode != 0) throw new Exception("Replayed fixture failed to shut down.");
        Console.WriteLine("PASS two cold listeners, exact Unicode ingestion digest, lost reply, and durable replay");
    }
}
