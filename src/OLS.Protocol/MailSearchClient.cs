using System;
using System.IO;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32.SafeHandles;

[assembly: System.Runtime.CompilerServices.InternalsVisibleTo("OLS.Worker.Checks")]

namespace OLS.Protocol
{
    [DataContract]
    public sealed class Request<T>
    {
        [DataMember(Name="jsonrpc")] public string Version = "2.0";
        [DataMember(Name="id")] public string Id = Guid.NewGuid().ToString("N");
        [DataMember(Name="method")] public string Method = "";
        [DataMember(Name="params")] public T Parameters = default!;
    }

    [DataContract]
    public sealed class Response<T>
    {
        [DataMember(Name="id")] public string Id = "";
        [DataMember(Name="jsonrpc")] public string Version = "";
        [DataMember(Name="result")] public T Result = default!;
        [DataMember(Name="error")] public RpcError? Error;
    }

    [DataContract]
    public sealed class RpcError
    {
        [DataMember(Name="code")] public int Code;
        [DataMember(Name="message")] public string Message = "";
        [DataMember(Name="phase", EmitDefaultValue=false)] public string? Phase;
        [DataMember(Name="queueMs", EmitDefaultValue=false)] public double? QueueMilliseconds;
        [DataMember(Name="executionMs", EmitDefaultValue=false)] public double? ExecutionMilliseconds;
        [DataMember(Name="subphase", EmitDefaultValue=false)] public string? Subphase;
        [DataMember(Name="subphaseMs", EmitDefaultValue=false)] public double? SubphaseMilliseconds;
    }

    public sealed class PipeRpcException : InvalidOperationException
    {
        public PipeRpcException(int code, string message) : base(message) => Code = code;
        public int Code { get; }
    }

    public sealed class IngestReceiptRequest
    {
        public string OperationId { get; set; } = "";
        public string PayloadSha256 { get; set; } = "";
    }

    public sealed class IngestOperationPayload
    {
        private readonly byte[] _messages;

        private IngestOperationPayload(byte[] messages)
        {
            _messages = messages;
            OperationId = Guid.NewGuid().ToString("N");
            using var sha256 = SHA256.Create();
            PayloadSha256 = BitConverter.ToString(sha256.ComputeHash(messages)).Replace("-", "").ToLowerInvariant();
        }

        public string OperationId { get; }
        public string PayloadSha256 { get; }

        public static IngestOperationPayload Create<T>(T[] messages)
        {
            if (messages == null || messages.Length == 0 || messages.Length > 50)
                throw new ArgumentException("invalid_ingest_batch", nameof(messages));
            using var encoded = new MemoryStream();
            new DataContractJsonSerializer(typeof(T[])).WriteObject(encoded, messages);
            return new IngestOperationPayload(encoded.ToArray());
        }

        public T[] ReadMessages<T>()
        {
            using var encoded = new MemoryStream(_messages, writable: false);
            return (T[])new DataContractJsonSerializer(typeof(T[])).ReadObject(encoded)!;
        }

        internal byte[] EncodeRequest(string requestId)
        {
            // The IDs and digest are generated here as hex; the JSON array is copied byte for byte.
            byte[] prefix = Encoding.UTF8.GetBytes("{\"jsonrpc\":\"2.0\",\"id\":\"" + requestId +
                "\",\"method\":\"IngestBatch\",\"params\":{\"OperationId\":\"" + OperationId +
                "\",\"PayloadSha256\":\"" + PayloadSha256 + "\",\"Detailed\":true,\"Messages\":");
            if (_messages.Length > Frames.MaximumBytes - prefix.Length - 2)
                throw new InvalidDataException("Frame too large.");
            int end = prefix.Length + _messages.Length;
            var bytes = new byte[end + 2];
            Buffer.BlockCopy(prefix, 0, bytes, 0, prefix.Length);
            Buffer.BlockCopy(_messages, 0, bytes, prefix.Length, _messages.Length);
            bytes[end] = bytes[end + 1] = (byte)'}';
            return bytes;
        }
    }

    public interface IMailSearchClient
    {
        Task<TResult> CallAsync<TArgs,TResult>(string method,TArgs parameters,CancellationToken cancellation);
    }

    public static class PipeNames
    {
        public static string ForWorker(string userSid,int sessionId,string profileId,int workerPid) =>
            string.Format(System.Globalization.CultureInfo.InvariantCulture, "OLS_{0}_{1}_{2:N}_{3}",
                userSid, sessionId, Guid.ParseExact(profileId, "N"), workerPid);
    }

    public static class Frames
    {
        public const int MaximumBytes = 16 * 1024 * 1024;
        public static async Task<byte[]> ReadAsync(Stream stream,CancellationToken token)
        {
            var header = new byte[4];
            await Fill(stream,header,token).ConfigureAwait(false);
            int size = BitConverter.ToInt32(header,0);
            if (size <= 0 || size > MaximumBytes) throw new InvalidDataException("Invalid frame length.");
            var bytes = new byte[size];
            await Fill(stream,bytes,token).ConfigureAwait(false);
            return bytes;
        }

        private static async Task Fill(Stream stream,byte[] buffer,CancellationToken token)
        {
            int offset = 0;
            while (offset < buffer.Length)
            {
                int count = await stream.ReadAsync(buffer,offset,buffer.Length-offset,token).ConfigureAwait(false);
                if (count == 0) throw new EndOfStreamException();
                offset += count;
            }
        }

        public static async Task WriteAsync(Stream stream,byte[] bytes,CancellationToken token)
        {
            if (bytes.Length > MaximumBytes) throw new InvalidDataException("Frame too large.");
            await stream.WriteAsync(BitConverter.GetBytes(bytes.Length),0,4,token).ConfigureAwait(false);
            await stream.WriteAsync(bytes,0,bytes.Length,token).ConfigureAwait(false);
        }
    }

    public sealed class PipeMailSearchClient : IMailSearchClient
    {
        private readonly string _name;
        private readonly int _workerPid;
        public PipeMailSearchClient(string pipeName,int workerPid) { _name = pipeName; _workerPid = workerPid; }

        [DllImport("kernel32.dll",SetLastError=true)]
        private static extern bool GetNamedPipeServerProcessId(SafePipeHandle pipe,out uint pid);

        internal static void VerifyPeer(bool available, uint actual, int expected, int error)
        {
            if (!available) throw new UnauthorizedAccessException("pipe_server_pid_unavailable:" + error);
            if (actual != (uint)expected) throw new UnauthorizedAccessException("worker_pid_mismatch");
        }

        public Task<TResult> CallAsync<TArgs,TResult>(string method,TArgs parameters,CancellationToken cancellation) =>
            CallAsync<TArgs,TResult>(method,parameters,cancellation,null);

        public async Task<TResult> CallAsync<TArgs,TResult>(string method,TArgs parameters,CancellationToken cancellation,
            Action? connected, Action? completed = null)
        {
            using var pipe = new NamedPipeClientStream(".",_name,PipeDirection.InOut,PipeOptions.Asynchronous);
            // The worker verifies an unclean encrypted index before it listens.
            // Only the initial handshake needs the recovery budget.
            int connectMilliseconds = method == "Handshake" ? 120000 : 4000;
            using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
            deadline.CancelAfter(CallBudgetMilliseconds(method));
            var token = deadline.Token;
            string phase = "connect";
            try
            {
                await pipe.ConnectAsync(connectMilliseconds,token).ConfigureAwait(false);
                phase = "peer";
                bool available = GetNamedPipeServerProcessId(pipe.SafePipeHandle,out var pid);
                VerifyPeer(available,pid,_workerPid,available ? 0 : Marshal.GetLastWin32Error());
                connected?.Invoke();
                phase = "send";
                var request = new Request<TArgs>{Method=method,Parameters=parameters};
                byte[] bytes;
                if (parameters is IngestOperationPayload ingest)
                {
                    if (method != "IngestBatch") throw new InvalidDataException("Invalid ingestion request.");
                    bytes = ingest.EncodeRequest(request.Id);
                }
                else
                {
                    using var encoded = new MemoryStream();
                    new DataContractJsonSerializer(request.GetType()).WriteObject(encoded,request);
                    bytes = encoded.ToArray();
                }
                await Frames.WriteAsync(pipe,bytes,token).ConfigureAwait(false);
                phase = "receive";
                using var body = new MemoryStream(await Frames.ReadAsync(pipe,token).ConfigureAwait(false));
                var reply = (Response<TResult>)new DataContractJsonSerializer(typeof(Response<TResult>)).ReadObject(body)!;
                if (reply.Version != "2.0" || reply.Id != request.Id) throw new InvalidDataException("Invalid RPC response.");
                if (reply.Error != null)
                {
                    var error = new PipeRpcException(reply.Error.Code, reply.Error.Message);
                    switch (reply.Error.Phase)
                    {
                        case "admission": case "queue": case "execute":
                            error.Data["OlsWorkerPhase"] = reply.Error.Phase;
                            break;
                    }
                    if (reply.Error.QueueMilliseconds is double queue && queue >= 0 && queue <= 120000)
                        error.Data["OlsWorkerQueueMs"] = queue;
                    if (reply.Error.ExecutionMilliseconds is double execution && execution >= 0 && execution <= 120000)
                        error.Data["OlsWorkerExecutionMs"] = execution;
                    switch (reply.Error.Subphase)
                    {
                        case "policy": case "decode": case "begin_write": case "batch_write": case "receipt": case "commit":
                            error.Data["OlsWorkerSubphase"] = reply.Error.Subphase;
                            if (reply.Error.SubphaseMilliseconds is double duration && duration >= 0 && duration <= 120000)
                                error.Data["OlsWorkerSubphaseMs"] = duration;
                            break;
                    }
                    throw error;
                }
                completed?.Invoke();
                return reply.Result;
            }
            catch (OperationCanceledException error) when (!cancellation.IsCancellationRequested && deadline.IsCancellationRequested)
            {
                var timeout = new TimeoutException("pipe_client_timeout", error);
                timeout.Data["OlsPipePhase"] = phase;
                throw timeout;
            }
            catch (Exception error) when (error is IOException || error is TimeoutException || error is UnauthorizedAccessException || error is PipeRpcException)
            {
                error.Data["OlsPipePhase"] = phase;
                throw;
            }
        }

        private static int CallBudgetMilliseconds(string method)
        {
            switch (method)
            {
                case "Handshake": return 125000;
                case "Shutdown": return 5000;
                case "GetManualAllows":
                case "GetSyncState":
                case "GetMailIndexStatus":
                case "GetClearStoreReceipt":
                case "GetIngestReceipt":
                    return 12000;
                case "Search":
                case "ReadNextPage":
                case "ResolvePeople":
                case "GetStatus":
                case "CancelSearch":
                    return 25000;
                default: return 40000;
            }
        }
    }
}
