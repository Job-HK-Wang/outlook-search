using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Runtime.InteropServices;
using OLS.Protocol;

namespace OLS.AddIn
{
    [DataContract]
    internal enum WorkerStartupPhase
    {
        [EnumMember] Starting = 1,
        [EnumMember] Ready = 2,
        [EnumMember] Retriable = 3,
        [EnumMember] Blocked = 4
    }

    [DataContract]
    internal enum WorkerStartupFailure
    {
        [EnumMember] None = 0,
        [EnumMember] Busy,
        [EnumMember] HandshakeTimeout,
        [EnumMember] PipeInterrupted,
        [EnumMember] Cancelled,
        [EnumMember] AccessDenied,
        [EnumMember] IdentityMismatch,
        [EnumMember] IndexIntegrity,
        [EnumMember] Unexpected
    }

    internal enum WorkerLaunchBlock
    {
        None,
        HardFailure,
        PreviousWorker,
        PreviousOutlook,
        UntrackedWorker
    }

    [DataContract]
    internal sealed class WorkerStartupRecord
    {
        [DataMember(IsRequired = true)] internal int FormatVersion = 1;
        [DataMember(IsRequired = true)] internal Guid Build;
        [DataMember(IsRequired = true)] internal WorkerStartupPhase Phase;
        [DataMember(IsRequired = true)] internal int Session;
        [DataMember(IsRequired = true)] internal int HostPid;
        [DataMember(IsRequired = true)] internal long HostStartUtcTicks;
        [DataMember(IsRequired = true)] internal int WorkerPid;
        [DataMember(IsRequired = true)] internal long WorkerStartUtcTicks;
        [DataMember(EmitDefaultValue = false)] internal int IdleReaderCacheKiB;
        [DataMember(EmitDefaultValue = false)] internal bool IdleWorkingSetTrimRequested;
        [DataMember(EmitDefaultValue = false)] internal WorkerStartupFailure Failure;
        [DataMember(EmitDefaultValue = false)] internal int? LastExitCode;
        [DataMember(EmitDefaultValue = false)] internal long FailureUtcTicks;
        [DataMember(EmitDefaultValue = false)] internal int StartupAttempts;
        [DataMember(EmitDefaultValue = false)] internal bool ManualRetryUsed;

        private const int MaxRecordBytes = 2048;
        private static readonly DataContractJsonSerializer Serializer = new DataContractJsonSerializer(typeof(WorkerStartupRecord));

        internal static WorkerStartupRecord Read(string path)
        {
            try
            {
                if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
                    throw new InvalidDataException("startup_record_invalid");
                using var input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
                if (input.Length == 0 || input.Length > MaxRecordBytes) throw new InvalidDataException("startup_record_invalid");
                var record = Serializer.ReadObject(input) as WorkerStartupRecord;
                if (record != null && record.FormatVersion != 1) throw new InvalidDataException("startup_record_unsupported");
                if (record == null || record.Build == Guid.Empty || record.StartupAttempts < 0 || record.FailureUtcTicks < 0 ||
                    !Enum.IsDefined(typeof(WorkerStartupPhase), record.Phase) || record.Session < 0 || record.HostPid <= 0 ||
                    !Enum.IsDefined(typeof(WorkerStartupFailure), record.Failure) ||
                    !ValidStart(record.HostStartUtcTicks) || record.WorkerPid < 0 ||
                    (record.WorkerPid == 0 ? record.WorkerStartUtcTicks != 0 : !ValidStart(record.WorkerStartUtcTicks)) ||
                    (record.Phase == WorkerStartupPhase.Ready && record.WorkerPid == 0))
                    throw new InvalidDataException("startup_record_invalid");
                return record;
            }
            catch (FileNotFoundException) { return null; }
            catch (SerializationException error) { throw new InvalidDataException("startup_record_invalid", error); }
        }

        // The caller holds this profile's startup lock. An unreadable or redirected
        // file is never treated as a recoverable JSON write interruption.
        internal static WorkerStartupRecord ReadForStartup(string path, Func<bool> recoverySafe)
        {
            try { return Read(path); }
            catch (InvalidDataException error) when (error.Message == "startup_record_invalid")
            {
                if ((File.GetAttributes(path) & (FileAttributes.ReparsePoint | FileAttributes.Directory)) != 0 ||
                    !recoverySafe()) throw;
                for (var parent = Directory.GetParent(path); parent != null; parent = parent.Parent)
                    if ((parent.Attributes & FileAttributes.ReparsePoint) != 0) throw;
                string backup = path + ".corrupt-" + DateTime.UtcNow.ToString("yyyyMMdd'T'HHmmssfffffff'Z'",
                    System.Globalization.CultureInfo.InvariantCulture) + "-" + Guid.NewGuid().ToString("N");
                File.Move(path, backup);
                return null;
            }
        }

        internal static void VerifyLockPath(string path)
        {
            try
            {
                if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
                    throw new InvalidDataException("startup_record_invalid");
            }
            catch (FileNotFoundException) { }
        }

        private static bool ValidStart(long ticks) => ticks > 0 && ticks <= DateTime.MaxValue.Ticks;

        internal void Write(string path)
        {
            string temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var output = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    Serializer.WriteObject(output, this);
                    output.Flush(true);
                }
                if (File.Exists(path)) File.Replace(temporary, path, null);
                else File.Move(temporary, path);
            }
            finally { if (File.Exists(temporary)) File.Delete(temporary); }
        }

        // Called while holding the exclusive startup lock for this profile.
        internal WorkerLaunchBlock LaunchBlock(int currentHost, long currentStartUtcTicks, int currentSession, Guid currentBuild,
            Func<int, long, int, bool> workerGone, Func<int, long, int, bool> outlookGone, Func<bool> untrackedWorkerExists)
        {
            if (WorkerPid != 0 && !workerGone(WorkerPid, WorkerStartUtcTicks, Session)) return WorkerLaunchBlock.PreviousWorker;
            bool currentOwner = HostPid == currentHost && HostStartUtcTicks == currentStartUtcTicks && Session == currentSession;
            if (!currentOwner && !outlookGone(HostPid, HostStartUtcTicks, Session)) return WorkerLaunchBlock.PreviousOutlook;
            if (Phase == WorkerStartupPhase.Blocked && Build == currentBuild &&
                (currentOwner || !CanRecoverAfterRestart(Failure))) return WorkerLaunchBlock.HardFailure;
            // A process can start before the marker records the child PID.
            if ((Phase == WorkerStartupPhase.Starting || WorkerPid == 0) && untrackedWorkerExists())
                return WorkerLaunchBlock.UntrackedWorker;
            return WorkerLaunchBlock.None;
        }

        internal static bool CanRecover(WorkerStartupFailure failure) =>
            failure == WorkerStartupFailure.None || failure == WorkerStartupFailure.Unexpected ||
            failure == WorkerStartupFailure.Cancelled || IsTransient(failure);

        // StartWorker verifies every pinned Worker file before reaching this gate.
        // A new host gets one fresh attempt; the same host remains blocked on a
        // repeated security failure. Index-integrity failures require repair.
        internal static bool CanRecoverAfterRestart(WorkerStartupFailure failure) =>
            CanRecover(failure) || failure == WorkerStartupFailure.AccessDenied ||
            failure == WorkerStartupFailure.IdentityMismatch;

        internal bool AuthorizeManualRetry(int host, long started, int session, Guid build,
            Func<bool> workerGone, Func<bool> untracked)
        {
            if (Phase != WorkerStartupPhase.Blocked || Build != build || HostPid != host ||
                HostStartUtcTicks != started || Session != session || ManualRetryUsed || !CanRecover(Failure) ||
                !workerGone() || untracked()) return false;
            ManualRetryUsed = true;
            Phase = WorkerStartupPhase.Retriable;
            return true;
        }

        internal bool CanResume(int host, long hostStarted, int session, Guid build) =>
            (Phase == WorkerStartupPhase.Ready || (Phase == WorkerStartupPhase.Retriable && IsTransient(Failure))) && Build == build &&
            HostPid == host && HostStartUtcTicks == hostStarted && Session == session && WorkerPid != 0;

        internal static bool IsTransient(WorkerStartupFailure failure) =>
            failure == WorkerStartupFailure.Busy || failure == WorkerStartupFailure.HandshakeTimeout ||
            failure == WorkerStartupFailure.PipeInterrupted;

        internal static bool IsAccessDenied(Exception error) => MailExtractor.Denied(error.HResult) ||
            Equals(error.Data["OlsWorkerFailure"], WorkerStartupFailure.AccessDenied.ToString());

        internal static WorkerStartupFailure ClassifyFailure(Exception error, int? exitCode, bool duringHandshake,
            bool cancelled)
        {
            if (error is UnauthorizedAccessException &&
                (Equals(error.Data["OlsPipePhase"], "peer") || error.Message == "worker_handshake_mismatch"))
                return WorkerStartupFailure.IdentityMismatch;
            if (MailExtractor.Denied(error.HResult) || exitCode == 9 ||
                (error is Win32Exception win32 && (win32.NativeErrorCode == 5 || win32.NativeErrorCode == 1260)))
                return WorkerStartupFailure.AccessDenied;
            if (exitCode == 6 || exitCode == 7 || exitCode == 11) return WorkerStartupFailure.IndexIntegrity;
            if (exitCode == 5) return WorkerStartupFailure.Busy;
            if (exitCode.GetValueOrDefault() != 0) return WorkerStartupFailure.Unexpected;
            if (cancelled) return WorkerStartupFailure.Cancelled;
            if (duringHandshake && (error is TimeoutException || error is OperationCanceledException))
                return WorkerStartupFailure.HandshakeTimeout;
            if (duringHandshake && (error is EndOfStreamException ||
                (error is IOException && IsInterruptedPipe(error.HResult)) ||
                (error is PipeRpcException && (error.Message == "deadline_exceeded" || error.Message == "server_busy"))))
                return WorkerStartupFailure.PipeInterrupted;
            return WorkerStartupFailure.Unexpected;
        }

        private static bool IsInterruptedPipe(int hresult)
        {
            switch (unchecked((uint)hresult))
            {
                case 0x8007006d: // Broken pipe
                case 0x80070026: // End of file
                case 0x80070079: // Wait timeout
                case 0x800700e7: // All pipe instances busy
                case 0x800700e8: // Closing pipe
                case 0x800700e9: // No connected process
                    return true;
                default: return false;
            }
        }

        internal Process OpenRecordedWorker(string executable)
        {
            if (IsRecordedProcessGone(Path.GetFileNameWithoutExtension(executable), WorkerPid, WorkerStartUtcTicks, Session))
                return null;
            Process process;
            try { process = Process.GetProcessById(WorkerPid); }
            catch (ArgumentException) { return null; }
            bool owned = false;
            try
            {
                if (process.HasExited || process.SessionId != Session ||
                    process.StartTime.ToUniversalTime().Ticks != WorkerStartUtcTicks)
                    return null;
                if (process.HasExited) return null;
                string image;
                try { image = process.MainModule?.FileName; }
                catch (Exception error) when ((error is Win32Exception || error is InvalidOperationException) &&
                    process.HasExited) { return null; }
                if (!string.Equals(image,executable,StringComparison.OrdinalIgnoreCase))
                    throw new UnauthorizedAccessException("worker_handshake_mismatch");
                owned = true;
                return process;
            }
            finally { if (!owned) process.Dispose(); }
        }

        internal static bool IsRecordedProcessGone(string expectedName, int pid, long startUtcTicks, int session)
        {
            // A terminated application's PID can be assigned to an unrelated
            // process whose handle we cannot open. Check the image name first.
            Process[] processes;
            try { processes = Process.GetProcessesByName(expectedName); }
            catch (InvalidOperationException) { return false; }
            catch (Win32Exception) { return false; }
            try
            {
                foreach (var process in processes)
                {
                    if (process.Id != pid) continue;
                    try
                    {
                        return process.HasExited || process.SessionId != session ||
                            process.StartTime.ToUniversalTime().Ticks != startUtcTicks;
                    }
                    catch (InvalidOperationException) { return false; }
                    catch (Win32Exception) { return false; }
                }
                return true;
            }
            finally { foreach (var process in processes) process.Dispose(); }
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool ProcessIdToSessionId(int processId, out int session);

        internal static bool WorkerExistsInSession(int session)
        {
            var workers = Process.GetProcessesByName("OLS.Worker");
            try
            {
                foreach (var process in workers)
                {
                    try
                    {
                        // Determine the session without opening another user's
                        // process handle. An inaccessible foreign process must
                        // not look like an untracked child of this user.
                        if (!ProcessIdToSessionId(process.Id, out int actual)) return true;
                        if (actual != session) continue;
                        if (!process.HasExited) return true;
                    }
                    catch (InvalidOperationException) { return true; }
                    catch (Win32Exception) { return true; }
                }
                return false;
            }
            finally { foreach (var process in workers) process.Dispose(); }
        }
    }
}
