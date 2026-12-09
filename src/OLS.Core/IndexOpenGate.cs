using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Security;
using System.Threading;

namespace OLS.Core
{
    public enum IndexGateStatus { Acquired, Busy, RecoveryRequired, AccessDenied }

    public sealed class IndexOpenGate
    {
        private const int SharingViolation = 32;
        [ThreadStatic]
        private static HashSet<string>? _writerLocksOwnedByThread;
        private readonly string _controlDirectory;
        private readonly string _gatePath;
        private readonly string _writerMutexName;
        private readonly IndexCleanStateFile _state;

        public IndexOpenGate(string controlDirectory, string writerMutexName, string databasePath, Guid generation)
        {
            if (string.IsNullOrWhiteSpace(controlDirectory))
                throw new ArgumentException("The index control directory is required.", nameof(controlDirectory));
            if (string.IsNullOrWhiteSpace(writerMutexName))
                throw new ArgumentException("The writer mutex name is required.", nameof(writerMutexName));
            if (string.IsNullOrWhiteSpace(databasePath))
                throw new ArgumentException("The index database path is required.", nameof(databasePath));
            if (generation == Guid.Empty)
                throw new ArgumentException("The index generation is required.", nameof(generation));

            _controlDirectory = Path.GetFullPath(controlDirectory);
            _gatePath = Path.Combine(_controlDirectory, "open_gate.lock");
            _writerMutexName = writerMutexName;
            _state = new IndexCleanStateFile(_controlDirectory, Path.GetFullPath(databasePath), generation);
        }

        // Keep the shared gate until the read-only SQLCipher connection is closed.
        public IndexGateStatus TryAcquireOfflineReader(out IDisposable? readGate)
        {
            readGate = null;
            FileStream? sharedGate = null;
            try
            {
                sharedGate = new FileStream(_gatePath, FileMode.Open, FileAccess.Read, FileShare.Read);
                if (_writerLocksOwnedByThread?.Contains(_writerMutexName) == true)
                    return IndexGateStatus.Busy;

                if (Mutex.TryOpenExisting(_writerMutexName, out Mutex? writerMutex))
                {
                    using (writerMutex)
                    {
                        try
                        {
                            if (!writerMutex!.WaitOne(0)) return IndexGateStatus.Busy;
                        }
                        catch (AbandonedMutexException)
                        {
                            writerMutex!.ReleaseMutex();
                            return IndexGateStatus.RecoveryRequired;
                        }
                        writerMutex!.ReleaseMutex();
                    }
                }

                if (!_state.IsClean()) return IndexGateStatus.RecoveryRequired;
                readGate = sharedGate;
                sharedGate = null;
                return IndexGateStatus.Acquired;
            }
            catch (IOException error) when (IsSharingViolation(error)) { return IndexGateStatus.Busy; }
            catch (IOException) { return IndexGateStatus.RecoveryRequired; }
            catch (UnauthorizedAccessException) { return IndexGateStatus.AccessDenied; }
            catch (SecurityException) { return IndexGateStatus.AccessDenied; }
            finally { sharedGate?.Dispose(); }
        }

        // The returned lease holds the exclusive gate through opening or recovery.
        // Keep the lease on the thread that acquires the named mutex.
        public IndexGateStatus TryAcquireWriter(TimeSpan budget, out WriterLease? lease,
            CancellationToken cancellationToken = default)
        {
            if (budget < TimeSpan.Zero) throw new ArgumentOutOfRangeException(nameof(budget));
            cancellationToken.ThrowIfCancellationRequested();
            lease = null;
            var owned = _writerLocksOwnedByThread ??= new HashSet<string>(StringComparer.Ordinal);
            if (!owned.Add(_writerMutexName)) return IndexGateStatus.Busy;

            Mutex? mutex = null;
            FileStream? openingGate = null;
            bool ownsMutex = false;
            try
            {
                mutex = new Mutex(false, _writerMutexName);
                bool abandoned = false;
                try
                {
                    ownsMutex = mutex.WaitOne(0);
                }
                catch (AbandonedMutexException)
                {
                    ownsMutex = true;
                    abandoned = true;
                }
                if (!ownsMutex) return IndexGateStatus.Busy;

                Directory.CreateDirectory(_controlDirectory);
                IndexGateStatus gateStatus = TryAcquireExclusiveGate(budget, out openingGate, cancellationToken);
                if (gateStatus != IndexGateStatus.Acquired) return gateStatus;

                bool requiresRecovery = abandoned || !_state.IsClean();
                _state.Publish(clean: false);
                lease = new WriterLease(this, mutex, openingGate!, requiresRecovery);
                return IndexGateStatus.Acquired;
            }
            catch (IOException) { return IndexGateStatus.RecoveryRequired; }
            catch (UnauthorizedAccessException) { return IndexGateStatus.AccessDenied; }
            catch (SecurityException) { return IndexGateStatus.AccessDenied; }
            finally
            {
                if (lease == null)
                {
                    try { openingGate?.Dispose(); }
                    finally
                    {
                        owned.Remove(_writerMutexName);
                        ReleaseWriterMutex(mutex, ownsMutex);
                    }
                }
            }
        }

        private IndexGateStatus TryAcquireExclusiveGate(TimeSpan budget, out FileStream? exclusiveGate,
            CancellationToken cancellationToken)
        {
            exclusiveGate = null;
            var timer = Stopwatch.StartNew();
            int delayMs = 25;
            while (true)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    exclusiveGate = new FileStream(_gatePath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
                    return IndexGateStatus.Acquired;
                }
                catch (IOException error) when (IsSharingViolation(error))
                {
                    TimeSpan remaining = budget - timer.Elapsed;
                    if (remaining <= TimeSpan.Zero) return IndexGateStatus.Busy;
                    int waitMs = (int)Math.Min(delayMs, Math.Ceiling(remaining.TotalMilliseconds));
                    if (cancellationToken.WaitHandle.WaitOne(waitMs)) cancellationToken.ThrowIfCancellationRequested();
                    delayMs = Math.Min(delayMs * 2, 100);
                }
            }
        }

        private static bool IsSharingViolation(IOException error) => (error.HResult & 0xffff) == SharingViolation;

        private static void ReleaseWriterMutex(Mutex? mutex, bool ownsMutex)
        {
            try { if (ownsMutex) mutex!.ReleaseMutex(); }
            finally { mutex?.Dispose(); }
        }

        public sealed class WriterLease : IDisposable
        {
            private readonly IndexOpenGate _gate;
            private readonly Mutex _mutex;
            private readonly Thread _owner = Thread.CurrentThread;
            private FileStream? _openingGate;
            private bool _disposed;
            private bool _finished;

            internal WriterLease(IndexOpenGate gate, Mutex mutex, FileStream openingGate, bool requiresRecovery)
            {
                _gate = gate;
                _mutex = mutex;
                _openingGate = openingGate;
                RequiresRecovery = requiresRecovery;
            }

            public bool RequiresRecovery { get; }

            // Call after opening, configuring PERSIST_WAL and completing any recovery under the exclusive gate.
            public void CompleteOpening()
            {
                EnsureActive();
                if (_openingGate == null) throw new InvalidOperationException("Opening has already completed.");
                _openingGate.Dispose();
                _openingGate = null;
            }

            // The callback commits and checkpoints, closes every connection, and reports checkpoint success.
            public IndexGateStatus TryPublishClean(TimeSpan budget, Func<bool> checkpointAndClose,
                CancellationToken cancellationToken = default)
            {
                EnsureActive();
                if (_openingGate != null) throw new InvalidOperationException("Opening has not completed.");
                if (_finished) throw new InvalidOperationException("The writer has already entered shutdown.");
                if (budget < TimeSpan.Zero) throw new ArgumentOutOfRangeException(nameof(budget));
                if (checkpointAndClose == null) throw new ArgumentNullException(nameof(checkpointAndClose));

                try
                {
                    var gateStatus = _gate.TryAcquireExclusiveGate(budget, out var exclusiveGate, cancellationToken);
                    if (gateStatus != IndexGateStatus.Acquired) return gateStatus;

                    using (exclusiveGate)
                    {
                        _finished = true;
                        if (!checkpointAndClose() || !_gate._state.HasClosedWal())
                            return IndexGateStatus.RecoveryRequired;

                        _gate._state.Publish(clean: true);
                        return IndexGateStatus.Acquired;
                    }
                }
                catch (IOException) { return IndexGateStatus.RecoveryRequired; }
                catch (UnauthorizedAccessException) { return IndexGateStatus.AccessDenied; }
                catch (SecurityException) { return IndexGateStatus.AccessDenied; }
            }

            public void Dispose()
            {
                if (_disposed) return;
                EnsureActive();
                _disposed = true;
                try { _openingGate?.Dispose(); }
                finally
                {
                    _writerLocksOwnedByThread!.Remove(_gate._writerMutexName);
                    ReleaseWriterMutex(_mutex, ownsMutex: true);
                }
            }

            private void EnsureActive()
            {
                if (Thread.CurrentThread != _owner)
                    throw new InvalidOperationException("The writer lease must be used on the thread that acquired it.");
                if (_disposed) throw new ObjectDisposedException(nameof(WriterLease));
            }
        }
    }
}
