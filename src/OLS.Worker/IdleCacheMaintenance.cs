namespace OLS.Worker;

internal enum WorkerResourceMode { Interactive, Throttled, Balanced, Idle }

internal sealed class IdleCacheMaintenance : IDisposable
{
    private static readonly TimeSpan IdleDelay = TimeSpan.FromSeconds(90);
    private static readonly TimeSpan InteractiveGrace = TimeSpan.FromSeconds(5);
    private readonly object gate = new();
    private readonly TimeProvider clock;
    private readonly Action trim;
    private readonly WorkerProcessPriority priority = new();
    private readonly ITimer timer;
    private long idleSince;
    private long? foregroundSince, lastSample;
    private int requests, foregroundRequests;
    private bool disposed, constrained, stopping;
    private volatile WorkerResourceMode mode = WorkerResourceMode.Interactive;

    internal IdleCacheMaintenance(Action trim, TimeProvider? clock = null)
    {
        this.clock = clock ?? TimeProvider.System;
        this.trim = trim;
        timer = this.clock.CreateTimer(OnTimer, null, Timeout.InfiniteTimeSpan, Timeout.InfiniteTimeSpan);
        idleSince = this.clock.GetTimestamp();
        Update();
    }

    internal WorkerResourceMode Mode => mode;

    internal void Enter(bool foreground)
    {
        lock (gate)
        {
            if (disposed) throw new ObjectDisposedException(nameof(IdleCacheMaintenance));
            requests++;
            if (foreground) foregroundRequests++;
            Update();
        }
    }

    internal void Leave(bool foreground)
    {
        lock (gate)
        {
            if (--requests == 0) idleSince = clock.GetTimestamp();
            if (foreground && --foregroundRequests == 0) foregroundSince = clock.GetTimestamp();
            if (!disposed) Update();
        }
    }

    private bool Update()
    {
        if (stopping) return false;
        long now = clock.GetTimestamp();
        var untilIdle = requests == 0 ? IdleDelay - clock.GetElapsedTime(idleSince, now) : Timeout.InfiniteTimeSpan;
        var grace = foregroundSince.HasValue
            ? InteractiveGrace - clock.GetElapsedTime(foregroundSince.Value, now) : TimeSpan.Zero;
        bool idle = requests == 0 && untilIdle <= TimeSpan.Zero;
        var next = idle ? WorkerResourceMode.Idle
            : foregroundRequests > 0 || grace > TimeSpan.Zero ? WorkerResourceMode.Interactive
            : BackgroundMode(now);

        bool becameIdle = next == WorkerResourceMode.Idle && mode != next;
        if (mode != next)
        {
            priority.Apply(next);
            mode = next;
        }
        var remaining = requests == 0 && !idle ? untilIdle : Timeout.InfiniteTimeSpan;
        if (foregroundRequests == 0 && grace > TimeSpan.Zero && (remaining < TimeSpan.Zero || grace < remaining))
            remaining = grace;
        timer.Change(remaining, Timeout.InfiniteTimeSpan);
        return becameIdle;
    }

    private WorkerResourceMode BackgroundMode(long now)
    {
        if (!lastSample.HasValue || clock.GetElapsedTime(lastSample.Value, now) >= InteractiveGrace)
        {
            constrained = WorkerProcessPriority.IsConstrained();
            lastSample = now;
        }
        return constrained ? WorkerResourceMode.Throttled : WorkerResourceMode.Balanced;
    }

    private void OnTimer(object? state)
    {
        bool run;
        lock (gate) run = !disposed && Update();
        if (run) trim();
    }

    internal void Stop()
    {
        lock (gate)
        {
            if (disposed || stopping) return;
            stopping = true;
            timer.Change(Timeout.InfiniteTimeSpan, Timeout.InfiniteTimeSpan);
            priority.Apply(WorkerResourceMode.Interactive);
            mode = WorkerResourceMode.Interactive;
        }
    }

    public void Dispose()
    {
        lock (gate)
        {
            if (disposed) return;
            disposed = true;
            timer.Dispose();
            priority.Dispose();
        }
    }
}
