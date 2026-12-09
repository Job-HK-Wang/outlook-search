using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace OLS.Worker;

[Flags]
internal enum IdleMemoryMode { CachesOnly = 0, Gen2 = 1, WorkingSet = 2 }

internal sealed class WorkerProcessPriority : IDisposable
{
    internal const int DefaultIdleReaderCacheKiB = 4096;
    private readonly Process process = Process.GetCurrentProcess();
    private bool ecoSupported = true;

    internal void Apply(WorkerResourceMode mode)
    {
        try
        {
            process.PriorityClass = mode switch
            {
                WorkerResourceMode.Interactive => ProcessPriorityClass.Normal,
                WorkerResourceMode.Idle => ProcessPriorityClass.Idle,
                _ => ProcessPriorityClass.BelowNormal
            };
        }
        catch (Exception error) when (error is Win32Exception or InvalidOperationException)
        {
            // Older systems and restricted hosts may manage scheduling themselves.
        }

        if (!ecoSupported) return;
        const int processPowerThrottling = 4;
        const uint executionSpeed = 1;
        var state = new PowerThrottling
        {
            Version = 1,
            ControlMask = executionSpeed,
            StateMask = mode is WorkerResourceMode.Throttled or WorkerResourceMode.Idle ? executionSpeed : 0
        };
        try
        {
            ecoSupported = SetProcessInformation(GetCurrentProcess(), processPowerThrottling, ref state,
                (uint)Marshal.SizeOf<PowerThrottling>());
        }
        catch (EntryPointNotFoundException) { ecoSupported = false; }
    }

    internal static bool IsConstrained()
    {
        var memory = new MemoryStatus { Length = (uint)Marshal.SizeOf<MemoryStatus>() };
        return (GlobalMemoryStatusEx(ref memory) && memory.Load > 85) ||
            (GetSystemPowerStatus(out var power) && power.AcLineStatus == 0);
    }

    internal static IdleMemoryMode ReadIdleMemoryTrial(string? path) => ReadTrialSetting(path) switch
    {
        "gc" => IdleMemoryMode.Gen2,
        "working_set" => IdleMemoryMode.WorkingSet,
        "both" => IdleMemoryMode.Gen2 | IdleMemoryMode.WorkingSet,
        _ => IdleMemoryMode.CachesOnly
    };

    internal static int ReadIdleReaderCacheTrial(string? path) => ReadTrialSetting(path) switch
    {
        "8" => 8192,
        "12" => 12288,
        _ => DefaultIdleReaderCacheKiB
    };

    private static string? ReadTrialSetting(string? path)
    {
        if (path == null) return null;
        try
        {
            var file = new FileInfo(path);
            if (!file.Exists || file.Length > 32 || (file.Attributes & FileAttributes.ReparsePoint) != 0)
                return null;
            return File.ReadAllText(path).Trim();
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        {
            return null;
        }
    }

    internal static bool TrimOwnWorkingSet()
    {
        try { return SetProcessWorkingSetSize(GetCurrentProcess(), nuint.MaxValue, nuint.MaxValue); }
        catch (EntryPointNotFoundException) { return false; }
    }

    public void Dispose() => process.Dispose();

    [StructLayout(LayoutKind.Sequential)]
    private struct PowerThrottling { public uint Version, ControlMask, StateMask; }

    [StructLayout(LayoutKind.Sequential)]
    private struct PowerStatus
    {
        public byte AcLineStatus, BatteryFlag, BatteryLifePercent, SystemStatusFlag;
        public uint BatteryLifeTime, BatteryFullLifeTime;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MemoryStatus
    {
        public uint Length, Load;
        public ulong TotalPhysical, AvailablePhysical, TotalPageFile, AvailablePageFile;
        public ulong TotalVirtual, AvailableVirtual, AvailableExtendedVirtual;
    }

    [DllImport("kernel32.dll")]
    private static extern IntPtr GetCurrentProcess();
    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetProcessInformation(IntPtr process, int informationClass, ref PowerThrottling information, uint size);
    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetProcessWorkingSetSize(IntPtr process, nuint minimum, nuint maximum);
    [DllImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetSystemPowerStatus(out PowerStatus status);
    [DllImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GlobalMemoryStatusEx(ref MemoryStatus status);
}
