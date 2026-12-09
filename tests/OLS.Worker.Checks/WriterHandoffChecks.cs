using System.Diagnostics;

public static partial class Program
{
    static async Task CheckWriterHandoff(string worker)
    {
        foreach (var scenario in new[] { "free", "release_session", "session_timeout", "shared_budget",
                     "cancel_session", "cancel_gate", "session_denied" })
            await CheckWriterLock(worker, scenario);
    }

    static async Task CheckWriterLock(string worker, string scenario)
    {
        var profile = Guid.NewGuid().ToString("N");
        var dir = Directory.CreateDirectory(Path.Combine(Path.GetDirectoryName(worker)!, "fixtures", profile)).FullName;
        var sessionPath = Path.Combine(dir, "writer-session.lock");
        var gatePath = Path.Combine(dir, "open_gate.lock");
        static FileStream Lock(string path) => new(path, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
        using var session = scenario is "release_session" or "session_timeout" or "shared_budget" or "cancel_session"
            ? Lock(sessionPath) : null;
        using var gate = scenario is "shared_budget" or "cancel_gate" ? Lock(gatePath) : null;
        bool cancel = scenario.StartsWith("cancel_", StringComparison.Ordinal);
        using var host = cancel ? Start(Environment.ProcessPath!, "--writer-wait-host") : null;
        FileAttributes? original = null;
        Process? child = null;
        try
        {
            if (scenario == "session_denied")
            {
                File.WriteAllBytes(sessionPath, []);
                original = File.GetAttributes(sessionPath);
                File.SetAttributes(sessionPath, original.Value | FileAttributes.ReadOnly);
            }
            var start = new ProcessStartInfo(worker) { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true };
            start.ArgumentList.Add(profile);
            start.ArgumentList.Add((host?.Id ?? Environment.ProcessId).ToString());
            start.ArgumentList.Add("--synthetic");
            start.Environment["OLS_TEST_WRITER_WAIT"] = "1";
            child = Process.Start(start)!;
            async Task Busy(string phase)
            {
                if (await child.StandardOutput.ReadLineAsync().WaitAsync(TimeSpan.FromSeconds(5)) != phase)
                    throw new Exception(scenario + " did not reach " + phase);
            }
            if (session != null) await Busy("session_busy");
            var wait = Stopwatch.StartNew();
            if (scenario == "shared_budget")
            {
                await Task.Delay(950);
                session!.Dispose();
            }
            if (gate != null) await Busy("gate_busy");
            if (scenario == "release_session")
            {
                await Task.Delay(250);
                if (File.Exists(Path.Combine(dir, "index.db"))) throw new Exception("Opened index while session was locked.");
                session!.Dispose();
            }
            int expected;
            if (scenario is "free" or "release_session")
            {
                var client = Client(profile, child.Id);
                if ((await client.CallAsync<Arguments, Card[]>("Search", new(), default)).Length != 0)
                    throw new Exception("Fresh fixture has unexpected search hits.");
                wait.Restart();
                await client.CallAsync<Arguments, bool>("Shutdown", new(), default);
                expected = 0;
            }
            else if (cancel)
            {
                wait.Restart();
                host!.Kill(); // Only the test's dedicated synthetic host.
                expected = 3;
            }
            else expected = scenario == "session_denied" ? 9 : 5;
            await child.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(5));
            double ms = wait.Elapsed.TotalMilliseconds;
            if (child.ExitCode != expected) throw new Exception($"{scenario} exit {child.ExitCode}, expected {expected}.");
            // The window includes IPC notification and process teardown. A second fresh
            // 1,800 ms budget after releasing the session at 950 ms would exceed it.
            if ((expected == 5 && (ms < 1600 || ms > 2450)) || (expected is 0 or 3 && ms > 1500))
                throw new Exception($"{scenario} unexpected elapsed {ms:F1} ms.");
            if (expected != 0 && (File.Exists(Path.Combine(dir, "index.db")) || File.Exists(Path.Combine(dir, "key.dpapi"))))
                throw new Exception(scenario + " entered the writer before obtaining both locks.");
            if (File.Exists(Path.Combine(dir, "shutdown-timeout.txt"))) throw new Exception(scenario + " triggered watchdog.");
            if (expected == 0 && new FileInfo(Path.Combine(dir, "index.db-wal")).Length != 0)
                throw new Exception(scenario + " left a nonempty WAL.");
            Console.WriteLine(FormattableString.Invariant($"PASS writer lock {scenario} exit={child.ExitCode} elapsed_ms={ms:F1}"));
        }
        finally
        {
            try { if (host is { HasExited: false }) host.Kill(); }
            finally
            {
                if (child != null)
                {
                    if (!child.HasExited && !child.WaitForExit(1500)) child.Kill();
                    child.Dispose();
                }
                if (original.HasValue) File.SetAttributes(sessionPath, original.Value);
            }
        }
    }
}
