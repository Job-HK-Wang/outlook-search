using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;

internal static class SqlCipherFixture
{
    internal const string Subject = "中文安規驗收";
    internal const string Body = "OLSDEMOX-M402-X90-REV2";
    private static readonly byte[][] Markers = MakeMarkers();

    internal static string DatabaseDirectory(string artifacts, Guid generation)
    {
        string root = Environment.GetEnvironmentVariable("OLS_SQLCIPHER_FIXTURE_ROOT")
            ?? Path.Combine(artifacts, "fixtures");
        return Path.Combine(Path.GetFullPath(root), generation.ToString("N"));
    }

    internal sealed class OpenTimer
    {
        private readonly ulong? _initialThreadTicks;
        private readonly Stopwatch _wall;

        internal OpenTimer()
        {
            _initialThreadTicks = CurrentThreadTicks();
            _wall = Stopwatch.StartNew();
        }

        internal double WallMilliseconds => _wall.Elapsed.TotalMilliseconds;
        internal double? ThreadCpuMilliseconds { get; private set; }

        internal void Stop()
        {
            _wall.Stop();
            var current = CurrentThreadTicks();
            if (current.HasValue && _initialThreadTicks.HasValue)
                ThreadCpuMilliseconds = (current.Value - _initialThreadTicks.Value) / 10000.0;
        }

        private static ulong? CurrentThreadTicks() =>
            GetThreadTimes(GetCurrentThread(), out _, out _, out ulong kernel, out ulong user)
                ? kernel + user : (ulong?)null;

        [DllImport("kernel32.dll", ExactSpelling = true)]
        private static extern IntPtr GetCurrentThread();

        [DllImport("kernel32.dll", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetThreadTimes(IntPtr thread, out ulong created, out ulong exited,
            out ulong kernel, out ulong user);
    }

    private static byte[][] MakeMarkers()
    {
        var encodings = new[] { Encoding.UTF8, Encoding.Unicode, Encoding.BigEndianUnicode };
        byte[][] markers = encodings.SelectMany(encoding => new[]
        {
            encoding.GetBytes(Subject), encoding.GetBytes("M402-X90")
        }).ToArray();
        // The detection path must actually spot each marker embedded inside other bytes.
        foreach (byte[] marker in markers)
        {
            byte[] control = new byte[marker.Length + 2];
            Array.Copy(marker, 0, control, 1, marker.Length);
            if (!Contains(control, marker)) throw new InvalidOperationException("Plaintext detector control failed.");
        }
        return markers;
    }

    internal static long RequireNoPlaintext(string path, bool activeWal)
    {
        long walBytes = new FileInfo(path + "-wal").Length;
        if (activeWal ? walBytes <= 32 : walBytes != 0)
            throw new InvalidOperationException("Unexpected WAL length during the ciphertext scan.");

        foreach (string suffix in new[] { "", "-wal", "-shm" })
        {
            using var file = new FileStream(path + suffix, FileMode.Open, FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete);
            if (suffix != "-wal" && file.Length == 0)
                throw new InvalidOperationException("DB or SHM was empty during the ciphertext scan.");
            int overlap = Markers.Max(m => m.Length) - 1;
            var block = new byte[65536 + overlap];
            int retained = 0, read;
            while ((read = file.Read(block, retained, 65536)) > 0)
            {
                int length = retained + read;
                if (Markers.Any(marker => Contains(block, marker, length)))
                    throw new InvalidOperationException("A synthetic plaintext marker was present in an index file.");
                retained = Math.Min(length, overlap);
                Buffer.BlockCopy(block, length - retained, block, 0, retained);
            }
        }
        return walBytes;
    }

    private static bool Contains(byte[] haystack, byte[] needle, int? validLength = null)
    {
        int last = (validLength ?? haystack.Length) - needle.Length;
        for (int i = 0; i <= last; i++)
        {
            i = Array.IndexOf(haystack, needle[0], i, last - i + 1);
            if (i < 0) return false;
            int match = 0;
            while (match < needle.Length && haystack[i + match] == needle[match]) match++;
            if (match == needle.Length) return true;
        }
        return false;
    }
}
