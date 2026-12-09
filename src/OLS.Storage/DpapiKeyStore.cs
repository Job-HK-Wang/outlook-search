using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;

namespace OLS.Storage
{
    public static class DpapiKeyStore
    {
        public static byte[] LoadOrCreateForWriter(string keyFilePath, string databasePath)
        {
            try { return LoadForOfflineReader(keyFilePath); }
            catch (FileNotFoundException) { }
            catch (DirectoryNotFoundException) { }

            // The writer holds the profile gate while checking the DB and publishing its key.
            if (DatabaseExists(databasePath))
            {
                // A concurrent publisher can become visible between the two file checks.
                try { return LoadForOfflineReader(keyFilePath); }
                catch (FileNotFoundException ex) { throw new CryptographicException("Existing index is missing its key.", ex); }
                catch (DirectoryNotFoundException ex) { throw new CryptographicException("Existing index is missing its key.", ex); }
            }

            string fullPath = Path.GetFullPath(keyFilePath);
            Directory.CreateDirectory(Path.GetDirectoryName(fullPath)!);
            string temporary = fullPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            bool ownsTemporary = false;
            byte[] key = new byte[32];
            try
            {
                using (var rng = RandomNumberGenerator.Create()) rng.GetBytes(key);
                byte[] envelope = Transform(key, protect: true);
                using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    ownsTemporary = true;
                    stream.Write(envelope, 0, envelope.Length);
                    stream.Flush(true);
                }
                try { File.Move(temporary, fullPath); ownsTemporary = false; }
                catch (IOException) when (File.Exists(fullPath)) { return LoadForOfflineReader(fullPath); }
                return (byte[])key.Clone();
            }
            finally
            {
                Array.Clear(key, 0, key.Length);
                if (ownsTemporary) File.Delete(temporary);
            }
        }

        public static byte[] LoadForOfflineReader(string keyFilePath)
        {
            using var file = OpenPublishedKey(keyFilePath);
            if (file.Length <= 0 || file.Length > 65536) throw new CryptographicException("Invalid key envelope.");
            using var reader = new BinaryReader(file);
            return Transform(reader.ReadBytes((int)file.Length), protect: false);
        }

        private static FileStream OpenPublishedKey(string path)
        {
            // A concurrent atomic publish can briefly retain the destination handle.
            for (int attempt=0; ; attempt++)
            {
                try { return new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read); }
                catch (IOException ex) when (attempt < 3 && (ex.HResult & 0xffff) == 32)
                {
                    System.Threading.Thread.Sleep(20);
                }
            }
        }

        private static bool DatabaseExists(string path)
        {
            try { File.GetAttributes(path); return true; }
            catch (FileNotFoundException) { return false; }
            catch (DirectoryNotFoundException) { return false; }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct Blob { public int Length; public IntPtr Data; }

        private static byte[] Transform(byte[] data, bool protect)
        {
            var pin = GCHandle.Alloc(data, GCHandleType.Pinned);
            Blob output = default;
            try
            {
                var input = new Blob { Length = data.Length, Data = pin.AddrOfPinnedObject() };
                const int NoUi = 1;
                bool ok = protect
                    ? CryptProtectData(ref input, null, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, NoUi, out output)
                    : CryptUnprotectData(ref input, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, NoUi, out output);
                if (!ok) throw new CryptographicException("Windows could not process the profile key.",
                    new Win32Exception(Marshal.GetLastWin32Error()));
                if (!protect && output.Length != 32) throw new CryptographicException("Invalid profile key length.");
                byte[] result = new byte[output.Length];
                Marshal.Copy(output.Data, result, 0, result.Length);
                return result;
            }
            finally
            {
                if (output.Data != IntPtr.Zero)
                {
                    if (!protect)
                        for (int i = 0; i < output.Length; i++) Marshal.WriteByte(output.Data, i, 0);
                    LocalFree(output.Data);
                }
                pin.Free();
            }
        }

        [DllImport("crypt32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        private static extern bool CryptProtectData(ref Blob input, string? description, IntPtr entropy,
            IntPtr reserved, IntPtr prompt, int flags, out Blob output);
        [DllImport("crypt32.dll", ExactSpelling = true, SetLastError = true)]
        private static extern bool CryptUnprotectData(ref Blob input, IntPtr description, IntPtr entropy,
            IntPtr reserved, IntPtr prompt, int flags, out Blob output);
        [DllImport("kernel32.dll", ExactSpelling = true)]
        private static extern IntPtr LocalFree(IntPtr address);
    }
}
