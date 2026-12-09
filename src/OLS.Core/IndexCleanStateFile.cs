using System;
using System.IO;
using System.Text;
using System.Threading;

namespace OLS.Core
{
    // Access through IndexOpenGate so the marker and database sidecars are inspected under the same gate.
    internal sealed class IndexCleanStateFile
    {
        private const FileShare InspectSharing = FileShare.ReadWrite | FileShare.Delete;
        private const int PublicationRetries = 3;
        private const int PublicationRetryDelayMs = 20;
        private readonly string _path;
        private readonly string _databasePath;
        private readonly string _generation;

        public IndexCleanStateFile(string directory, string databasePath, Guid generation)
        {
            _path = Path.Combine(directory, "clean_shutdown.state");
            _databasePath = databasePath;
            _generation = generation.ToString("N");
        }

        public bool IsClean()
        {
            try
            {
                using (var marker = File.Open(_path, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var reader = new StreamReader(marker, Encoding.ASCII))
                {
                    if (marker.Length > 128 || reader.ReadToEnd() != Format(clean: true)) return false;
                }

                return HasClosedWal();
            }
            catch (FileNotFoundException) { return false; }
            catch (DirectoryNotFoundException) { return false; }
        }

        public bool HasClosedWal()
        {
            try
            {
                using (var database = File.Open(_databasePath, FileMode.Open, FileAccess.Read, InspectSharing))
                using (var wal = File.Open(_databasePath + "-wal", FileMode.Open, FileAccess.Read, InspectSharing))
                using (var shm = File.Open(_databasePath + "-shm", FileMode.Open, FileAccess.Read, InspectSharing))
                    return database.Length > 0 && wal.Length == 0 && shm.Length > 0;
            }
            catch (FileNotFoundException) { return false; }
            catch (DirectoryNotFoundException) { return false; }
        }

        public void Publish(bool clean)
        {
            string temporaryPath = _path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    byte[] data = Encoding.ASCII.GetBytes(Format(clean));
                    stream.Write(data, 0, data.Length);
                    stream.Flush(flushToDisk: true);
                }

                for (int retry = 0; ; retry++)
                {
                    try
                    {
                        if (File.Exists(_path)) File.Replace(temporaryPath, _path, destinationBackupFileName: null);
                        else File.Move(temporaryPath, _path);
                        break;
                    }
                    catch (Exception error) when (retry < PublicationRetries &&
                        (error is IOException || error is UnauthorizedAccessException))
                    {
                        Thread.Sleep(PublicationRetryDelayMs);
                    }
                }
            }
            finally { File.Delete(temporaryPath); }
        }

        private string Format(bool clean) => "1\n" + (clean ? "clean" : "dirty") + "\n" + _generation + "\n";
    }
}
