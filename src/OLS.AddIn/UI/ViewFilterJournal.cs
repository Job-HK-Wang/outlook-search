using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;
using System.Threading;

namespace OLS.AddIn
{
    internal sealed class ViewFilterJournal
    {
        private readonly string gateName;
        private const int MaxBytes = 4 * 1024 * 1024;
        private readonly string profile;
        private readonly string path;
        internal bool RecoveryFileExists => File.Exists(path);

        [DataContract]
        internal sealed class Entry
        {
            [DataMember] internal string Profile;
            [DataMember] internal string Store;
            [DataMember] internal string Folder;
            [DataMember] internal string View;
            [DataMember] internal string Original;
            [DataMember] internal string Applied;
            [DataMember] internal string Pending;

            internal bool SameView(string store, string folder, string name) =>
                Store == store && Folder == folder && string.Equals(View, name, StringComparison.OrdinalIgnoreCase);
        }

        [DataContract]
        private sealed class Envelope
        {
            [DataMember] internal int Version = 1;
            [DataMember] internal string Ciphertext;
        }

        internal ViewFilterJournal(string profileId, string filePath = null)
        {
            if (string.IsNullOrEmpty(profileId)) throw new ArgumentException(nameof(profileId));
            profile = profileId;
            path = Path.GetFullPath(filePath ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OutlookLocalSearch", "active-view-filters.json"));
            using var identity = WindowsIdentity.GetCurrent();
            using var sha = SHA256.Create();
            var identityBytes = Encoding.UTF8.GetBytes(identity.User.Value + "|" + path.ToUpperInvariant());
            gateName = @"Global\OLS_ViewJournal_" + BitConverter.ToString(sha.ComputeHash(identityBytes)).Replace("-", "");
        }

        internal Entry[] Entries()
        {
            using var gate = EnterGate();
            return Read().Where(e => e.Profile == profile).ToArray();
        }

        internal bool Record(string store, string folder, string view, string original, string applied, string pending,
            bool newOwner = false)
        {
            using (EnterGate())
            {
                var entries = Read();
                var existing = entries.Find(e => e.Profile == profile && e.SameView(store, folder, view));
                if (newOwner && existing != null && !SameFilter(existing.Original, applied) &&
                    (SameFilter(existing.Applied, applied) || (existing.Pending != null && SameFilter(existing.Pending, applied))))
                    return false;
                entries.RemoveAll(e => e.Profile == profile && e.SameView(store, folder, view));
                entries.Add(new Entry { Profile = profile, Store = store, Folder = folder, View = view,
                    Original = original, Applied = applied, Pending = pending });
                Write(entries);
                return true;
            }
        }

        private static bool SameFilter(string left, string right) =>
            NativeFolderView.BareFilter(left) == NativeFolderView.BareFilter(right);

        internal void Remove(string store, string folder, string view)
        {
            using (EnterGate())
            {
                var entries = Read();
                if (entries.RemoveAll(e => e.Profile == profile && e.SameView(store, folder, view)) > 0)
                    Write(entries);
            }
        }

        private IDisposable EnterGate()
        {
            var mutex = new Mutex(false, gateName);
            try
            {
                try { if (!mutex.WaitOne(150)) throw new IOException("Filter journal busy."); }
                catch (AbandonedMutexException) { }
                return new JournalLease(mutex);
            }
            catch { mutex.Dispose(); throw; }
        }

        private sealed class JournalLease : IDisposable
        {
            private readonly Mutex mutex;
            internal JournalLease(Mutex mutex) => this.mutex = mutex;
            public void Dispose()
            {
                try { mutex.ReleaseMutex(); }
                finally { mutex.Dispose(); }
            }
        }

        private List<Entry> Read()
        {
            FileStream input;
            try { input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete); }
            catch (FileNotFoundException) { return new List<Entry>(); }
            catch (DirectoryNotFoundException) { return new List<Entry>(); }

            Envelope envelope;
            using (input)
            {
                if (input.Length <= 0 || input.Length > MaxBytes) throw new InvalidDataException("Invalid filter journal size.");
                envelope = (Envelope)new DataContractJsonSerializer(typeof(Envelope)).ReadObject(input);
            }
            if (envelope == null || envelope.Version != 1 || string.IsNullOrEmpty(envelope.Ciphertext))
                throw new InvalidDataException("Invalid filter journal envelope.");
            byte[] ciphertext;
            try { ciphertext = Convert.FromBase64String(envelope.Ciphertext); }
            catch (FormatException error) { throw new InvalidDataException("Invalid filter journal ciphertext.", error); }
            byte[] plaintext = ProtectedData.Unprotect(ciphertext, null, DataProtectionScope.CurrentUser);
            try
            {
                using var buffer = new MemoryStream(plaintext, false);
                var entries = (List<Entry>)new DataContractJsonSerializer(typeof(List<Entry>)).ReadObject(buffer);
                if (entries == null || entries.Any(e => e == null || string.IsNullOrEmpty(e.Profile) ||
                    string.IsNullOrEmpty(e.Store) || string.IsNullOrEmpty(e.Folder) || string.IsNullOrEmpty(e.View) ||
                    e.Original == null || e.Applied == null)) throw new InvalidDataException("Invalid filter journal entry.");
                return entries;
            }
            finally { Array.Clear(plaintext, 0, plaintext.Length); }
        }

        private void Write(List<Entry> entries)
        {
            using var buffer = new MemoryStream();
            new DataContractJsonSerializer(typeof(List<Entry>)).WriteObject(buffer, entries);
            byte[] plaintext = buffer.ToArray();
            byte[] ciphertext;
            try { ciphertext = ProtectedData.Protect(plaintext, null, DataProtectionScope.CurrentUser); }
            finally
            {
                Array.Clear(plaintext, 0, plaintext.Length);
                Array.Clear(buffer.GetBuffer(), 0, (int)buffer.Length);
            }

            string directory = Path.GetDirectoryName(path);
            Directory.CreateDirectory(directory);
            string temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var output = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    var envelope = new Envelope { Ciphertext = Convert.ToBase64String(ciphertext) };
                    new DataContractJsonSerializer(typeof(Envelope)).WriteObject(output, envelope);
                    if (output.Length > MaxBytes) throw new InvalidDataException("Filter journal is full.");
                    output.Flush(true);
                }
                if (File.Exists(path)) File.Replace(temporary, path, null); else File.Move(temporary, path);
            }
            finally { if (File.Exists(temporary)) File.Delete(temporary); }
        }
    }
}
