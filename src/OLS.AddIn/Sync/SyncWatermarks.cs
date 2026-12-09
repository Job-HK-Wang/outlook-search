using System;
using System.Collections.Generic;
using System.Linq;

namespace OLS.AddIn
{
    // Process-local coverage of completed scans. Persisted state remains the
    // restart boundary and is checked before trusting any cached coverage.
    internal sealed class SyncWatermarks
    {
        private readonly Dictionary<(string Store,string Folder), (string Path,long Durable,long Scanned)> confirmed =
            new Dictionary<(string,string), (string,long,long)>();
        private readonly Dictionary<(string Store,string Folder), (string Path,long Durable,long Scanned)> pending =
            new Dictionary<(string,string), (string,long,long)>();

        internal long? Effective(PaneArgs folder,long? durable)
        {
            var key = (folder.StoreId,folder.FolderEntryId);
            if (durable.HasValue && confirmed.TryGetValue(key,out var previous) &&
                previous.Durable == durable.Value && previous.Path == folder.FolderPath)
                return Math.Max(durable.Value,previous.Scanned);
            confirmed.Remove(key);
            return durable;
        }

        internal void DelayPersistence(PaneArgs folder,long durable) =>
            pending[(folder.StoreId,folder.FolderEntryId)] = (folder.FolderPath,durable,folder.WatermarkUtc);

        internal void Persisted(PaneArgs folder)
        {
            var key = (folder.StoreId,folder.FolderEntryId);
            confirmed.Remove(key);
            pending.Remove(key);
        }

        internal void CompletePass(bool complete)
        {
            if (complete)
                foreach (var entry in pending) confirmed[entry.Key] = entry.Value;
            pending.Clear();
        }

        internal void ForgetStore(string store)
        {
            foreach (var key in confirmed.Keys.Where(key => key.Store == store).ToArray()) confirmed.Remove(key);
            foreach (var key in pending.Keys.Where(key => key.Store == store).ToArray()) pending.Remove(key);
        }

        internal void RetainFolders(HashSet<(string Store,string Folder)> current)
        {
            foreach (var key in confirmed.Keys.Where(key => !current.Contains(key)).ToArray()) confirmed.Remove(key);
        }

        internal void Clear()
        {
            confirmed.Clear();
            pending.Clear();
        }
    }
}
