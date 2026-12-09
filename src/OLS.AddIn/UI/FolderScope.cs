using System;
using System.Linq;

namespace OLS.AddIn
{
    internal enum FolderScopeMode { AllSelected, SingleStore, CurrentFolder, PickedFolder }

    internal sealed class FolderTarget
    {
        internal FolderTarget(string storeId, string storeName, string entryId, string folderPath,
            bool isMailFolder, bool isExcluded = false, bool isPst = false)
        {
            StoreId = storeId;
            StoreName = storeName;
            FolderEntryId = entryId;
            FolderPath = (folderPath ?? string.Empty).Replace('\\', '/').TrimEnd('/');
            IsMailFolder = isMailFolder;
            IsExcluded = isExcluded;
            IsPst = isPst;

            var parts = FolderPath.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length > 0 && string.Equals(parts[0], StoreName, StringComparison.OrdinalIgnoreCase))
                parts = parts.Skip(1).ToArray();
            DisplayPath = string.Join(" › ", new[] { StoreName }.Concat(parts).Where(part => !string.IsNullOrEmpty(part)));
        }

        internal string StoreId { get; }
        internal string StoreName { get; }
        internal string FolderEntryId { get; }
        internal string FolderPath { get; }
        internal bool IsMailFolder { get; }
        internal bool IsExcluded { get; }
        internal bool IsPst { get; }
        internal string DisplayPath { get; }

        internal bool MatchesIdentity(FolderTarget other) =>
            other != null && StoreId == other.StoreId && FolderEntryId == other.FolderEntryId;

        internal static bool SameSearch(FolderTarget first, FolderTarget second) =>
            ReferenceEquals(first, second) || (first != null && first.MatchesIdentity(second) &&
                first.FolderPath == second.FolderPath && first.IsMailFolder == second.IsMailFolder &&
                first.IsExcluded == second.IsExcluded);
    }
}
