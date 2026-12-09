using System;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace OLS.AddIn
{
    [DataContract]
    internal sealed class FolderScopeSelection
    {
        [DataMember(Name = "Version", IsRequired = true)]
        private int version;

        [DataMember(IsRequired = true)]
        internal FolderScopeMode Mode { get; private set; }

        [DataMember(EmitDefaultValue = false)]
        internal string StoreId { get; private set; }

        [DataMember(EmitDefaultValue = false)]
        internal string FolderEntryId { get; private set; }

        [DataMember(EmitDefaultValue = false)]
        internal bool IncludeSubfolders { get; private set; }

        internal FolderScopeSelection(FolderScopeMode mode, string storeId, string folderEntryId, bool includeSubfolders)
        {
            version = 1;
            Mode = mode;
            StoreId = storeId;
            FolderEntryId = folderEntryId;
            IncludeSubfolders = includeSubfolders;
        }

        internal bool IsValid => version == 1 && Enum.IsDefined(typeof(FolderScopeMode), Mode) &&
            (Mode != FolderScopeMode.SingleStore || !string.IsNullOrEmpty(StoreId)) &&
            (Mode != FolderScopeMode.PickedFolder || (!string.IsNullOrEmpty(StoreId) && !string.IsNullOrEmpty(FolderEntryId)));
    }

    internal sealed class FolderScopePreferences
    {
        private const int MaximumBytes = 64 * 1024;
        private readonly string path;

        internal FolderScopePreferences(string profileDirectory)
        {
            path = Path.Combine(profileDirectory, "search-folder-scope.json");
        }

        internal FolderScopeSelection Read()
        {
            try
            {
                using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
                if (stream.Length == 0 || stream.Length > MaximumBytes) return null;
                var serializer = new DataContractJsonSerializer(typeof(FolderScopeSelection));
                var value = serializer.ReadObject(stream) as FolderScopeSelection;
                return value?.IsValid == true ? value : null;
            }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException || error is SerializationException)
            {
                return null;
            }
        }

        internal void Write(FolderScopeSelection value)
        {
            if (!value.IsValid) return;
            string temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    var serializer = new DataContractJsonSerializer(typeof(FolderScopeSelection));
                    serializer.WriteObject(stream, value);
                    if (stream.Length > MaximumBytes) return;
                    stream.Flush(true);
                }
                if (File.Exists(path)) File.Replace(temporary, path, null);
                else File.Move(temporary, path);
            }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException || error is SerializationException)
            {
                // A write failure leaves the current scope active for this session.
            }
            finally
            {
                try { File.Delete(temporary); }
                catch (Exception error) when (error is IOException || error is UnauthorizedAccessException) { }
            }
        }
    }
}
