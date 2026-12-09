using System;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;

namespace OLS.Core
{
    /// <summary>Identical policy parsing and identity in Outlook and the index process.</summary>
    public sealed class MailLabelPolicySnapshot
    {
        public const int ProtocolVersion = 1;
        private const string ClassifierVersion = "ols-label-classifier-1";
        private const int MaximumBytes = 1024 * 1024;
        private byte[]? sourceBytes;
        private static readonly MailLabelPolicySnapshot Default = new MailLabelPolicySnapshot(true, false);

        [DataContract]
        public sealed class Label
        {
            [DataMember(IsRequired = true)] public Guid TenantId { get; set; }
            [DataMember(IsRequired = true)] public Guid LabelId { get; set; }
        }

        [DataContract]
        private sealed class PolicyDocument
        {
            [DataMember(IsRequired = true)] public Label[]? Allowed { get; set; }
            [DataMember] public Label[]? Restricted { get; set; }
        }

        private MailLabelPolicySnapshot(bool valid, bool present, Label[]? allowed = null, Label[]? restricted = null)
        {
            IsValid = valid;
            IsPresent = present;
            Allowed = allowed ?? Array.Empty<Label>();
            Restricted = restricted ?? Array.Empty<Label>();
            if (!valid) { Fingerprint = ""; return; }
            var identity = ClassifierVersion + "\n" + (present ? "configured" : "default") + "\n" +
                Canonical(Allowed) + "\n" + Canonical(Restricted);
            using var sha256 = SHA256.Create();
            Fingerprint = BitConverter.ToString(sha256.ComputeHash(Encoding.UTF8.GetBytes(identity)))
                .Replace("-", "").ToLowerInvariant();
        }

        public bool IsValid { get; }
        public bool IsPresent { get; }
        public string Fingerprint { get; }
        public Label[] Allowed { get; }
        public Label[] Restricted { get; }

        public static string DefaultPath => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "OutlookLocalSearch", "label-policy.json");

        public static MailLabelPolicySnapshot Load(string path) => Load(path, null);

        public static MailLabelPolicySnapshot Load(string path, MailLabelPolicySnapshot? previous)
        {
            try
            {
                using var file = File.OpenRead(path);
                if (file.Length > MaximumBytes) return new MailLabelPolicySnapshot(false, true);
                using var content = new MemoryStream();
                var buffer = new byte[4096];
                int read;
                while ((read = file.Read(buffer, 0, buffer.Length)) != 0)
                {
                    if (content.Length + read > MaximumBytes) return new MailLabelPolicySnapshot(false, true);
                    content.Write(buffer, 0, read);
                }
                byte[] bytes = content.ToArray();
                if (previous?.sourceBytes != null && bytes.SequenceEqual(previous.sourceBytes)) return previous;
                content.Position = 0;
                var policy = (PolicyDocument?)new DataContractJsonSerializer(typeof(PolicyDocument)).ReadObject(content);
                if (policy?.Allowed == null || !Valid(policy.Allowed) || !Valid(policy.Restricted))
                    return new MailLabelPolicySnapshot(false, true);
                return new MailLabelPolicySnapshot(true, true, policy.Allowed, policy.Restricted) { sourceBytes = bytes };
            }
            catch (FileNotFoundException) { return Default; }
            catch (DirectoryNotFoundException) { return Default; }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException ||
                error is SerializationException || error is System.Xml.XmlException || error is FormatException ||
                error is System.Security.SecurityException)
            { return new MailLabelPolicySnapshot(false, true); }
        }

        private static bool Valid(Label[]? labels) => labels == null || Array.TrueForAll(labels,
            label => label != null && label.TenantId != Guid.Empty && label.LabelId != Guid.Empty);

        private static string Canonical(Label[] labels) => string.Join(",",
            labels.Select(label => label.TenantId.ToString("N") + ":" + label.LabelId.ToString("N"))
                .Distinct(StringComparer.Ordinal).OrderBy(key => key, StringComparer.Ordinal));
    }
}
