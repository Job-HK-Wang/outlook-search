using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using OLS.Core;
using OLS.Protocol;
using OLS.Storage;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OLS.AddIn
{
    internal sealed class MailExtractor
    {
        private const string Tags = "http://schemas.microsoft.com/mapi/proptag/";
        private readonly Dictionary<string,string> _exchange = new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        private readonly ProbeLabelPolicy _policy;

        internal MailExtractor() : this(MailLabelPolicySnapshot.Load(MailLabelPolicySnapshot.DefaultPath)) { }

        internal MailExtractor(MailLabelPolicySnapshot snapshot) { _policy = new ProbeLabelPolicy(snapshot); }
        internal string PolicyFingerprint => _policy.Fingerprint;
        internal const int NotFound = unchecked((int)0x8004010F);

        internal static bool Denied(int code) => code == unchecked((int)0x80004004) ||
            code == unchecked((int)0x80070005) || code == unchecked((int)0x80040102);
        // Operation labels come only from literals at the COM call sites.
        internal static T Read<T>(string operation, Func<T> call)
        {
            long started = PaneTiming.StartStaCall();
            try { return call(); }
            catch (Exception error)
            {
                error.Data["OlsOutlookOperation"] = operation;
                throw;
            }
            finally { if (started != 0) PaneTiming.FinishStaCall(started); }
        }

        private static object[] Properties(Outlook.PropertyAccessor accessor, string operation, string[] tags)
        {
            var values = Read(operation, () => (object[])accessor.GetProperties(tags));
            for (int i = 0; i < values.Length; i++)
            {
                object value = values[i];
                int code = value is ErrorWrapper error ? error.ErrorCode : value is int number ? number : 0;
                if (Denied(code))
                {
                    var denied = new ProbeSecurityAbortException(code);
                    // All requested tags are fixed schema names, never mailbox values.
                    string tag = tags[i];
                    denied.Data["OlsOutlookOperation"] = operation + "." + tag.Substring(tag.LastIndexOf('/') + 1);
                    throw denied;
                }
            }
            return values;
        }

        internal static void Release(object owned)
        {
            if (owned != null && Marshal.IsComObject(owned)) Marshal.ReleaseComObject(owned);
        }

        internal sealed class Protection
        {
            internal LabelReason Reason;
            internal string Fingerprint;
            internal bool Eligible => Reason==LabelReason.PendingEmptyHeader || Reason==LabelReason.PendingUnlistedLabel;
            internal string State => Reason==LabelReason.Allowed?"ALLOWED":
                Reason==LabelReason.Restricted || Reason==LabelReason.EncryptedSmime || Reason==LabelReason.IrmOrPermission ||
                Reason==LabelReason.UnsupportedMessageClass?"RESTRICTED":"PENDING";
            internal byte[] SearchKey;
            internal string MessageId;
        }

        private readonly Dictionary<(string Store,string Entry), ManualDecision> decisions =
            new Dictionary<(string,string),ManualDecision>();
        internal ManualDecision Decision(string store,string entry) =>
            decisions.TryGetValue((store,entry),out var decision)?decision:null;
        internal void LoadDecisions(string store,IEnumerable<ManualDecision> rows)
        {
            foreach(var row in rows) decisions[(store,row.EntryId)]=row;
        }
        internal async Task ReadDecisions(string store,IMailSearchClient client,CancellationToken token)
        {
            var page=new DecisionPage {StoreId=store};
            while(true)
            {
                var rows=await client.CallAsync<DecisionPage,ManualDecision[]>("GetManualAllows",page,token);
                LoadDecisions(store,rows);
                if(rows.Length<500)return;
                page.AfterEntry=rows[rows.Length-1].EntryId;
            }
        }
        private readonly System.Runtime.CompilerServices.ConditionalWeakTable<MailIndexRecord,Protection> pendingMoves =
            new System.Runtime.CompilerServices.ConditionalWeakTable<MailIndexRecord,Protection>();
        internal Protection PendingMove(MailIndexRecord m) => pendingMoves.TryGetValue(m,out var p)?p:null;
        internal MailIndexRecord Unreadable(string store,string entry,string path) =>
            new MailIndexRecord {StoreId=store,EntryId=entry,FolderPath=path,IndexStatus="UNREADABLE",
                ClassificationState="PENDING",DecisionVersion=Decision(store,entry)?.Version,
                PolicyFingerprint=PolicyFingerprint,RevokeManualAllow=true};

        internal Protection EvaluateProtection(Outlook.MailItem item,bool needFingerprint=false)
        {
            string messageClass=Read("MailItem.MessageClass",()=>item.MessageClass);
            int permission=(int)Read("MailItem.Permission",()=>item.Permission);
            if(permission!=(int)Outlook.OlPermission.olUnrestricted)return new Protection {Reason=LabelReason.IrmOrPermission};
            bool signed=string.Equals(messageClass,"IPM.Note.SMIME.MultipartSigned",StringComparison.OrdinalIgnoreCase);
            if(!signed && !string.Equals(messageClass,"IPM.Note",StringComparison.OrdinalIgnoreCase))
                return new Protection {Reason=LabelReason.UnsupportedMessageClass};
            var pa=Read("MailItem.PropertyAccessor",()=>item.PropertyAccessor);
            try
            {
                const string labels="http://schemas.microsoft.com/mapi/string/{00020386-0000-0000-C000-000000000046}/msip_labels";
                const string alternate="http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/MSIP_Labels";
                var props=Properties(pa,"MailItem.GetProperties.Metadata",new[]{labels,Tags+"0x007D001F",alternate,Tags+"0x6E010003"});
                int? flags=props[3] is int raw && raw>=0?raw:(int?)null;
                bool absent=props[3] is ErrorWrapper w?w.ErrorCode==NotFound:props[3] is int hr && hr==NotFound;
                if(flags.HasValue && (flags.Value&1)!=0)return new Protection {Reason=LabelReason.EncryptedSmime};
                string named=PropertyText(props[0]),other=PropertyText(props[2]),headers=PropertyText(props[1]);
                var result=new Protection {Reason=_policy.ClassifyDetail(named,other,headers)};
                if(result.Reason!=LabelReason.Restricted)
                {
                    if(signed && (!flags.HasValue || (flags.Value&2)==0))result.Reason=LabelReason.UnknownSmimeFlags;
                    else if(!flags.HasValue && !absent)result.Reason=LabelReason.PendingUnknownProtection;
                }
                if(needFingerprint || result.Eligible)
                    result.Fingerprint=ProbeLabelPolicy.ComputeFingerprint(messageClass,permission,flags,named,other,headers);
                return result;
            }
            finally { Release(pa); }
        }

        internal MailIndexRecord Extract(Outlook.MailItem item,string store,string entry,string path)
        {
            var evaluation=EvaluateProtection(item);
            return ExtractEvaluated(item,store,entry,path,evaluation,Decision(store,entry)?.Fingerprint);
        }

        internal MailIndexRecord ExtractEvaluated(Outlook.MailItem item,string store,string entry,string path,
            Protection evaluation,string approved)
        {
            var decision=Decision(store,entry);
            bool granted=evaluation.Eligible && evaluation.Fingerprint==approved && approved!=null;
            var record=new MailIndexRecord { StoreId=store,EntryId=entry,FolderPath=path,ClassificationState=evaluation.State,
                DecisionVersion=decision?.Version??"",ManualAllowFingerprint=granted?approved:null,PolicyFingerprint=PolicyFingerprint,
                RevokeManualAllow=decision?.Fingerprint!=null && !granted && evaluation.State!="ALLOWED" };
            if(evaluation.State=="ALLOWED" || evaluation.Eligible)
            {
                var accessor=Read("MailItem.PropertyAccessor.MoveIdentity",()=>item.PropertyAccessor);
                try
                {
                    var ids=Properties(accessor,"MailItem.GetProperties.MoveIdentity",new[]{Tags+"0x300B0102",Tags+"0x1035001F"});
                    evaluation.SearchKey=ids[0] as byte[];
                    evaluation.MessageId=ids[1] as string;
                }
                finally { Release(accessor); }
            }
            if(evaluation.State!="ALLOWED" && !granted)
            {
                if(evaluation.Eligible)pendingMoves.Add(record,evaluation);
                return record;
            }
            record.SearchKey=evaluation.SearchKey;
            record.InternetMessageId=evaluation.MessageId;
            record.Subject=Read("MailItem.Subject", () => item.Subject) ?? "";
            record.ReceivedUtc=new DateTimeOffset(Read("MailItem.ReceivedTime", () => item.ReceivedTime).ToUniversalTime()).ToUnixTimeSeconds();
            record.SentUtc=new DateTimeOffset(Read("MailItem.SentOn", () => item.SentOn).ToUniversalTime()).ToUnixTimeSeconds();
            string html = Read("MailItem.BodyFormat", () => item.BodyFormat) == Outlook.OlBodyFormat.olFormatHTML ? Read("MailItem.HTMLBody", () => item.HTMLBody) : null;
            string body = Read("MailItem.Body", () => item.Body);
            var split = EmailBodyStripper.Strip(body,html);
            record.BodyTop=split.BodyTop;
            record.BodyQuoted=split.BodyQuoted;
            record.People=People(item);
            record.Attachments=Attachments(item,html);
            record.ClassificationState="ALLOWED";
            return record;
        }

        internal sealed class UnreadablePropertyException : Exception { }

        private static string PropertyText(object value)
        {
            if (value is string text) return text;
            if (value is ErrorWrapper error && error.ErrorCode == unchecked((int)0x8004010F)) return "";
            if (value is int code && code == unchecked((int)0x8004010F)) return "";
            throw new UnreadablePropertyException();
        }

        private MailPerson[] People(Outlook.MailItem item)
        {
            var people = new List<MailPerson>();
            var sender=Read("MailItem.Sender", () => item.Sender);
            try { if (sender != null) people.Add(Person(sender,"FROM")); }
            finally { Release(sender); }
            var recipients=Read("MailItem.Recipients", () => item.Recipients);
            try
            {
                for (int n=1;n<=Read("Recipients.Count", () => recipients.Count);n++)
                {
                    var recipient=Read("Recipients.Item", () => recipients[n]);
                    try
                    {
                        var address=Read("Recipient.AddressEntry", () => recipient.AddressEntry);
                        try
                        {
                            int type = Read("Recipient.Type", () => recipient.Type);
                            if (address != null && type >= 1 && type <= 3)
                                people.Add(Person(address,new[]{"TO","CC","BCC"}[type-1]));
                        }
                        finally { Release(address); }
                    }
                    finally { Release(recipient); }
                }
            }
            finally { Release(recipients); }
            return people.ToArray();
        }

        private MailPerson Person(Outlook.AddressEntry address,string role)
        {
            string smtp = Read("AddressEntry.Address", () => address.Address);
            if (string.Equals(Read("AddressEntry.Type", () => address.Type),"EX",StringComparison.OrdinalIgnoreCase))
            {
                string dn = smtp ?? "";
                if (dn.Length == 0 || !_exchange.TryGetValue(dn,out smtp))
                {
                    var pa = Read("AddressEntry.PropertyAccessor", () => address.PropertyAccessor);
                    try
                    {
                        var values = Properties(pa,"AddressEntry.GetProperties.Smtp",new[]{Tags+"0x39FE001F",Tags+"0x39FE001E"});
                        smtp = values[0] as string;
                        if (string.IsNullOrEmpty(smtp)) smtp = values[1] as string;
                    }
                    finally { Release(pa); }
                    if (string.IsNullOrEmpty(smtp))
                    {
                        var user=Read("AddressEntry.GetExchangeUser", () => address.GetExchangeUser());
                        try { if (user != null) smtp=Read("ExchangeUser.PrimarySmtpAddress", () => user.PrimarySmtpAddress); }
                        finally { Release(user); }
                    }
                    if (dn.Length != 0) _exchange[dn] = smtp ?? "";
                }
            }
            return new MailPerson {Role=role,DisplayName=Read("AddressEntry.Name", () => address.Name) ?? "",SmtpAddress=smtp ?? ""};
        }

        private static MailAttachment[] Attachments(Outlook.MailItem item,string html)
        {
            var list = new List<MailAttachment>();
            var attachments=Read("MailItem.Attachments", () => item.Attachments);
            try
            {
                for (int n=1;n<=Read("Attachments.Count", () => attachments.Count);n++)
                {
                    var attachment=Read("Attachments.Item", () => attachments[n]);
                    try
                    {
                        var pa=Read("Attachment.PropertyAccessor", () => attachment.PropertyAccessor);
                        try
                        {
                            var props=Properties(pa,"Attachment.GetProperties.Visibility",new[]{Tags+"0x7FFE000B",Tags+"0x3712001F"});
                            string cid=PropertyText(props[1]).Trim('<','>');
                            bool hidden = props[0] is bool yes ? yes : PropertyText(props[0]).Length != 0;
                            bool inline=hidden || cid.Length>0 && html != null &&
                                html.IndexOf("cid:"+cid,StringComparison.OrdinalIgnoreCase)>=0;
                            if (!inline) list.Add(new MailAttachment{Filename=Read("Attachment.FileName", () => attachment.FileName)});
                        }
                        finally { Release(pa); }
                    }
                    finally { Release(attachment); }
                }
            }
            finally { Release(attachments); }
            return list.ToArray();
        }
    }
}
