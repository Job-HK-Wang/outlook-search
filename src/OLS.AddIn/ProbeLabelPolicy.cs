using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using OLS.Core;

namespace OLS.AddIn
{
    internal sealed class ProbeLabelPolicy
    {
        private readonly MailLabelPolicySnapshot _snapshot;
        internal ProbeLabelPolicy(MailLabelPolicySnapshot snapshot) { _snapshot = snapshot; }
        internal string Fingerprint => _snapshot.Fingerprint;
        internal bool Valid => _snapshot.IsValid;
        internal bool Present => _snapshot.IsPresent;
        private bool _invalid => !_snapshot.IsValid;
        private MailLabelPolicySnapshot.Label[] Allowed => _snapshot.Allowed;
        private MailLabelPolicySnapshot.Label[] Restricted => _snapshot.Restricted;

        internal static ProbeLabelPolicy Load(string path) => new ProbeLabelPolicy(MailLabelPolicySnapshot.Load(path));

        private static bool Contains(MailLabelPolicySnapshot.Label[] labels, Guid tenant, Guid id) =>
            labels != null && Array.Exists(labels, x => x.TenantId == tenant && x.LabelId == id);

        private static List<string> HeaderValues(string headers)
        {
            var values=new List<string>();
            using var reader=new StringReader(headers??"");
            string line, current=null;
            while ((line=reader.ReadLine())!=null)
            {
                if(line.StartsWith(" ") || line.StartsWith("\t"))
                {
                    if(current!=null)current+=" "+line.Trim();
                    continue;
                }
                if(current!=null)values.Add(current.Trim());
                current=null;
                if(line.Length==0)break;
                if(line.StartsWith("MSIP_Labels:",StringComparison.OrdinalIgnoreCase))
                    current=line.Substring("MSIP_Labels:".Length).Trim();
            }
            if(current!=null)values.Add(current.Trim());
            return values;
        }

        internal string Classify(string named,string alternate,string headers)
        {
            var reason=ClassifyDetail(named,alternate,headers);
            return reason==LabelReason.Allowed?"ALLOWED":reason==LabelReason.Restricted?"RESTRICTED":"PENDING";
        }

        internal LabelReason ClassifyDetail(string named,string alternate,string headers)
        {
            var lines=HeaderValues(headers);
            bool empty=lines.Any(v=>v.Length==0);
            var sources=new[]{named,alternate}.Concat(lines).Where(s=>!string.IsNullOrEmpty(s)).ToArray();
            bool contradictory=empty && sources.Length!=0, restricted=false,unknown=false,unlisted=false;
            var observed=new Dictionary<Guid,Dictionary<string,string>>();
            foreach(var source in sources)
            {
                var groups=new Dictionary<Guid,Dictionary<string,string>>();
                foreach(var token in source.Split(';').Select(s=>s.Trim()).Where(s=>s.Length>0))
                {
                    int eq=token.IndexOf('=');
                    var key=eq<0?Array.Empty<string>():token.Substring(0,eq).Trim().Split(new[]{'_'},4);
                    if(key.Length!=4 || !key[0].Equals("MSIP",StringComparison.OrdinalIgnoreCase) ||
                        !key[1].Equals("Label",StringComparison.OrdinalIgnoreCase) || !Guid.TryParse(key[2],out var id) || id==Guid.Empty)
                    { contradictory=true; continue; }
                    if(!groups.TryGetValue(id,out var fields))groups[id]=fields=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
                    string name=key[3],value=token.Substring(eq+1).Trim();
                    if(name.Equals("ContentBits",StringComparison.OrdinalIgnoreCase))
                    {
                        if(!uint.TryParse(value,NumberStyles.None,CultureInfo.InvariantCulture,out var bits))contradictory=true;
                        else { if((bits&8)!=0)restricted=true; value=bits.ToString(CultureInfo.InvariantCulture); }
                    }
                    if(name.Equals("SiteId",StringComparison.OrdinalIgnoreCase)||name.Equals("TenantId",StringComparison.OrdinalIgnoreCase))
                    {
                        name="Tenant";
                        if(Guid.TryParse(value,out var tenant) && tenant!=Guid.Empty)
                        { value=tenant.ToString("N"); if(Contains(Restricted,tenant,id))restricted=true; }
                        else contradictory=true;
                    }
                    if(fields.TryGetValue(name,out var previous) && !string.Equals(previous,value,StringComparison.OrdinalIgnoreCase))
                        contradictory=true;
                    fields[name]=value;
                }
                if(groups.Count==0)contradictory=true;
                foreach(var pair in groups)
                {
                    var f=pair.Value;
                    if(!observed.TryGetValue(pair.Key,out var all))observed[pair.Key]=all=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
                    foreach(var field in new[]{"Enabled","Tenant","ContentBits"})
                        if(f.TryGetValue(field,out var value))
                        {
                            if(all.TryGetValue(field,out var prior) && !string.Equals(value,prior,StringComparison.OrdinalIgnoreCase))contradictory=true;
                            all[field]=value;
                        }
                    if(!f.TryGetValue("Enabled",out var active)||!bool.TryParse(active,out var enabled)){contradictory=true;continue;}
                    if(!enabled)continue;
                    if(!f.TryGetValue("Tenant",out var t)||!Guid.TryParse(t,out var tenant)){contradictory=true;continue;}
                    if(!Contains(Allowed,tenant,pair.Key))
                    {
                        unlisted=true;
                        if(!f.ContainsKey("ContentBits"))unknown=true;
                    }
                }
            }
            if(restricted)return LabelReason.Restricted;
            if(_invalid)return LabelReason.PendingPolicyInvalid;
            if(contradictory)return LabelReason.PendingContradictory;
            if(unknown)return LabelReason.PendingUnknownProtection;
            if(unlisted)return LabelReason.PendingUnlistedLabel;
            return empty?LabelReason.PendingEmptyHeader:LabelReason.Allowed;
        }

        internal static string ComputeFingerprint(string messageClass,int permission,int? flags,string named,string alternate,string headers)
        {
            string Normalize(string value)=>string.Join(";",(value??"").Split(';').Select(s=>s.Trim())
                .Where(s=>s.Length!=0).OrderBy(s=>s,StringComparer.Ordinal));
            using var stream=new MemoryStream();
            using(var writer=new BinaryWriter(stream,new UTF8Encoding(false,true),true))
            {
                writer.Write("v1");writer.Write(messageClass.ToUpperInvariant());writer.Write(permission);
                writer.Write(flags.HasValue);if(flags.HasValue)writer.Write(flags.Value);
                writer.Write(Normalize(named));writer.Write(Normalize(alternate));
                var values=HeaderValues(headers).Select(Normalize).OrderBy(s=>s,StringComparer.Ordinal).ToArray();
                writer.Write(values.Length);foreach(var value in values)writer.Write(value);
            }
            using var sha=SHA256.Create();
            return "v1:"+BitConverter.ToString(sha.ComputeHash(stream.ToArray())).Replace("-","").ToLowerInvariant();
        }
    }

    internal enum LabelReason
    {
        Allowed, PendingEmptyHeader, PendingUnlistedLabel, PendingUnknownProtection, PendingContradictory,
        PendingPolicyInvalid, Restricted, IrmOrPermission, UnsupportedMessageClass, EncryptedSmime, UnknownSmimeFlags
    }
}
