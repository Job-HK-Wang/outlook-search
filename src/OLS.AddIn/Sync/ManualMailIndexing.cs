using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Threading;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;
using OLS.Storage;
using static OLS.AddIn.MailExtractor;

namespace OLS.AddIn
{
    internal enum ManualCommand { Index, Revoke, Status }

    internal sealed class LockedMail : MailLocation
    {
        internal string FolderId;
        internal string Skip;
        internal Protection Evaluation;
        internal MailIndexStatusInfo Prior;
    }

    public sealed class DecisionPage
    {
        public string StoreId {get;set;}
        public string AfterEntry {get;set;}
    }

    public sealed class ManualRequest
    {
        public string OperationId {get;set;}
        public MailLocation[] Locations {get;set;}
        public MailIndexRecord[] Messages {get;set;}
    }

    public partial class ThisAddIn
    {
        internal void ManageMail(Office.IRibbonControl control,ManualCommand command)
        {
            if(_ending!=0 || sessionPaused || _busy || accessDenied || index?.Stopped==true)return;
            _busy=true;
            try
            {
                if(BenchmarkId!=null)throw new ManualInputException("請在真實信箱中管理郵件索引。");
                // Snapshot the callback's selection before yielding to Outlook's message loop.
                var locked=CaptureSelection(control.Context,command);
                _outlookDispatcher.BeginInvoke(new Action(()=>{_=ManageMailAsync(command,locked);}));
            }
            catch(Exception ex) { _busy=false;ManualError(ex); }
        }

        internal static List<LockedMail> CaptureSelection(object context,ManualCommand command)
        {
            var locked=new List<LockedMail>();
            try
            {
                if(context is Outlook.Selection selection)
                {
                    int count=Read("Selection.Count.Manual",()=>selection.Count);
                    if(count<1 || count>50 || (command==ManualCommand.Status && count!=1))
                        throw new ManualInputException(command==ManualCommand.Status?"請單選一封郵件檢視狀態。":"請選取 1 至 50 封郵件。");
                    for(int i=1;i<=count;i++) Capture(Read("Selection.Item.Manual",()=>selection[i]));
                }
                else if(context is Outlook.Inspector inspector)Capture(Read("Inspector.CurrentItem.Manual",()=>inspector.CurrentItem));
                else throw new ManualInputException("請從郵件清單或單封閱讀視窗執行。");
            }
            finally { Release(context); }
            return locked;

            void Capture(object obj)
            {
                try
                {
                    if(!(obj is Outlook.MailItem mail)){locked.Add(new LockedMail{Skip="非郵件項目"});return;}
                    object parent=Read("MailItem.Parent.Manual",()=>mail.Parent);
                    try
                    {
                        if(!(parent is Outlook.MAPIFolder f)){locked.Add(new LockedMail{Skip="無法確認郵件位置"});return;}
                        locked.Add(new LockedMail {StoreId=Read("Folder.StoreID.Manual",()=>f.StoreID),
                            EntryId=Read("MailItem.EntryID.Manual",()=>mail.EntryID),FolderId=Read("Folder.EntryID.Manual",()=>f.EntryID),
                            FolderPath=Read("Folder.FolderPath.Manual",()=>f.FolderPath)});
                    }
                    finally {Release(parent);}
                }
                finally {Release(obj);}
            }
        }

        private async Task ManageMailAsync(ManualCommand command,List<LockedMail> locked)
        {
            var lifetime = _stop;
            try
            {
                if(_ending!=0 || sessionPaused || lifetime.IsCancellationRequested)return;
                if(ownedSession==null)ownedSession=Application.Session;
                string profile=ownedSession.CurrentProfileName;
                await Connect(profile);
                if(_ending!=0 || sessionPaused || lifetime.IsCancellationRequested)return;
                if(index==null)AssignIndex(new OutlookIndex(ownedSession,_client,ProfileId(profile),OutlookIsForeground));
                string result=await index.ManageMail(command,locked,lifetime.Token);
                if(_ending==0 && !lifetime.IsCancellationRequested && result!=null)MessageBox.Show(result,"本機搜尋 (OLS)");
            }
            catch(Exception ex){if(_ending==0 && !lifetime.IsCancellationRequested)ManualError(ex);}
            finally {if (ReferenceEquals(lifetime,_stop)) _busy=false;}
        }

        private void ManualError(Exception ex)
        {
            if(Denied(ex.HResult))StopOnDenial(ex);
            MessageBox.Show(ex is ManualInputException?ex.Message:Denied(ex.HResult)?"存取遭拒，已停止。":
                "操作未完成。錯誤碼 "+ex.HResult.ToString("X8"),"本機搜尋 (OLS)");
        }
    }

    internal sealed class ManualInputException : Exception
    {
        internal ManualInputException(string text):base(text){}
    }

    internal sealed partial class OutlookIndex
    {
        internal event Action<string[]> ManualMailChanged;

        private FolderTarget CurrentMailFolder(Outlook.MailItem mail)
        {
            object parent=Read("MailItem.Parent.CheckScope",()=>mail.Parent);
            try {return parent is Outlook.MAPIFolder f?FolderScopeWatcher.Snapshot(f,this).LastOrDefault():null;}
            finally {Release(parent);}
        }

        private bool EligibleFolder(FolderTarget f) => f!=null && f.IsMailFolder && !f.IsExcluded &&
            SearchableStores.Contains(f.StoreId) && !IsFolderExcluded(f.StoreId,f.FolderPath);

        private static string Explain(LabelReason reason)
        {
            switch(reason)
            {
                case LabelReason.Allowed:return "依目前規則允許";
                case LabelReason.PendingEmptyHeader:return "空白 MSIP_Labels 標頭";
                case LabelReason.PendingUnlistedLabel:return "未列名的未加密標籤";
                case LabelReason.PendingPolicyInvalid:return "標籤政策無法讀取或無效";
                case LabelReason.PendingContradictory:return "標籤資料矛盾或格式異常";
                case LabelReason.IrmOrPermission:return "郵件權限受限";
                case LabelReason.UnsupportedMessageClass:return "不支援或受保護的郵件類型";
                case LabelReason.Restricted:return "受限或加密標籤";
                case LabelReason.EncryptedSmime:return "S/MIME 加密郵件";
                case LabelReason.UnknownSmimeFlags:return "無法驗證純簽章";
                default:return "無法確認保護狀態";
            }
        }

        private void ReadLocked(LockedMail target,Action<Outlook.MailItem> action)
        {
            if(!SearchableStores.Contains(target.StoreId)){target.Skip="來源未勾選、未掛載或清理中";return;}
            object opened=null;
            try
            {
                opened=Read("NameSpace.GetItemFromID.Manual",()=>session.GetItemFromID(target.EntryId,target.StoreId));
                if(!(opened is Outlook.MailItem mail)){target.Skip="郵件已不存在";return;}
                var folder=CurrentMailFolder(mail);
                if(!EligibleFolder(folder)){target.Skip="資料夾已排除或來源已變更";return;}
                string id=Read("MailItem.EntryID.ManualVerify",()=>mail.EntryID);
                if(folder.StoreId!=target.StoreId || folder.FolderEntryId!=target.FolderId ||
                    folder.FolderPath!=NormalizeFolderPath(target.FolderPath) ||
                    (id!=target.EntryId && !Read("NameSpace.CompareEntryIDs.Manual",()=>session.CompareEntryIDs(id,target.EntryId))))
                {target.Skip="郵件位置已變更";return;}
                action(mail);
            }
            catch(COMException ex) when(ex.HResult==NotFound){target.Skip="郵件已不存在";}
            catch(UnreadablePropertyException){target.Skip="無法讀取保護屬性";}
            finally {Release(opened);}
        }

        internal async Task<string> ManageMail(ManualCommand command,List<LockedMail> selection,CancellationToken token,Func<string,bool> confirm=null)
        {
            EnsureScan(token);
            var targets=selection.Where(t=>t.Skip==null && !string.IsNullOrEmpty(t.EntryId))
                .GroupBy(t=>(t.StoreId,t.EntryId)).Select(g=>g.First()).ToList();
            if(targets.Count==0)return "沒有可處理的郵件。";
            var request=new ManualRequest{Locations=targets.Select(ToLocation).ToArray()};
            var states=await Rpc<ManualRequest,MailIndexStatusInfo[]>("GetMailIndexStatus",request,token);
            if (!await RefreshProtectionPolicyAsync()) return PolicyUnavailableMessage;
            var reader = Synthetic ? new MailExtractor() : new MailExtractor(policySnapshot);
            var policy = await ReadLabelPolicy(reader, token);
            if (!policy.CanIndex || policy.Fingerprint != reader.PolicyFingerprint)
                return PolicyUnavailableMessage;
            for(int n=0;n<targets.Count;n++)
            {
                var target=targets[n];target.Prior=states[n];
                ReadLocked(target,mail=>target.Evaluation=reader.EvaluateProtection(mail,true));
            }
            if(command==ManualCommand.Status)
            {
                var t=targets.Single();var db=t.Prior;
                bool visible=t.Skip==null && Searchable(db) && (t.Evaluation.State=="ALLOWED" ||
                    t.Evaluation.Eligible && t.Evaluation.Fingerprint==db.ManualAllowFingerprint);
                return "目前分類："+(t.Skip??Explain(t.Evaluation.Reason))+"\n索引狀態："+(db.Indexed?
                    db.Deleted?"已刪除":db.ClassificationState+" / "+db.IndexStatus:"尚未入庫")+
                    "\n資料夾相符："+(db.FolderMatches?"是":"否")+"\n單封核准："+(db.ManualAllowFingerprint!=null?"有":"無")+
                    "\n依目前條件可搜尋："+(visible?"是":"否");
            }
            bool revoke=command==ManualCommand.Revoke;
            foreach(var t in targets.Where(t=>t.Skip==null))
            {
                if(revoke && t.Prior.ManualAllowFingerprint==null)t.Skip=t.Evaluation.State=="ALLOWED"?"此信依目前規則可搜尋":"沒有單封核准";
                if(!revoke && t.Evaluation.State!="ALLOWED" && !t.Evaluation.Eligible)t.Skip=Explain(t.Evaluation.Reason);
            }
            var accepted=targets.Where(t=>t.Skip==null).ToArray();
            string Skips()=>string.Join("\n",selection.Where(t=>t.Skip!=null).GroupBy(t=>t.Skip).Select(g=>g.Key+"："+g.Count()+" 封"));
            var pending=accepted.Where(t=>!revoke && t.Evaluation.Eligible && t.Prior.ManualAllowFingerprint!=t.Evaluation.Fingerprint).ToArray();
            if(accepted.Length!=0 && (pending.Length!=0 || selection.Any(t=>t.Skip!=null)))
            {
                string summary="可直接處理："+(accepted.Length-pending.Length)+" 封\n"+
                    string.Join("\n",pending.GroupBy(t=>t.Evaluation.Reason).Select(g=>Explain(g.Key)+"，需單封核准："+g.Count()+" 封"));
                var prompt=summary+"\n"+Skips()+"\n確定僅在本機處理這次選取的郵件？";
                bool approved=confirm!=null ? confirm(prompt) : MessageBox.Show(prompt,"本機搜尋 (OLS)",
                    MessageBoxButtons.OKCancel,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.OK;
                if(!approved)return null;
            }
            EnsureScan(token);
            if (!await RefreshProtectionPolicyAsync()) return "保護原則已變更，請重新選取郵件。";
            reader = Synthetic ? new MailExtractor() : new MailExtractor(policySnapshot);
            var confirmedPolicy = await ReadLabelPolicy(reader, token);
            if (!confirmedPolicy.CanIndex || confirmedPolicy.Epoch != policy.Epoch ||
                confirmedPolicy.Fingerprint != reader.PolicyFingerprint)
                return "保護原則已變更，請重新選取郵件。";
            foreach(var group in targets.GroupBy(t=>t.StoreId))
                reader.LoadDecisions(group.Key,group.Select(t=>new ManualDecision {EntryId=t.EntryId,Version=t.Prior.DecisionVersion,
                    Fingerprint=t.Prior.ManualAllowFingerprint}));
            var records=new List<MailIndexRecord>();
            var withdrawals=new List<MailIndexRecord>();
            void Withdraw(LockedMail item,Protection now)
            {
                if(now.State=="ALLOWED" || (!Searchable(item.Prior) && item.Prior.ManualAllowFingerprint==null))return;
                withdrawals.Add(new MailIndexRecord { StoreId=item.StoreId,EntryId=item.EntryId,FolderPath=item.FolderPath,
                    ClassificationState=now.State,DecisionVersion=item.Prior.DecisionVersion,
                    PolicyFingerprint=reader.PolicyFingerprint,RevokeManualAllow=true });
            }
            foreach(var blocked in targets.Where(t=>!revoke && t.Skip!=null && t.Evaluation!=null && !t.Evaluation.Eligible))
                Withdraw(blocked,blocked.Evaluation);
            var slice=System.Diagnostics.Stopwatch.StartNew();
            foreach(var target in accepted)
            {
                await YieldIfNeeded(slice,token);
                ReadLocked(target,mail=>{
                    var now=reader.EvaluateProtection(mail,true);
                    if(now.Reason!=target.Evaluation.Reason || now.Fingerprint!=target.Evaluation.Fingerprint)
                    {target.Skip="保護狀態已變更，請重新選取";Withdraw(target,now);return;}
                    records.Add(reader.ExtractEvaluated(mail,target.StoreId,target.EntryId,target.FolderPath,now,
                        !revoke && now.Eligible?now.Fingerprint:null));
                });
            }
            if(withdrawals.Count>0)
            {
                foreach(var group in withdrawals.GroupBy(m=>m.StoreId))Revoke(group.Key,group.Select(m=>m.EntryId));
                var result=await Rpc<ProbeBatch,IngestResult>("IngestBatch",new ProbeBatch {Messages=withdrawals.ToArray(),Detailed=true},token);
                if (result.ChangedCount > 0) resourceGovernor.NoteSyncActivity();
            }
            if(records.Count==0)return Skips();
            if(!revoke)await LocateBatchMoves(records,reader,token,true);
            EnsureScan(token);
            if(records.Any(m=>!SearchableStores.Contains(m.StoreId)||IsFolderExcluded(m.StoreId,m.FolderPath)))
                return "來源或資料夾已變更，請重新選取。";
            request=new ManualRequest{OperationId=Guid.NewGuid().ToString("N"),Messages=records.ToArray()};
            try
            {
                var result=await Rpc<ManualRequest,IngestResult>(revoke?"RevokeManualAllowBatch":"CommitManualAllowBatch",request,token);
                if (result.ChangedCount > 0) resourceGovernor.NoteSyncActivity();
            }
            catch(Exception error) when(error is IOException || error is TimeoutException)
            { /* Query the durable receipt, even when a pipe response was lost. */ }
            var locations=records.Select(m=>new MailLocation {StoreId=m.StoreId,EntryId=m.EntryId,FolderPath=m.FolderPath}).ToArray();
            if(revoke)foreach(var g in records.Where(m=>m.ClassificationState!="ALLOWED").GroupBy(m=>m.StoreId))Revoke(g.Key,g.Select(m=>m.EntryId));
            MailIndexStatusInfo[] after;
            try {after=await Rpc<ManualRequest,MailIndexStatusInfo[]>("GetMailIndexStatus",new ManualRequest{
                OperationId=request.OperationId,Locations=locations},token);}
            catch(Exception error) when(error is IOException || error is TimeoutException){return "尚未確認提交，請稍後檢視索引狀態。";}
            int confirmed=0,ordinary=0;
            for(int i=0;i<after.Length;i++)
            {
                var db=after[i];var m=records[i];
                if(!db.ReceiptConfirmed || !db.FolderMatches || !db.Indexed || db.Deleted)continue;
                if(revoke && db.ManualAllowFingerprint==null && db.ClassificationState==m.ClassificationState)
                {confirmed++;if(Searchable(db))ordinary++;}
                if(!revoke && Searchable(db) && db.ManualAllowFingerprint==m.ManualAllowFingerprint)confirmed++;
            }
            if(!revoke && confirmed>0)
            {
                var affected=records.Select(m=>m.StoreId).Distinct().ToArray();
                Publish(ManualMailChanged,notify=>notify(affected),"Pane.ManualMailChanged");
            }
            return (revoke?"已撤銷單封核准 ":"已加入／更新，可搜尋 ")+confirmed+" 封。"+
                (ordinary>0?"\n此信依目前規則可搜尋："+ordinary+" 封。":"")+
                (confirmed<records.Count?"\n尚未確認提交或狀態已變更："+(records.Count-confirmed)+" 封。":"")+"\n"+Skips();
        }
        private static bool Searchable(MailIndexStatusInfo db)=>db.Indexed && !db.Deleted && db.FolderMatches &&
            db.IndexStatus=="OK" && db.ClassificationState=="ALLOWED";
        private static MailLocation ToLocation(LockedMail t)=>new MailLocation{StoreId=t.StoreId,EntryId=t.EntryId,FolderPath=t.FolderPath};
    }
}
