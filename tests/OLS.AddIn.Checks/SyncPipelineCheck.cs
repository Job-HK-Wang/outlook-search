using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using OLS.AddIn;
using OLS.Core;
using OLS.Protocol;
using OLS.Storage;

internal sealed class SyncPipelineCheck : IMailSearchClient
{
    // These managed Outlook interfaces expose only synthetic identities and never start Outlook.
    private sealed class FixtureObject : RealProxy
    {
        private readonly Func<string,object[],object> call;
        internal FixtureObject(Type type, Func<string,object[],object> call) : base(type) { this.call=call; }
        public override IMessage Invoke(IMessage message)
        {
            var method=(IMethodCallMessage)message;
            try { return new ReturnMessage(call(method.MethodName,method.Args),null,0,method.LogicalCallContext,method); }
            catch(Exception error) { return new ReturnMessage(error,method); }
        }
    }

    private readonly Assembly assembly=typeof(SearchCard).Assembly;
    private const BindingFlags Members=BindingFlags.Instance|BindingFlags.Public|BindingFlags.NonPublic;
    private object index, folder, mail;
    private long ticks;
    private int writes, removals, removalProgressBase, watermarkWrites, forcedRecords;
    private int? committedChanges;
    private bool rejectWrite;
    private MoveHit[] moveHits=Array.Empty<MoveHit>();
    private Action<MailIndexRecord[]> batchWritten;
    private bool dropIngestReply, retainIngestReceipt;
    private bool dropRemovalConfirmationReply;
    private int ingestCalls, ingestReceiptReads;
    private IngestReceiptRequest lastIngest;
    private IngestResult lastIngestResult;
    private Dictionary<string,FolderReconcilePlan> reconcilePlans;
    private Func<PaneArgs,string[]> removalCandidates;
    private Action<string[]> removalCommitted;
    private Action<string[]> locationsMarked;
    private Action<PaneArgs> planPrepared;
    private Func<PaneArgs,FolderReconcilePlan> confirmationPlan;
    private string[] confirmationMissing;
    private Action<PaneArgs> stateSaved;
    private OLS.Storage.MailIndexStatusInfo manualState;
    private string manualReceipt;
    private Func<SyncProgressSnapshot> snapshot;

    private object Proxy(string type,Func<string,object[],object> call) =>
        new FixtureObject(assembly.GetType("Microsoft.Office.Interop.Outlook."+type,true),call).GetTransparentProxy();

    private object Table(int size, string singleId = null)
    {
        int read=0;
        return Proxy("Table",(method,args)=>{
            if(method=="Sort") return null;
            if(method=="get_EndOfTable") return read==size;
            if(method=="GetNextRow")
            {
                string id=(++read).ToString();
                if (singleId!=null) id=singleId;
                return Proxy("Row",(op,values)=>op=="get_Item"
                    ? (string)values[0]=="LastModificationTime" ? (object)DateTime.Now : id
                    : Unexpected(op));
            }
            return Unexpected(method);
        });
    }

    private static object Unexpected(string method) => throw new InvalidOperationException("Unexpected fixture operation "+method);
    private static void Check(bool value,string code) { if (!value) throw new InvalidOperationException(code); }

    public Task<TResult> CallAsync<TArgs,TResult>(string method,TArgs args,CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        object response;
        switch(method)
        {
            case "GetMailIndexStatus":
                var query=(ManualRequest)(object)args;
                if(manualState!=null)manualState.ReceiptConfirmed=query.OperationId!=null && query.OperationId==manualReceipt;
                response=query.Locations.Select(x=>manualState??new OLS.Storage.MailIndexStatusInfo {StoreId=x.StoreId,EntryId=x.EntryId}).ToArray();break;
            case "CommitManualAllowBatch":
            case "RevokeManualAllowBatch":
                var transaction=(ManualRequest)(object)args;
                var changed=transaction.Messages.Single();
                manualState=new OLS.Storage.MailIndexStatusInfo { StoreId=changed.StoreId,EntryId=changed.EntryId,
                    ClassificationState=changed.ClassificationState,IndexStatus=changed.IndexStatus,Indexed=true,FolderMatches=true,
                    DecisionVersion="fixture",ManualAllowFingerprint=changed.ManualAllowFingerprint };
                manualReceipt=transaction.OperationId;
                if(method=="CommitManualAllowBatch")throw new System.IO.EndOfStreamException("fixture_lost_reply");
                response=new OLS.Storage.IngestResult();break;
            case "LocateMoves": response=moveHits;break;
            case "IngestBatch":
                ingestCalls++;
                if(rejectWrite) throw new InvalidOperationException("fixture_write_failure");
                var operation=(IngestOperationPayload)(object)args;
                var items=operation.ReadMessages<MailIndexRecord>();
                Check(items.Length<=50,"batch limit");
                batchWritten?.Invoke(items);
                writes+=items.Length;
                forcedRecords+=items.Count(mail=>mail.ForceReindex);
                ticks+=4000;
                lastIngest=new IngestReceiptRequest { OperationId=operation.OperationId, PayloadSha256=operation.PayloadSha256 };
                lastIngestResult=new IngestResult { ChangedCount=committedChanges };
                if(dropIngestReply) throw new System.IO.EndOfStreamException("fixture_ingest_reply_lost");
                response=lastIngestResult;break;
            case "GetIngestReceipt":
                ingestReceiptReads++;
                var request=(IngestReceiptRequest)(object)args;
                Check(request.OperationId==lastIngest.OperationId && request.PayloadSha256==lastIngest.PayloadSha256,
                    "receipt lookup used a different operation or digest");
                response=retainIngestReceipt ? lastIngestResult : null;
                break;
            case "SaveSyncState":
                watermarkWrites++;
                stateSaved?.Invoke((PaneArgs)(object)args);
                response=true;break;
            case "EndReconcilePass": case "AddReconcileEntryIds": response=true;break;
            case "BeginReconcileFolder": response=((PaneArgs)(object)args).FolderEntryId;break;
            case "PrepareReconcileFolder":
                var prepared=(PaneArgs)(object)args;
                response=prepared.ConfirmingRemovals ? confirmationPlan(prepared) : reconcilePlans[prepared.FolderEntryId];
                planPrepared?.Invoke(prepared);
                break;
            case "ReadReconcileMissing":
                var repair=(PaneArgs)(object)args;
                int missing = reconcilePlans == null ? 60 : reconcilePlans[repair.FolderEntryId].Missing;
                response=repair.ConfirmingRemovals ? confirmationMissing.Skip(repair.Offset).ToArray() :
                    Enumerable.Range(1,missing).Select(n=>n.ToString()).ToArray();
                break;
            case "ReadReconcileRemovalCandidates":
                var review=(PaneArgs)(object)args;
                int candidates = review.ConfirmingRemovals ? confirmationPlan(review).RemovalCandidates :
                    reconcilePlans == null ? 60 : reconcilePlans[review.FolderEntryId].RemovalCandidates;
                if (review.Offset==0) removalProgressBase=removals;
                response=removalCandidates?.Invoke(review) ??
                    Enumerable.Range(review.Offset+1,candidates-review.Offset).Select(n=>"gone"+n).ToArray();
                break;
            case "DeletePreparedReconcileEntries":
                var entries=((PaneArgs)(object)args).EntryIds;
                if (removalCandidates==null)
                    Check(snapshot().Completed==removals-removalProgressBase,"removal counted before acknowledgement");
                removalCommitted?.Invoke(entries);
                removals+=entries.Length;
                ticks+=4000;
                if (((PaneArgs)(object)args).ConfirmingRemovals && dropRemovalConfirmationReply)
                    throw new EndOfStreamException("fixture lost removal reply after commit");
                response=entries;break;
            case "MarkReconcileLocationsPending":
                var pending=((PaneArgs)(object)args).EntryIds;
                Check(pending.Length<=50,"pending location batch limit");
                locationsMarked?.Invoke(pending);
                response=pending.Length;break;
            default: throw new InvalidOperationException(method);
        }
        return Task.FromResult((TResult)response);
    }

    private object Invoke(string method,params object[] args) => index.GetType().GetMethod(method,Members).Invoke(index,args);

    private static void WaitWithDispatcher(Task task)
    {
        if(!task.IsCompleted)
        {
            var dispatcher=Dispatcher.CurrentDispatcher;
            var frame=new DispatcherFrame();
            task.GetAwaiter().OnCompleted(()=>dispatcher.BeginInvoke(new Action(()=>frame.Continue=false)));
            Dispatcher.PushFrame(frame);
        }
        task.GetAwaiter().GetResult();
    }

    private void Await(string method,params object[] args) => WaitWithDispatcher((Task)Invoke(method,args));

    private object AwaitResult(string method,params object[] args)
    {
        var task = (Task)Invoke(method,args);
        WaitWithDispatcher(task);
        return task.GetType().GetProperty("Result").GetValue(task);
    }

    private sealed class PipeFixture : IMailSearchClient
    {
        internal readonly List<string> Calls = new List<string>();
        internal Func<string,object> Reply;
        public Task<TResult> CallAsync<TArgs,TResult>(string method,TArgs args,CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            Calls.Add(method);
            return Task.FromResult((TResult)Reply(method));
        }
    }

    private void CheckPipeRecovery()
    {
        using (var stop = new CancellationTokenSource()) CheckPipeRecovery(stop);
    }

    private void CheckPipeRecovery(CancellationTokenSource stop)
    {
        var type = assembly.GetType("OLS.AddIn.WorkerTransport",true);
        var fixture = new PipeFixture();
        Func<CancellationToken,Task<IMailSearchClient>> connect = _ => Task.FromResult<IMailSearchClient>(fixture);
        var transport = (IMailSearchClient)Activator.CreateInstance(type,Members,null,
            new object[] {connect,stop.Token,17},null);
        bool Call(string method) => transport.CallAsync<object,bool>(method,new object(),CancellationToken.None).GetAwaiter().GetResult();

        int attempts = 0;
        fixture.Reply = method => method == "Handshake" ? (object)new WorkerHello {OutlookPid=17} :
            ++attempts <= 2 ? throw new System.IO.EndOfStreamException() : true;
        Check(Call("GetStatus"),"safe RPC recovered");
        Check(fixture.Calls.SequenceEqual(new[] {"GetStatus","Handshake","GetStatus","Handshake","GetStatus"}),
            "read retries verify peer and stay bounded");

        fixture.Calls.Clear();
        int committed = 0;
        fixture.Reply = method =>
        {
            if (method == "GetClearStoreReceipt") return committed == 1;
            committed++;
            throw new System.IO.EndOfStreamException();
        };
        try { Call("ClearStore"); throw new InvalidOperationException("lost write reply accepted"); }
        catch (System.IO.EndOfStreamException) { }
        Check(Call("GetClearStoreReceipt") && committed == 1,"uncertain write confirmed by receipt without replay");

        fixture.Calls.Clear();
        fixture.Reply = _ => throw new System.IO.EndOfStreamException();
        try { Call("ReadNextPage"); throw new Exception("lost page reply accepted"); }
        catch (InvalidOperationException error) when (error.Message == "unknown_cursor") { }
        Check(fixture.Calls.SequenceEqual(new[] {"ReadNextPage"}),"lost page must rebuild snapshot without replay");

        fixture.Calls.Clear();
        fixture.Reply = _ => throw new UnauthorizedAccessException();
        try { Call("GetStatus"); throw new InvalidOperationException("denial accepted"); }
        catch (UnauthorizedAccessException) { }
        Check(fixture.Calls.SequenceEqual(new[] {"GetStatus"}),"access denied must not reconnect");

        stop.Cancel();
        try { Call("GetStatus"); throw new InvalidOperationException("cancelled RPC accepted"); }
        catch (OperationCanceledException) { }
        Check(fixture.Calls.Count == 1,"lifetime cancellation stops all requests before connecting");
    }

    internal static void Run()
    {
        new SyncPipelineCheck().Exercise();
        SyncGovernorCheck.Run(typeof(SearchCard).Assembly);
    }

    private void CheckManualCommands(Type indexType)
    {
        var addin=assembly.GetType("OLS.AddIn.ThisAddIn",true);
        var capture=addin.GetMethod("CaptureSelection",BindingFlags.NonPublic|BindingFlags.Static);
        var command=Enum.Parse(assembly.GetType("OLS.AddIn.ManualCommand",true),"Index");
        string selected="first";
        int flags=0,bodyReads=0;
        bool allowContent=false;
        string messageClass="IPM.Note";
        object ScopeFolder()=>Proxy("MAPIFolder",(m,a)=>{
            switch(m)
            {
                case "get_StoreID":return "bench";
                case "get_EntryID":return "inbox";
                case "get_FolderPath":return "/Inbox";
                case "get_DefaultItemType":return Enum.ToObject(assembly.GetType("Microsoft.Office.Interop.Outlook.OlItemType"),0);
                case "get_Parent":return null;
                default:return Unexpected(m);
            }
        });
        object Mail(string id)=>Proxy("MailItem",(m,a)=>{
            switch(m)
            {
                case "get_EntryID":return id;
                case "get_Parent":return ScopeFolder();
                case "get_MessageClass":return messageClass;
                case "get_Permission":return Enum.ToObject(assembly.GetType("Microsoft.Office.Interop.Outlook.OlPermission"),0);
                case "get_PropertyAccessor":return Proxy("PropertyAccessor",(op,values)=>op=="GetProperties" ?
                    ((Array)values[0]).Length==4 ? new object[]{"","MSIP_Labels:","",flags} : new object[]{null,null}:Unexpected(op));
                default:
                    if(!allowContent)return Unexpected(m);
                    switch(m)
                    {
                        case "get_Subject":return "fixture";
                        case "get_Body":bodyReads++;return "fixture text";
                        case "get_SentOn":case "get_ReceivedTime":return DateTime.UtcNow;
                        case "get_BodyFormat":return Enum.ToObject(assembly.GetType("Microsoft.Office.Interop.Outlook.OlBodyFormat"),1);
                        case "get_Sender":return null;
                        case "get_Recipients":return Proxy("Recipients",(op,args)=>op=="get_Count"?0:Unexpected(op));
                        case "get_Attachments":return Proxy("Attachments",(op,args)=>op=="get_Count"?0:Unexpected(op));
                        default:return Unexpected(m);
                    }
            }
        });
        object Selection(int count)=>Proxy("Selection",(m,a)=>m=="get_Count"?(object)count:
            m=="get_Item"?Mail(selected):Unexpected(m));
        object Capture(object ctx)=>capture.Invoke(null,new[]{ctx,command});
        try {Capture(Selection(51));throw new Exception("51-item selection accepted");}
        catch(TargetInvocationException ex) when(ex.InnerException.GetType().Name=="ManualInputException"){}
        var chosen=Capture(Selection(1));
        selected="second";
        var inspector=Capture(Proxy("Inspector",(m,a)=>m=="get_CurrentItem"?Mail(selected):Unexpected(m)));
        string Id(object items)=>((OLS.Storage.MailLocation)((System.Collections.IList)items)[0]).EntryId;
        Check(Id(chosen)=="first" && Id(inspector)=="second","Explorer/Inspector ownership");
        var excluded=(Dictionary<string,HashSet<string>>)indexType.GetField("excludedFolderIds",Members).GetValue(index);
        excluded["bench"]=new HashSet<string>();
        var session=Proxy("NameSpace",(m,a)=>m=="GetItemFromID"?Mail((string)a[0]):Unexpected(m));
        indexType.GetField("session",Members).SetValue(index,session);
        string Execute(object targets,Func<string,bool> confirm)
        {
            var operation = (Task<string>)Invoke("ManageMail", command, targets, CancellationToken.None, confirm);
            WaitWithDispatcher(operation);
            return operation.GetAwaiter().GetResult();
        }
        int before=writes;
        Check(Execute(chosen,prompt=>{Check(prompt.Contains("空白 MSIP_Labels"),"empty-header reason");return false;})==null,"cancelled operation");
        Check(Execute(inspector,prompt=>{flags=1;return true;}).Contains("保護狀態已變更"),"changed after confirmation");
        Check(Execute(Capture(Selection(1)),prompt=>{throw new Exception("encryption offered for approval");}).Contains("加密"),"encrypted message declined");
        messageClass="IPM.Note.SMIME.MultipartSigned";flags=0;
        Check(Execute(Capture(Selection(1)),prompt=>{throw new Exception("unproven signature offered for approval");}).Contains("純簽章"),"invalid signature flags");
        flags=2;
        Check(Execute(Capture(Selection(1)),prompt=>false)==null,"unrestricted signed-only message receives normal classification");
        Check(writes==before,"unexpected write during cancelled or blocked operation");
        messageClass="IPM.Note";flags=0;
        var committed=Execute(Capture(Selection(1)),prompt=>{allowContent=true;return true;});
        Check(bodyReads==1 && committed.Contains("可搜尋 1 封"),"lost commit reply and status recovery");
        allowContent=false;
        command=Enum.Parse(command.GetType(),"Revoke");
        var revocation=Execute(Capture(Selection(1)),prompt=>true);
        Check(revocation.Contains("已撤銷單封核准 1 封") && bodyReads==1,"revocation without reading body");
        manualState=null;
        Console.WriteLine("PASS frozen Explorer/Inspector targets, 51 rejected, cancel and protection changes, signed/encrypted classification, lost-reply recovery and revocation");
    }

    private void Exercise()
    {
        var type=assembly.GetType("OLS.AddIn.OutlookIndex",true);
        index=type.GetConstructors(Members).Single(c=>c.GetParameters().Length==1).Invoke(new object[]{this});
        CheckManualCommands(type);
        CheckPipeRecovery();
        var current=type.GetProperty("CurrentProgress",Members);
        snapshot=()=>(SyncProgressSnapshot)current.GetValue(index);
        var clock=new SyncProgressEstimator(()=>ticks,1000);
        type.GetField("estimator",Members).SetValue(index,clock);
        folder=Proxy("MAPIFolder",(name,args)=>{
            switch(name)
            {
                case "GetTable":return Table(60);
                case "get_StoreID":return "bench";
                case "get_EntryID":return "folder";
                case "get_FolderPath":return "/fixture";
                default:return Unexpected(name);
            }
        });
        mail=Proxy("MailItem",(name,args)=>{
            if(name=="get_Parent") return folder;
            if(name=="get_MessageClass") return "IPM.Note";
            if(name=="get_Permission") return Enum.ToObject(assembly.GetType("Microsoft.Office.Interop.Outlook.OlPermission",true),1);
            return Unexpected(name);
        });
        bool invalidEntry = false;
        int invalidMoveOpens = 0;
        var session=Proxy("NameSpace",(name,args)=>{
            if(name=="GetFolderFromID")return folder;
            if(name!="GetItemFromID")return Unexpected(name);
            string id=(string)args[0];
            if(id=="old-move")
            {
                invalidMoveOpens++;
                throw new COMException("fixture_invalid_move",unchecked((int)0x80040107));
            }
            if(invalidEntry && (id=="1" || id.StartsWith("gone",StringComparison.Ordinal)))
                throw new COMException("fixture_invalid_entry",unchecked((int)0x80040107));
            if(id.StartsWith("gone",StringComparison.Ordinal))throw new COMException("fixture_missing",unchecked((int)0x8004010F));
            if(id=="60")return new object(); // A non-mail row still counts as processed.
            return mail;
        });
        type.GetField("session",Members).SetValue(index,session);
        var extractor=Activator.CreateInstance(assembly.GetType("OLS.AddIn.MailExtractor",true),true);
        var scope=new PaneArgs {StoreId="bench",FolderEntryId="folder",FolderPath="/fixture"};
        try
        {
            Invoke("BeginProgress",SyncPhase.Scanning,"重建索引中",55L,true,false,false,0L);
            Await("WarmFolder","bench","/fixture",folder,extractor,CancellationToken.None);
            Check(writes==59 && snapshot().Completed==60 && snapshot().DenominatorInvalidated,"warm inventory drift");
            Await("RepairMissingEntries",scope,60,extractor,CancellationToken.None);
            Check(writes==118 && snapshot().Phase==SyncPhase.RepairingMissing && snapshot().Total==60 &&
                snapshot().Completed==60 && !snapshot().DenominatorInvalidated,"separate reverse repair progress");
            Await("ApplyFolderRemovals",scope,60,CancellationToken.None,(long?)null);
            Check(removals==60 && snapshot().Phase==SyncPhase.ConfirmingRemovals && snapshot().Completed==60,"removal accounting");
            rejectWrite=true;
            try { Await("RepairMissingEntries",scope,60,extractor,CancellationToken.None); throw new Exception("Missing write failure"); }
            catch(InvalidOperationException error) when(error.Message=="fixture_write_failure") {}
            Check(snapshot().Completed==0,"failed write advanced progress");
            rejectWrite=false;
            invalidEntry=true;
            int before = writes;
            var repair = AwaitResult("RepairMissingEntries",scope,60,extractor,CancellationToken.None);
            Check(repair.ToString()=="DeferredInvalidEntry" && writes-before==58,
                "an invalid EntryID aborted healthy repairs or marked the folder complete");
            var removal = AwaitResult("ApplyFolderRemovals",scope,60,CancellationToken.None,(long?)null);
            Check(removal.ToString()=="DeferredInvalidEntry" && removals==60,
                "unconfirmed removal was committed for an invalid EntryID");
            Console.WriteLine("PASS invalid EntryID allows healthy repairs without advancing reconciliation or deleting unconfirmed rows");
            invalidEntry=false;
            CheckQuietFolder(type,extractor,value=>invalidEntry=value);
            CheckInvalidMove(extractor,()=>invalidMoveOpens);
            CheckLostIngestAcknowledgement(extractor);
            CheckDeferredReconciliation(type,extractor);
            CheckSupplementalReconciliation(type,extractor);
            CheckRetainedCandidates(type,extractor);
        }
        finally { Invoke("Dispose"); }
        Console.WriteLine("PASS isolated synthetic warm scan, changed inventory, reverse repair, deletions and failed batch acknowledgement");
    }

    private void CheckDeferredReconciliation(Type indexType, object extractor)
    {
        var dirty = (HashSet<(string,string)>)indexType.GetField("dirtyFolders",Members).GetValue(index);
        var consumed = (HashSet<(string,string)>)indexType.GetField("consumedDirtyFolders",Members).GetValue(index);
        var inventories = (List<(PaneArgs,bool)>)indexType.GetField("inventories",Members).GetValue(index);
        object Folder(string id) => Proxy("MAPIFolder",(method,args)=>{
            switch (method)
            {
                case "GetTable":return Table(0);
                case "get_StoreID":return "bench";
                case "get_EntryID":return id;
                case "get_FolderPath":return "/"+id;
                default:return Unexpected(method);
            }
        });
        indexType.GetField("session",Members).SetValue(index,Proxy("NameSpace",(method,args)=>{
            if (method=="GetFolderFromID") return Folder((string)args[0]);
            if (method=="GetItemFromID") throw new COMException("fixture_invalid_entry",unchecked((int)0x80040107));
            return Unexpected(method);
        }));
        reconcilePlans = new Dictionary<string,FolderReconcilePlan> {
            ["invalid"] = new FolderReconcilePlan {Missing=1},
            ["healthy"] = new FolderReconcilePlan(),
            ["blocked"] = new FolderReconcilePlan {RemovalCandidates=1}
        };
        var saved = new List<string>();
        stateSaved = args =>
        {
            saved.Add(args.FolderEntryId);
            dirty.Add((args.StoreId,args.FolderEntryId)); // A watch event during the save receipt remains pending.
        };

        void ResetInventories()
        {
            inventories.Clear();
            dirty.Clear();
            consumed.Clear();
            foreach (string id in new[] {"invalid","healthy","blocked"})
            {
                inventories.Add((new PaneArgs {StoreId="bench",FolderEntryId=id,FolderPath="/"+id},true));
                consumed.Add(("bench",id));
            }
        }
        object Reconcile(bool scansComplete) => AwaitResult("ReconcileInventories",extractor,CancellationToken.None,scansComplete);
        object Issues(object receipt) => receipt.GetType().GetField("Item1").GetValue(receipt);
        int DeferredFolders(object receipt) => (int)receipt.GetType().GetField("Item2").GetValue(receipt);
        var canBackOff = indexType.GetMethod("CanBackOffSync",BindingFlags.Static|BindingFlags.NonPublic);
        bool BackOff(bool settled, object issues, int dirtyCount, long changed, long events) =>
            (bool)canBackOff.Invoke(null,new object[] {settled,issues,dirtyCount,changed,events});
        try
        {
            ResetInventories();
            int previousRemovals = removals;
            var receipt = Reconcile(true);
            object deferred = Issues(receipt);
            Check(deferred.ToString()=="DeferredInvalidEntry" && DeferredFolders(receipt)==1,
                "soft-only reconciliation did not retain the invalid-entry reason");
            Check(saved.SequenceEqual(new[] {"healthy"}) && removals==previousRemovals &&
                !consumed.Contains(("bench","healthy")) && dirty.Contains(("bench","healthy")) &&
                consumed.Contains(("bench","invalid")) && consumed.Contains(("bench","blocked")),
                "healthy receipt, fresh watch, invalid watermark and unsafe deletion were not separated");

            ResetInventories();
            var mixed = Reconcile(false);
            Check(DeferredFolders(mixed)==1 && !BackOff(true,Issues(mixed),dirty.Count,0,0),
                "an incomplete scan was treated as a deferred invalid EntryID only");
            Check(BackOff(true,deferred,dirty.Count,0,0) && !BackOff(false,deferred,dirty.Count,0,0) &&
                !BackOff(true,deferred,dirty.Count,1,0) && !BackOff(true,deferred,dirty.Count,0,1),
                "deferred retry backoff ignored active writes, watch events or incomplete maintenance");

            var governor = indexType.GetField("resourceGovernor",Members).GetValue(index);
            var completePass = governor.GetType().GetMethod("CompletePass",Members);
            var nextPoll = governor.GetType().GetProperty("NextPollMilliseconds",Members);
            completePass.Invoke(governor,new object[] {false});
            completePass.Invoke(governor,new object[] {BackOff(true,deferred,dirty.Count,0,0)});
            Check((int)nextPoll.GetValue(governor)==120000,"soft-only pass did not give the Worker an idle window");
            completePass.Invoke(governor,new object[] {BackOff(true,deferred,dirty.Count,0,0)});
            Check((int)nextPoll.GetValue(governor)==180000,"repeated soft-only pass did not park");
        }
        finally
        {
            stateSaved = null;
            reconcilePlans = null;
            inventories.Clear();
            dirty.Clear();
            consumed.Clear();
        }
        Console.WriteLine("PASS deferred invalid EntryID backoff, incomplete scan guard, safe removal and watch retained after healthy receipt");
    }

    private void CheckSupplementalReconciliation(Type indexType,object extractor)
    {
        var dirty=(HashSet<(string,string)>)indexType.GetField("dirtyFolders",Members).GetValue(index);
        var consumed=(HashSet<(string,string)>)indexType.GetField("consumedDirtyFolders",Members).GetValue(index);
        var inventories=(List<(PaneArgs,bool)>)indexType.GetField("inventories",Members).GetValue(index);
        var retry=(Dictionary<(string,string),long>)indexType.GetField("reconcileRetryAfter",Members).GetValue(index);
        var watchRevision=indexType.GetField("watchRevision",Members);
        long initialRevision=(long)watchRevision.GetValue(index);
        var prepared=new List<string>();
        var saved=new List<string>();
        string[] destinations=Enumerable.Range(1,22).Select(number=>"destination"+number).ToArray();
        bool invalid=false, watchDuringPrepare=false, watchDuringVerification=false;
        int verified=0;

        void MarkDestinationDirty()
        {
            dirty.Add(("bench",destinations[0]));
            watchRevision.SetValue(index,(long)watchRevision.GetValue(index)+1);
        }
        object Folder(string id) => Proxy("MAPIFolder",(method,args)=>{
            if (method=="GetTable") return Table(0);
            if (method=="get_FolderPath") return "/"+id;
            return Unexpected(method);
        });
        indexType.GetField("session",Members).SetValue(index,Proxy("NameSpace",(method,args)=>{
            if (method=="GetFolderFromID") return Folder((string)args[0]);
            if (method!="GetItemFromID") return Unexpected(method);
            Check(destinations.All(prepared.Contains),"deletion checked before all supplemental destinations were verified");
            verified++;
            if (watchDuringVerification) MarkDestinationDirty();
            throw new COMException("fixture_removal_check",invalid && (string)args[0]=="gone1"
                ? unchecked((int)0x80040107) : unchecked((int)0x8004010F));
        }));
        planPrepared=args=>{
            prepared.Add(args.FolderEntryId);
            if (watchDuringPrepare && args.FolderEntryId==destinations[destinations.Length-1])
                MarkDestinationDirty();
        };
        stateSaved=args=>saved.Add(args.FolderEntryId);

        void Reset(bool requiredFull=true)
        {
            retry.Clear();
            inventories.Clear();
            dirty.Clear();
            consumed.Clear();
            prepared.Clear();
            saved.Clear();
            verified=0;
            reconcilePlans=new Dictionary<string,FolderReconcilePlan>();
            foreach (string id in new[] {"source","required"}.Concat(destinations))
            {
                bool full=id=="source" || id=="required" && requiredFull;
                inventories.Add((new PaneArgs {StoreId="bench",FolderEntryId=id,FolderPath="/"+id},full));
                reconcilePlans.Add(id,new FolderReconcilePlan {RemovalCandidates=id=="source" ? 1 : 0});
                if (full) consumed.Add(("bench",id));
            }
        }
        string Reconcile()
        {
            object value=AwaitResult("ReconcileInventories",extractor,CancellationToken.None,true);
            return value.GetType().GetField("Item1").GetValue(value).ToString();
        }
        try
        {
            invalid=true;
            int removalsBefore=removals;
            for (int pass=0;pass<2;pass++)
            {
                Reset(requiredFull:pass==0);
                Check(Reconcile()=="DeferredInvalidEntry" && verified==(pass==0 ? 1 : 0) &&
                    destinations.All(prepared.Contains) && removals==removalsBefore &&
                    saved.SequenceEqual(pass==0 ? new[] {"required"} : Array.Empty<string>()) &&
                    dirty.Contains(("bench","source")) &&
                    consumed.Contains(("bench","source")) && !consumed.Contains(("bench","required")),
                    "late invalid deletion wrote supplemental state or lost required evidence and retry state");
                Check(inventories.Where(entry=>!entry.Item2).All(entry=>!entry.Item1.LastFullReconcileUtc.HasValue),
                    "a supplemental verification was stamped as required reconciliation");
            }

            Reset();
            reconcilePlans["source"].RemovalCandidates=2;
            var confirmed = new List<string>();
            removalCommitted=entries=>confirmed.AddRange(entries);
            Check(Reconcile()=="DeferredInvalidEntry" && verified==1 && confirmed.SequenceEqual(new[] {"gone2"}) &&
                dirty.Contains(("bench","source")) && saved.SequenceEqual(new[] {"required"}),
                "an invalid candidate was removed, blocked a verified candidate, or advanced source evidence");
            removalCommitted=null;
            removalsBefore++;

            invalid=false;
            var retries=(IDictionary)indexType.GetField("invalidRemovalRetryAfter",Members).GetValue(index);
            retries[("bench","source","gone1")]=0L;
            Reset();
            reconcilePlans[destinations[0]].RemovalCandidates=1;
            Check(Reconcile()=="None" && verified==2 && removals==removalsBefore+2 &&
                saved.SequenceEqual(new[] {"source","required"}),
                "verified supplemental deletion did not commit independently from required evidence");

            watchDuringPrepare=true;
            Reset();
            Check(Reconcile()=="Other" && verified==0 && removals==removalsBefore+2 &&
                saved.SequenceEqual(new[] {"required"}) && dirty.Contains(("bench",destinations[0])),
                "stale supplemental evidence allowed deletion or lost pending watch work");
            watchDuringPrepare=false;
            watchDuringVerification=true;
            Reset();
            Check(Reconcile()=="Other" && verified==1 && removals==removalsBefore+2 &&
                saved.SequenceEqual(new[] {"required"}) && dirty.Contains(("bench",destinations[0])),
                "destination change after the precheck allowed deletion from previously verified evidence");
        }
        finally
        {
            planPrepared=null;
            stateSaved=null;
            removalCommitted=null;
            reconcilePlans=null;
            retry.Clear();
            inventories.Clear();
            dirty.Clear();
            consumed.Clear();
            watchRevision.SetValue(index,initialRevision);
        }
        Console.WriteLine("PASS 22 supplemental inventories avoid durable state while required evidence and deletion guards remain");
    }

    private void CheckRetainedCandidates(Type indexType,object extractor)
    {
        const string source="retained-source", destination="retained-destination";
        var dirty=(HashSet<(string,string)>)indexType.GetField("dirtyFolders",Members).GetValue(index);
        var consumed=(HashSet<(string,string)>)indexType.GetField("consumedDirtyFolders",Members).GetValue(index);
        var inventories=(List<(PaneArgs,bool)>)indexType.GetField("inventories",Members).GetValue(index);
        var watchRevision=indexType.GetField("watchRevision",Members);
        long initialRevision=(long)watchRevision.GetValue(index);
        var governor=indexType.GetField("resourceGovernor",Members).GetValue(index);
        var completePass=governor.GetType().GetMethod("CompletePass",Members);
        var nextPoll=governor.GetType().GetProperty("NextPollMilliseconds",Members);
        var canBackOff=indexType.GetMethod("CanBackOffSync",BindingFlags.Static|BindingFlags.NonPublic);
        var prepared=new List<string>();
        var deleted=new List<string>();
        var opens=new List<string>();
        var invalidIds=Enumerable.Range(1,181).Select(number=>"invalid-"+number).ToArray();
        const string retained="retained", freshInvalid="new-invalid", missing="confirmed-missing", held="mixed-missing",
            returned="second-table-returned", reopened="second-open-returned",
            stableMove="stable-move", movedBack="moved-back", movedAgain="moved-again", nonMailId="appointment";
        var quietCandidates=invalidIds.Concat(new[] {retained}).ToArray();
        string[] candidates=quietCandidates;
        bool splitPages=false;
        int sourceScans=0;
        int secondInventories=0;
        bool invalidateConfirmation=false;
        bool checkMoves=false;
        bool receivedInB=false;
        bool omitDestinationRow=false;
        const string newEntry = "1";
        int savedBefore=watermarkWrites;
        int deletesBefore=removals;
        var watches = (IDictionary)indexType.GetField("watches",Members).GetValue(index);
        var addEvent = Enum.Parse(assembly.GetType("OLS.AddIn.WatchedFolderChange",true),"Add");
        var traceField = indexType.GetField("folderRecheckTrace",Members);
        var traceType = traceField.FieldType;
        string tracePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"folder-recheck-fixture-"+Guid.NewGuid().ToString("N")+".jsonl");
        var outcome = Enum.Parse(assembly.GetType("OLS.AddIn.SyncCadenceOutcome",true),"DeferredRetainedRemovals");
        var plannedType = indexType.GetNestedType("PlannedFolder",BindingFlags.NonPublic);
        long past = DateTimeOffset.UtcNow.AddHours(-1).ToUnixTimeSeconds();
        var destinationArgs = new PaneArgs { StoreId="bench",FolderEntryId=destination,FolderPath="/"+destination };
        object destinationPlan = Activator.CreateInstance(plannedType,true);
        plannedType.GetField("Args",Members).SetValue(destinationPlan,destinationArgs);
        plannedType.GetField("State",Members).SetValue(destinationPlan,new FolderState {
            WatermarkUtc=past, LastFullReconcileUtc=past, BodyStripperVersion=EmailBodyStripper.Version, ReverseReconciled=true
        });

        object Folder(string id) => Proxy("MAPIFolder",(method,args)=>{
            switch (method)
            {
                case "GetTable":
                    if (id==source && ++sourceScans==2 && splitPages) return Table(1,returned);
                    return Table(id==destination && receivedInB && !omitDestinationRow ? 1 : 0);
                case "get_StoreID":return "bench";
                case "get_EntryID":return id;
                case "get_FolderPath":return "/"+id;
                default:return Unexpected(method);
            }
        });
        var live=Proxy("MailItem",(method,args)=>method=="get_Parent" ? Folder(source) : Unexpected(method));
        object MovedMail(string folder, string entry) => Proxy("MailItem",(method,args)=>method=="get_Parent"
            ? Folder(folder) : method=="get_EntryID" ? entry : Unexpected(method));
        var movedMail=MovedMail(destination,"destination-mail");
        var furtherMail=MovedMail(destination,"different-mail");
        var incoming = Proxy("MailItem",(method,args)=>{
            switch(method)
            {
                case "get_EntryID":return newEntry;
                case "get_Parent":return Folder(destination);
                case "get_MessageClass":return "IPM.Note";
                case "get_Permission":return Enum.ToObject(assembly.GetType("Microsoft.Office.Interop.Outlook.OlPermission"),0);
                case "get_PropertyAccessor":return Proxy("PropertyAccessor",(op,values)=>op=="GetProperties"
                    ? ((Array)values[0]).Length==4 ? new object[]{"","","",0} : new object[]{null,null}
                    : Unexpected(op));
                case "get_Subject":return "folder recheck fixture";
                case "get_Body":return "synthetic incoming message";
                case "get_ReceivedTime":case "get_SentOn":return DateTime.UtcNow;
                case "get_BodyFormat":return Enum.ToObject(assembly.GetType("Microsoft.Office.Interop.Outlook.OlBodyFormat"),1);
                case "get_Sender":return null;
                case "get_Recipients":return Proxy("Recipients",(op,values)=>op=="get_Count"?0:Unexpected(op));
                case "get_Attachments":return Proxy("Attachments",(op,values)=>op=="get_Count"?0:Unexpected(op));
                default:return Unexpected(method);
            }
        });
        indexType.GetField("session",Members).SetValue(index,Proxy("NameSpace",(method,args)=>{
            if (method=="GetFolderFromID") return Folder((string)args[0]);
            if (method=="CompareEntryIDs") return (string)args[0] == (string)args[1];
            if (method!="GetItemFromID") return Unexpected(method);
            string id=(string)args[0];
            opens.Add(id);
            if (id==nonMailId) return new object();
            if (id==newEntry && receivedInB) return incoming;
            if (id==retained || (id==reopened && sourceScans==2)) return live;
            if (id==stableMove) return movedMail;
            if (id==movedBack) return sourceScans==2 ? live : movedMail;
            if (id==movedAgain) return sourceScans==2 ? furtherMail : movedMail;
            if (id==missing || id==held || id==returned || id==reopened)
                throw new COMException("fixture_missing",unchecked((int)0x8004010F));
            if (id==freshInvalid || invalidIds.Contains(id))
                throw new COMException("fixture_invalid",unchecked((int)0x80040107));
            return Unexpected(method);
        }));
        confirmationPlan = _=>new FolderReconcilePlan {
            Missing=confirmationMissing?.Length ?? 0, RemovalCandidates=checkMoves ? 3 : 2
        };
        planPrepared=args=>{
            if (!args.ConfirmingRemovals) { prepared.Add(args.FolderEntryId); return; }
            Check(args.Total==1 && args.Batches==1 && sourceScans==2,"Second inventory was not complete and independent.");
            secondInventories++;
            if (invalidateConfirmation) Invoke("OnWatchedFolderChanged",("bench",source),addEvent);
        };
        removalCommitted=entries=>deleted.AddRange(entries);
        var marked=new List<string>();
        locationsMarked=entries=>marked.AddRange(entries);
        removalCandidates=args=>{
            Check(args.FolderEntryId==source,"candidate query used the wrong folder");
            if (args.ConfirmingRemovals) return checkMoves
                ? new[] {stableMove,movedBack,movedAgain} : new[] {held,reopened};
            // The first page exercises ordinary removals. The second puts a live item
            // next to three candidates that need an independent confirmation.
            int count=splitPages && args.Offset==0 && candidates.Length>4 ? candidates.Length-4 : candidates.Length-args.Offset;
            return candidates.Skip(args.Offset).Take(count).ToArray();
        };
        object Reconcile(bool scansComplete, Action scanB = null)
        {
            prepared.Clear();
            opens.Clear();
            sourceScans=0;
            dirty.Clear();
            consumed.Clear();
            inventories.Clear();
            inventories.Add((new PaneArgs {StoreId="bench",FolderEntryId=source,FolderPath="/"+source},true));
            if (scanB == null)
                inventories.Add((destinationArgs,false));
            else scanB();
            consumed.Add(("bench",source));
            reconcilePlans=new Dictionary<string,FolderReconcilePlan> {
                [source]=new FolderReconcilePlan {RemovalCandidates=candidates.Length},
                [destination]=new FolderReconcilePlan()
            };
            var receipt=AwaitResult("ReconcileInventories",extractor,CancellationToken.None,scansComplete);
            return receipt.GetType().GetField("Item1").GetValue(receipt);
        }
        bool HasIssue(object issues,string name) =>
            (Convert.ToInt32(issues) & Convert.ToInt32(Enum.Parse(issues.GetType(),name)))!=0;
        bool BackOff(object issues,bool settled=true,long changed=0,long events=0) =>
            (bool)canBackOff.Invoke(null,new object[] {settled,issues,dirty.Count,changed,events});
        void RequireUnresolved(object issues)
        {
            Check(HasIssue(issues,"DeferredInvalidEntry") && HasIssue(issues,"DeferredRetainedEntry") &&
                !HasIssue(issues,"Other"),"indexed candidate outcomes were not independently deferred");
            Check(prepared.SequenceEqual(new[] {source,destination}) && dirty.Contains(("bench",source)) &&
                consumed.Contains(("bench",source)) && !inventories[0].Item1.LastFullReconcileUtc.HasValue &&
                watermarkWrites==savedBefore,"candidate deferral skipped inventory or advanced durable evidence");
        }
        try
        {
            watches.Add(("bench",source),null);
            watches.Add(("bench",destination),null);
            traceField.SetValue(index,Activator.CreateInstance(traceType,Members,null,new object[] {tracePath},null));
            completePass.Invoke(governor,new object[] {false});
            object issues=Reconcile(true);
            RequireUnresolved(issues);
            Check(opens.SequenceEqual(quietCandidates) && removals==deletesBefore && marked.SequenceEqual(invalidIds) &&
                BackOff(issues) && !BackOff(issues,settled:false) &&
                !BackOff(issues,changed:1) && !BackOff(issues,events:1),
                "first mixed deferral removed entries or ignored cadence guards");
            completePass.Invoke(governor,new object[] {BackOff(issues)});
            Check((int)nextPoll.GetValue(governor)==120000,"mixed deferral did not allow an idle window");
            Invoke("RecordFolderRechecks",outcome,0L);

            issues=Reconcile(true);
            RequireUnresolved(issues);
            Check(opens.SequenceEqual(new[] {retained}) && removals==deletesBefore && marked.SequenceEqual(invalidIds),
                "unchanged invalid entries were reopened or live revalidation was skipped");
            completePass.Invoke(governor,new object[] {BackOff(issues)});
            Check((int)nextPoll.GetValue(governor)==180000,"repeating a quiet mixed deferral did not park");
            Invoke("RecordFolderRechecks",outcome,0L);

            long beforeSync = (long)governor.GetType().GetProperty("SyncRevision",Members).GetValue(governor);
            var incomingRecords = new List<MailIndexRecord>();
            committedChanges = 1;
            batchWritten = records => incomingRecords.AddRange(records);
            issues=Reconcile(true,()=>{
                receivedInB=true;
                Invoke("OnWatchedFolderChanged",("bench",destination),addEvent);
                Check(dirty.Contains(("bench",destination)) && !dirty.Contains(("bench",source)),
                    "B ItemAdd dirtied the wrong folder");
                Await("ScanFolder",destinationPlan,Folder(destination),extractor,CancellationToken.None);
            });
            var indexed = incomingRecords.Single();
            Check(indexed.EntryId==newEntry && indexed.FolderPath=="/"+destination && indexed.LocationVerified &&
                indexed.ClassificationState=="ALLOWED" && indexed.IndexStatus=="OK",
                "B did not submit its received eligible mail");
            Check((long)watchRevision.GetValue(index)==initialRevision+1 &&
                (long)governor.GetType().GetProperty("SyncRevision",Members).GetValue(governor)==beforeSync+1 &&
                HasIssue(issues,"DeferredInvalidEntry") && !HasIssue(issues,"Other") &&
                opens.SequenceEqual(new[]{newEntry,retained}) && removals==deletesBefore &&
                marked.SequenceEqual(invalidIds),
                "B ItemAdd or acknowledged ingestion reset A's invalid EntryID cooldown");
            Invoke("RecordFolderRechecks",outcome,1L);
            string[] TraceLines()
            {
                try
                {
                    // The fixture polls while the diagnostic writer is still
                    // appending. Share writes and only count complete records.
                    using var file = new FileStream(tracePath,FileMode.Open,FileAccess.Read,FileShare.ReadWrite);
                    using var reader = new StreamReader(file);
                    return reader.ReadToEnd().Split(new[] {Environment.NewLine},StringSplitOptions.RemoveEmptyEntries)
                        .Where(row => row.EndsWith("]}",StringComparison.Ordinal)).ToArray();
                }
                catch (IOException) { return Array.Empty<string>(); }
            }
            Check(SpinWait.SpinUntil(()=>TraceLines().Length==3,2000),"Anonymous recheck trace did not report all three passes");
            var recorded = TraceLines();
            string quiet = recorded.Single(row=>row.Contains("\"pass\":2,"));
            string changed = recorded.Single(row=>row.Contains("\"pass\":3,"));
            Check(quiet.Contains("\"candidates\":182,\"opens\":1,\"invalidOpens\":0,\"cached\":181") &&
                changed.Contains("\"watchResets\":0,\"commitResets\":0") && changed.Contains("\"invalidated\":0") &&
                changed.Contains("\"folder\":2,\"added\":1,\"changed\":0,\"removed\":0,\"commitReports\":1") &&
                changed.Contains("\"candidates\":182,\"opens\":1,\"invalidOpens\":0,\"cached\":181") &&
                !recorded.Any(row=>row.Contains(source) || row.Contains(destination) || row.Contains("invalid-")),
                "Anonymous recheck trace lost the A/B counts, cause, or privacy boundary");
            Console.WriteLine("PASS folder A/B: B ItemAdd and committed ingestion left A at 0/181 invalid ID reopens and 0 deletions");
            receivedInB=false;
            batchWritten=null;
            committedChanges=null;
            marked.Clear();
            savedBefore=watermarkWrites;

            // The positive control goes through the same watch callback without a database write.
            Invoke("OnWatchedFolderChanged",("bench",source),addEvent);
            issues=Reconcile(true);
            RequireUnresolved(issues);
            Check(opens.SequenceEqual(quietCandidates) && removals==deletesBefore,
                "a change in A did not expire that folder's cached evidence");

            var retries = (IDictionary)indexType.GetField("invalidRemovalRetryAfter",Members).GetValue(index);
            retries[("bench",source,invalidIds[0])] = 0L;
            issues=Reconcile(true);
            RequireUnresolved(issues);
            Check(opens.SequenceEqual(new[] {invalidIds[0],retained}) && removals==deletesBefore,
                "an expired candidate was not reopened independently of the other cached entries");

            candidates=invalidIds.Concat(new[] {freshInvalid,missing,held,returned,reopened,retained}).ToArray();
            splitPages=true;
            confirmationMissing=new[]{nonMailId};
            issues=Reconcile(true);
            RequireUnresolved(issues);
            Check(opens.SequenceEqual(new[] {freshInvalid,missing,held,returned,reopened,retained,nonMailId,held,reopened}) &&
                deleted.SequenceEqual(new[] {missing,held}) && removals==deletesBefore+2 && secondInventories==1,
                "A non-mail row blocked safe mixed removals or allowed an unrelated deletion.");
            confirmationMissing=null;

            candidates=new[] {freshInvalid,held,returned,reopened,retained};
            invalidateConfirmation=true;
            issues=Reconcile(true);
            Check(HasIssue(issues,"Other") && removals==deletesBefore+2 && secondInventories==2 &&
                opens.Count(entry=>entry==held)==1,
                "An Outlook folder change during the second inventory did not invalidate removals.");
            invalidateConfirmation=false;
            dropRemovalConfirmationReply=true;
            long epoch = (long)indexType.GetProperty("RevocationEpoch",Members).GetValue(index);
            try
            {
                Reconcile(true);
                throw new InvalidOperationException("An uncertain removal was accepted.");
            }
            catch (EndOfStreamException) { }
            finally { dropRemovalConfirmationReply=false; }
            Check(removals==deletesBefore+3 && secondInventories==3 && watermarkWrites==savedBefore &&
                (long)indexType.GetProperty("RevocationEpoch",Members).GetValue(index)>epoch,
                "An uncertain removal replayed the deletion, kept stale cards or advanced the watermark.");
            splitPages=false;

            candidates=new[] {retained};
            issues=Reconcile(true);
            Check(issues.ToString()=="DeferredRetainedEntry" && BackOff(issues) &&
                opens.SequenceEqual(candidates) && watermarkWrites==savedBefore,
                "a retained-only candidate was treated as completed or ineligible for quiet cadence");
            issues=Reconcile(false);
            Check(HasIssue(issues,"Other") && !BackOff(issues) && opens.Count==0 &&
                watermarkWrites==savedBefore && removals==deletesBefore+3,
                "an incomplete inventory allowed deletion, durable evidence or quiet cadence");

            checkMoves=true;
            splitPages=true;
            candidates=new[] {stableMove,movedBack,movedAgain,retained};
            issues=Reconcile(true);
            Check(issues.ToString()=="DeferredRetainedEntry" && secondInventories==4 &&
                opens.Count(entry=>entry==stableMove)==2 && deleted.Last()==stableMove &&
                removals==deletesBefore+4 && !deleted.Contains(movedBack) && !deleted.Contains(movedAgain),
                "Mixed moves did not require a complete second inventory and the same live destination.");

            confirmationMissing=new[]{retained};
            issues=Reconcile(true);
            var sourceKey = ("bench",source);
            long now = System.Diagnostics.Stopwatch.GetTimestamp();
            Check(HasIssue(issues,"DeferredRemovalConfirmation") && !HasIssue(issues,"Other") &&
                BackOff(issues) && secondInventories==5 && opens.Count(entry=>entry==stableMove)==1 &&
                removals==deletesBefore+4 && watermarkWrites==savedBefore &&
                (bool)Invoke("RemovalRecheckWaiting",sourceKey,now),
                "An unindexed mail row did not preserve incomplete evidence during the confirmation cooldown.");
            confirmationMissing=null;
            object sourcePlan = Activator.CreateInstance(plannedType,true);
            plannedType.GetField("Args",Members).SetValue(sourcePlan,
                new PaneArgs {StoreId="bench",FolderEntryId=source,FolderPath="/"+source});
            plannedType.GetField("State",Members).SetValue(sourcePlan,new FolderState {
                WatermarkUtc=past, BodyStripperVersion=EmailBodyStripper.Version
            });
            inventories.Clear();
            splitPages=false;
            Await("ScanFolder",sourcePlan,Folder(source),extractor,CancellationToken.None);
            Check(dirty.Contains(sourceKey) && inventories.Count==1 && !inventories[0].Item2,
                "A quiet poll reran a full inventory during the confirmation cooldown.");
            Invoke("OnWatchedFolderChanged",sourceKey,Enum.Parse(addEvent.GetType(),"Remove"));
            Check(!(bool)Invoke("RemovalRecheckWaiting",sourceKey,now),
                "An actual removal did not reopen the folder for reconciliation.");

            var key = ("bench",destination);
            dirty.Remove(key);
            consumed.Remove(key);
            inventories.Clear();
            opens.Clear();
            incomingRecords.Clear();
            batchWritten = records => incomingRecords.AddRange(records);
            receivedInB = true;
            omitDestinationRow = true; // Simulates a move with a modification date outside the scan window.
            Invoke("CaptureWatchedEntry",key,addEvent,incoming);
            Invoke("CaptureWatchedEntry",key,addEvent,incoming);
            Check(!dirty.Contains(key),"A recognized item-level event escalated to full-folder reconciliation.");
            Await("ScanFolder",destinationPlan,Folder(destination),extractor,CancellationToken.None);
            Check(opens.SequenceEqual(new[]{newEntry}) && incomingRecords.Single().LocationVerified && !inventories.Single().Item2,
                "Coalesced item-level events missed an old move or planned a full inventory.");

            var heldKey = ("bench","quiet-held-folder");
            long origin = System.Diagnostics.Stopwatch.GetTimestamp();
            long minute = 60 * System.Diagnostics.Stopwatch.Frequency;
            Invoke("ScheduleUnconfirmedRemovalRecheck",heldKey,origin);
            Check((bool)Invoke("RemovalRecheckWaiting",heldKey,origin + 5 * minute - 1) &&
                !(bool)Invoke("RemovalRecheckWaiting",heldKey,origin + 5 * minute),
                "Unconfirmed removals did not get a quiet polling window with a bounded retry.");
            foreach (int interval in new[] {15,30,60,60})
            {
                Invoke("ScheduleRemovalRecheck",heldKey,origin);
                Check((bool)Invoke("RemovalRecheckWaiting",heldKey,origin + interval * minute - 1) &&
                    !(bool)Invoke("RemovalRecheckWaiting",heldKey,origin + interval * minute),
                    "Held removals violated the bounded 15/30/60 minute schedule.");
                origin += interval * minute;
            }
            var native = assembly.GetType("OLS.AddIn.NativeFolderView",true);
            var readEntries = native.GetMethod("ReadImportEntries",BindingFlags.Static | BindingFlags.NonPublic);
            var readTiming = assembly.GetType("OLS.AddIn.CentralReadTiming",true);
            HashSet<string> ReadNamed(int size,string returnedId,string expectedId) => (HashSet<string>)readEntries.Invoke(null,
                new object[] {Table(size,returnedId),new HashSet<string> {expectedId},Activator.CreateInstance(readTiming,true),true});
            Check(ReadNamed(1,"wanted","wanted").SetEquals(new[]{"wanted"}) && ReadNamed(1,"extra","wanted")==null &&
                ReadNamed(2,"wanted","wanted")==null,"Named Outlook verification accessed columns or accepted an unexpected row.");
        }
        finally
        {
            watches.Remove(("bench",source));
            watches.Remove(("bench",destination));
            traceField.SetValue(index,null);
            batchWritten=null;
            committedChanges=null;
            removalCandidates=null;
            removalCommitted=null;
            planPrepared=null;
            confirmationPlan=null;
            confirmationMissing=null;
            reconcilePlans=null;
            inventories.Clear();
            dirty.Clear();
            consumed.Clear();
            watchRevision.SetValue(index,initialRevision);
            completePass.Invoke(governor,new object[] {false});
        }
        Console.WriteLine("PASS 181 invalid candidates paced, retained candidates rechecked and changed watch/deletion evidence stays guarded");
    }

    private void CheckQuietFolder(Type indexType,object extractor,Action<bool> setInvalidEntry)
    {
        var plannedType = indexType.GetNestedType("PlannedFolder",BindingFlags.NonPublic);
        long past = DateTimeOffset.UtcNow.AddHours(-1).ToUnixTimeSeconds();
        var args = new PaneArgs { StoreId="bench",FolderEntryId="folder",FolderPath="/fixture" };
        var state = new FolderState
        {
            WatermarkUtc=past,
            LastFullReconcileUtc=past,
            BodyStripperVersion=EmailBodyStripper.Version,
            ReverseReconciled=true
        };
        object plan = Activator.CreateInstance(plannedType,true);
        plannedType.GetField("Args",Members).SetValue(plan,args);
        plannedType.GetField("State",Members).SetValue(plan,state);
        var watches = (IDictionary)indexType.GetField("watches",Members).GetValue(index);
        var inventories = (List<(PaneArgs Args,bool Full)>)indexType.GetField("inventories",Members).GetValue(index);
        var unresolved = (HashSet<(string,string)>)indexType.GetField("unresolvedReconcileScans",Members).GetValue(index);
        // Watch events are covered by the scheduling tests. Keep the fixture's
        // existing folder watch registered without constructing a COM sink.
        var watchKey=("bench","folder");
        watches.Add(watchKey,null);
        try
        {
            int oldSubmitted=writes;
            int oldForced=forcedRecords;
            committedChanges=0;
            Await("ScanFolder",plan,folder,extractor,CancellationToken.None);
            Check(writes-oldSubmitted==59 && watermarkWrites==0 && forcedRecords==oldForced,
                "zero-change ingestion triggered durable progress");
            Check(args.WatermarkUtc>past,"no-op scan did not stage volatile coverage");

            bool failed = false;
            rejectWrite=true;
            try { Await("ScanFolder",plan,folder,extractor,CancellationToken.None); }
            catch (InvalidOperationException error) when (error.Message=="fixture_write_failure") { failed=true; }
            finally { rejectWrite=false; }
            Check(failed && watermarkWrites==0,"unacknowledged batch advanced the durable watermark");

            committedChanges=1;
            Await("ScanFolder",plan,folder,extractor,CancellationToken.None);
            Check(watermarkWrites==1,"confirmed changes did not advance the durable watermark");

            committedChanges=0;
            plannedType.GetField("Rescan",Members).SetValue(plan,true);
            Await("ScanFolder",plan,folder,extractor,CancellationToken.None);
            Check(watermarkWrites==2 && forcedRecords-oldForced==59,"explicit rescan skipped force-reindex acknowledgment");

            setInvalidEntry(true);
            plannedType.GetField("Rescan",Members).SetValue(plan,false);
            committedChanges=1;
            var submitted=new List<string>();
            batchWritten=records=>submitted.AddRange(records.Select(record=>record.EntryId));
            Await("ScanFolder",plan,folder,extractor,CancellationToken.None);
            Check(submitted.Count==58 && !submitted.Contains("1") && watermarkWrites==2 &&
                unresolved.Contains(watchKey) && inventories.Last().Full,
                "invalid raw EntryID created a placeholder or advanced durable coverage instead of requiring reconciliation");
        }
        finally
        {
            watches.Remove(watchKey);
            inventories.Clear();
            unresolved.Clear();
            setInvalidEntry(false);
            batchWritten=null;
            committedChanges=null;
        }
        Console.WriteLine("PASS quiet scanner, acknowledged writes, forced rebuild and unresolved raw EntryID");
    }

    private void CheckInvalidMove(object extractor,Func<int> opens)
    {
        var destination=new MailIndexRecord {
            StoreId="bench",EntryId="new-move",FolderPath="/fixture",
            SearchKey=new byte[] { 1, 2, 3 },InternetMessageId="fixture-message"
        };
        var batch=new List<MailIndexRecord> {destination};
        var submitted=new List<MailIndexRecord>();
        int before=opens();
        moveHits=new[] {new MoveHit {Index=0,StoreId="bench",EntryId="old-move"}};
        batchWritten=records=>submitted.AddRange(records);
        try
        {
            Await("CommitBatch",batch,CancellationToken.None,extractor);
            Check(opens()==before+1 && submitted.Count==1 && submitted[0].EntryId==destination.EntryId &&
                submitted[0].PreviousStoreId==null && submitted[0].PreviousEntryId==null &&
                submitted[0].PreviousDecisionVersion==null && submitted[0].ManualAllowFingerprint==null,
                "invalid old EntryID aborted the new entry or transferred the old identity or decision");
        }
        finally
        {
            moveHits=Array.Empty<MoveHit>();
            batchWritten=null;
        }
        Console.WriteLine("PASS old invalid EntryID retains the newly indexed destination without transferring identity or approval");
    }

    private void CheckLostIngestAcknowledgement(object extractor)
    {
        var batch=new List<MailIndexRecord> {new MailIndexRecord {StoreId="bench",EntryId="receipt-batch"}};
        int writesBefore=ingestCalls, readsBefore=ingestReceiptReads;
        dropIngestReply=true;
        retainIngestReceipt=true;
        committedChanges=1;
        try
        {
            Check((bool)AwaitResult("CommitBatch",batch,CancellationToken.None,extractor) && batch.Count==0 &&
                ingestCalls==writesBefore+1 && ingestReceiptReads==readsBefore+1,"known receipt should acknowledge exactly one write");
            batch.Add(new MailIndexRecord {StoreId="bench",EntryId="receipt-unknown"});
            retainIngestReceipt=false;
            try { Await("CommitBatch",batch,CancellationToken.None,extractor); throw new InvalidOperationException("unknown commit acknowledged"); }
            catch (System.IO.EndOfStreamException) { }
            Check(batch.Count==1 && ingestCalls==writesBefore+2 && ingestReceiptReads==readsBefore+2,
                "an unknown result must not replay or discard a batch");
        }
        finally
        {
            dropIngestReply=false;
            retainIngestReceipt=false;
            committedChanges=null;
        }
        Console.WriteLine("PASS confirmed and unknown lost ingestion replies never replay stale data");
    }
}
