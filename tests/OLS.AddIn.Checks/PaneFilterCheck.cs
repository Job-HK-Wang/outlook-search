using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using Expression = System.Linq.Expressions.Expression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Threading;
using OLS.Protocol;
using OLS.Storage;
using OLS.AddIn;

internal sealed class PaneFilterCheck : IMailSearchClient
{
    private sealed class PictureReader : System.Windows.Forms.AxHost
    {
        private PictureReader() : base("") { }
        public static System.Drawing.Image Read(object picture) => GetPictureFromIPicture(picture);
    }
    private MailSearchRequest latest;
    private int serial;
    private int prepended;
    private int searchCount;
    private int nextPageCount;
    private int resultCount=80;
    private int? omittedEntry, firstFrameLimit;
    private string nextPageFault, searchFault;
    private CancellationToken lastSearchToken;
    private string[] peopleStores;
    internal int InitialCountSeen;
    internal bool Multiple, HideFirst;
    internal TaskCompletionSource<SearchPage> DelayNext;
    private TaskCompletionSource<SearchPage> delayNextPage;
    private SearchPage SyntheticPage(int first,int count)
    {
        var cards=Enumerable.Range(first-prepended,count).Where(i=>(!HideFirst || i!=0) && i!=omittedEntry)
            .Select(i=>new SearchCard {StoreId=latest?.StoreId??"bench",EntryId=i.ToString(),Subject="test",Snippet="",
                FolderPath=latest?.FolderPathExact??latest?.FolderPathPrefix}).ToArray();
        return new SearchPage {Items=cards,HasMore=Multiple && first+count<resultCount};
    }
    public Task<TResult> CallAsync<TArgs,TResult>(string method,TArgs args,CancellationToken cancellation)
    {
        object value=true;
        if(method=="Search")
        {
            searchCount++;
            lastSearchToken=cancellation;
            if(searchFault!=null)
            {
                string error=searchFault;searchFault=null;
                return Task.FromException<TResult>(new InvalidOperationException(error));
            }
            latest=((ProbeQuery)(object)args).Request;
            InitialCountSeen=latest.InitialCount??20;
            serial=Multiple?Math.Min(Math.Min(firstFrameLimit??resultCount,InitialCountSeen),resultCount):1;
            if(DelayNext!=null)
            {
                var waiting=DelayNext;DelayNext=null;
                return (Task<TResult>)(object)waiting.Task;
            }
            value=SyntheticPage(0,serial);
        }
        else if(method=="ReadNextPage")
        {
            nextPageCount++;
            if(nextPageFault!=null)
            {
                string error=nextPageFault;nextPageFault=null;
                return Task.FromException<TResult>(new InvalidOperationException(error));
            }
            int count=Math.Min(20,Math.Max(0,resultCount-serial));
            value=SyntheticPage(serial,count);serial+=count;
            if (delayNextPage != null)
            {
                var waiting = delayNextPage;
                delayNextPage = null;
                return (Task<TResult>)(object)waiting.Task;
            }
        }
        else if(method=="ResolvePeople")peopleStores=((PaneArgs)(object)args).StoreIds;
        if(typeof(TResult).IsArray)value=Array.CreateInstance(typeof(TResult).GetElementType(),0);
        return Task.FromResult((TResult)value);
    }

    private static void Drain()
    {
        var frame=new DispatcherFrame();
        var timer=new DispatcherTimer {Interval=TimeSpan.FromMilliseconds(460)};
        timer.Tick+=(s,e)=>{timer.Stop();frame.Continue=false;};
        timer.Start();
        Dispatcher.PushFrame(frame);
    }

    private const BindingFlags Instance = BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic;

    private static T Element<T>(object pane, string name) => (T)pane.GetType().GetField(name, Instance).GetValue(pane);

    private static void Run(object target, string name, params object[] args) =>
        target.GetType().GetMethod(name, Instance).Invoke(target, args);

    private static void Require(bool condition, string failure)
    {
        if (condition) return;
        Console.Error.WriteLine(failure);
        throw new InvalidOperationException(failure);
    }

    private static void CheckBoundedPaging(Assembly assembly)
    {
        var client=new PaneFilterCheck {Multiple=true,resultCount=50000};
        var index=assembly.GetType("OLS.AddIn.OutlookIndex",true).GetConstructors(Instance)
            .Single(c=>c.GetParameters().Length==1).Invoke(new object[] {client});
        var pane=(FrameworkElement)assembly.GetType("OLS.AddIn.SearchPane",true).GetConstructors(Instance).Single()
            .Invoke(new object[] {client,index,new Action<SearchCard>(_=>{}),new Action(()=>{})});
        var list=Element<ListBox>(pane,"list");
        var status=Element<TextBlock>(pane,"status");
        var statusPeer=new System.Windows.Automation.Peers.TextBlockAutomationPeer(status);
        var input=Element<TextBox>(pane,"input");
        var window=new Window {Content=pane,Width=470,Height=570,ShowActivated=false,ShowInTaskbar=false,
            Left=-15000,Top=-15000,WindowStartupLocation=WindowStartupLocation.Manual};
        Task More() => (Task)pane.GetType().GetMethod("More",Instance).Invoke(pane,null);
        void Complete(Task operation)
        {
            Drain();
            Require(operation.IsCompleted,"A paging operation did not finish.");
            operation.GetAwaiter().GetResult();
        }
        try
        {
            input.Text="bounded paging";Run(pane,"ActivatePane");window.Show();Drain();
            Require(status.Text.Length==0 && statusPeer.IsControlElement() && statusPeer.GetName()=="已顯示 20 封",
                "The first result count was visible or missing from UI Automation.");
            int searches=client.searchCount;
            Complete(More());
            Require(list.Items.Count==40 && client.nextPageCount==1 && client.searchCount==searches,
                "A usable cursor did not fetch exactly one page.");
            Require(status.Text.Length==0 && statusPeer.GetName()=="已顯示 40 封",
                "Paging displayed the count or left a stale UI Automation count.");

            list.SelectedIndex=6;
            client.omittedEntry=6;
            client.nextPageFault="unknown_cursor";
            Complete(More());
            Require(client.searchCount==searches+1 && client.nextPageCount==2 && client.InitialCountSeen==60 &&
                list.Items.Count==59 && ((SearchCard)list.SelectedItem).EntryId=="7" && Element<bool>(pane,"hasMore"),
                "An absent anchor in a large result set drove extra reads or lost the nearest surviving selection.");
            Require(list.Items.Cast<SearchCard>().Select(row=>row.EntryId).Distinct().Count()==list.Items.Count,
                "Replacing the snapshot duplicated a card.");

            client.firstFrameLimit=1;
            client.nextPageFault="stale_search";
            Complete(More());
            Require(client.searchCount==searches+2 && client.nextPageCount==3 && list.Items.Count==1 &&
                Element<bool>(pane,"hasMore"),"A frame-limited replacement speculatively read its next page.");
            var wheel=new MouseWheelEventArgs(Mouse.PrimaryDevice,Environment.TickCount,-120)
                {RoutedEvent=UIElement.PreviewMouseWheelEvent};
            list.RaiseEvent(wheel);
            Drain();
            Require(client.nextPageCount==4 && list.Items.Count==20,
                "Intentional downward scrolling at the end of a short replacement could not continue paging.");

            client.firstFrameLimit=null;
            client.omittedEntry=null;
            for(int id=list.Items.Count+1;id<=5020;id++)
                list.Items.Add(new SearchCard {StoreId="bench",EntryId=id.ToString(),Subject="test",Snippet=""});
            client.nextPageFault="unknown_cursor";
            Complete(More());
            Require(client.InitialCountSeen==5000 && list.Items.Count==5000 && client.nextPageCount==5 &&
                client.searchCount==searches+3,"Rebuilding a deeply paged list exceeded the replay limit.");
            Complete(More());
            Require(list.Items.Count==5020 && client.nextPageCount==6 && client.searchCount==searches+3,
                "The replay limit blocked ordinary paging beyond 5,000 rows.");

            var retained=list.Items[0];
            client.nextPageFault="stale_search";
            client.searchFault="stale_search";
            Complete(More());
            Require(ReferenceEquals(retained,list.Items[0]) && list.Items.Count==5020 &&
                client.searchCount==searches+4 && client.nextPageCount==7,
                "A superseded rebuild cleared the current cards or retried repeatedly.");

            TaskCompletionSource<SearchPage> DelayRebuild()
            {
                client.DelayNext=new TaskCompletionSource<SearchPage>(TaskCreationOptions.RunContinuationsAsynchronously);
                return client.DelayNext;
            }
            var delayed=DelayRebuild();
            var replay=More();
            var revokedToken=client.lastSearchToken;
            Run(index,"Revoke","bench",new[]{"0"});
            Require(revokedToken.IsCancellationRequested,"Revocation did not cancel the in-flight rebuild.");
            delayed.SetResult(new SearchPage {Items=new[]{new SearchCard {StoreId="bench",EntryId="0"}},HasMore=true});
            Complete(replay);
            Require(list.Items.Count==5019 && list.Items.Cast<SearchCard>().All(row=>row.EntryId!="0"),
                "A late rebuild restored a revoked card.");

            delayed=DelayRebuild();
            replay=More();
            var oldCriteriaToken=client.lastSearchToken;
            input.Text="new criteria";Drain();
            Require(oldCriteriaToken.IsCancellationRequested && client.latest.Query=="new criteria",
                "Changing criteria did not cancel the in-flight rebuild and start the new search.");
            delayed.SetResult(new SearchPage {Items=new[]{new SearchCard {StoreId="bench",EntryId="late"}},HasMore=false});
            Complete(replay);
            Require(list.Items.Count==20 && list.Items.Cast<SearchCard>().All(row=>row.EntryId!="late"),
                "A late paging response replaced the new search.");

            client.Multiple=false;
            client.HideFirst=true;
            input.Text="no matching results";Drain();
            Require(list.Items.Count==0 && status.Text=="沒有符合條件的郵件" && statusPeer.GetName()==status.Text,
                "The zero-results message was hidden or the prior count stayed in UI Automation.");
        }
        finally {window.Close();Run(pane,"Dispose");Run(index,"Dispose");}
        Console.WriteLine("PASS bounded paging replay, nearest anchor, manual continuation, supersession and cancellation");
    }

    private sealed class LostClearReply : IMailSearchClient
    {
        internal int ClearCalls, ReceiptCalls;
        internal bool Committed;
        internal string OperationId;

        public Task<TResult> CallAsync<TArgs, TResult>(string method, TArgs args, CancellationToken token)
        {
            var request = (StoreClearRequest)(object)args;
            if (method == "ClearStore")
            {
                ClearCalls++;
                OperationId = request.OperationId;
                return Task.FromException<TResult>(new EndOfStreamException());
            }
            Require(method == "GetClearStoreReceipt" && request.OperationId == OperationId, "Clear receipt used another operation ID.");
            ReceiptCalls++;
            return Task.FromResult((TResult)(object)Committed);
        }
    }

    private static void CheckLostClearReply(Assembly assembly)
    {
        var verify = assembly.GetType("OLS.AddIn.OutlookIndex", true).GetMethod("ReadStoreClearOutcome",
            BindingFlags.Static | BindingFlags.NonPublic);
        foreach (bool committed in new[] { true, false })
        {
            var client = new LostClearReply { Committed = committed };
            var request = new StoreClearRequest { StoreId = "fixture", OperationId = Guid.NewGuid().ToString("N") };
            var recovered = (Task<bool>)verify.Invoke(null, new object[] { client, request, true, CancellationToken.None });
            Require(recovered.GetAwaiter().GetResult() == committed && client.ClearCalls == 1 && client.ReceiptCalls == 1,
                "Lost clear reply did not check the receipt once without replaying the write.");
            var retry = (Task<bool>)verify.Invoke(null, new object[] { client, request, false, CancellationToken.None });
            Require(retry.GetAwaiter().GetResult() == committed && client.ClearCalls == 1 && client.ReceiptCalls == 2,
                "Pending clear confirmation replayed the write.");
        }
    }

    private static void FailOnThreadPool(object index, uint hr, string operation)
    {
        var error = new COMException("sensitive text must never be logged", unchecked((int)hr));
        error.Data["OlsOutlookOperation"] = operation;
        var call = Task.Run(() =>
        {
            Require(SynchronizationContext.Current == null, "Failure injection needs a callback with no synchronization context.");
            Run(index, "Failure", error);
        });
        Require(call.Wait(TimeSpan.FromSeconds(5)), "A background failure must not block waiting for the Outlook thread.");
    }

    private static void CheckSyncContinuation(object index)
    {
        var owner = Dispatcher.CurrentDispatcher;
        var pipe = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        Func<Task> scan = async () =>
        {
            Require(owner.CheckAccess(), "A scan did not start on the Outlook STA.");
            await pipe.Task;
            Require(owner.CheckAccess(), "A scan continued on the thread that completed the pipe response.");
        };
        var current = SynchronizationContext.Current;
        Task run;
        try
        {
            SynchronizationContext.SetSynchronizationContext(null);
            run = (Task)index.GetType().GetMethod("InUiContext", Instance).Invoke(index, new object[] { scan });
            Require(SynchronizationContext.Current == null, "The add-in changed the Office callback's ambient context.");
            Require(!run.IsCompleted, "The scan must genuinely await a delayed response.");
        }
        finally
        {
            SynchronizationContext.SetSynchronizationContext(current);
        }
        Task.Run(() => pipe.SetResult(true)).GetAwaiter().GetResult();
        Drain();
        Require(run.IsCompleted, "The scan's STA continuation never ran.");
        run.GetAwaiter().GetResult();
    }

    private static void CheckSyncErrors(Assembly assembly, string diagnostics)
    {
        var client = new PaneFilterCheck { Multiple = true };
        var indexType = assembly.GetType("OLS.AddIn.OutlookIndex", true);
        var constructor = indexType.GetConstructor(Instance, null, new[] { typeof(IMailSearchClient), typeof(string) }, null);
        var index = constructor.Invoke(new object[] { client, diagnostics });
        var type = assembly.GetType("OLS.AddIn.SearchPane", true);
        var paneConstructor = type.GetConstructor(Instance, null,
            new[] { typeof(IMailSearchClient), indexType, typeof(Action<SearchCard>), typeof(Action) }, null);

        object MakePane() => paneConstructor.Invoke(new object[] { client, index, new Action<SearchCard>(_ => { }), new Action(() => { }) });
        var a = MakePane();
        var b = MakePane();
        bool closedA = false;
        try
        {
            CheckSyncContinuation(index);
            Run(a, "ActivatePane");
            Run(b, "ActivatePane");
            Drain();
            var waiting = new TaskCompletionSource<SearchPage>(TaskCreationOptions.RunContinuationsAsynchronously);
            client.DelayNext = waiting;
            var input = Element<TextBox>(b, "input");
            input.Text = "status";
            Drain();
            Require(client.latest?.Query == "status" && client.DelayNext == null,
                "The background error must coincide with an outstanding status query.");

            FailOnThreadPool(index, 0x8004011B, "Table.Sort");
            var closedStatus = Element<TextBlock>(a, "syncStatus");
            string statusBeforeClose = closedStatus.Text;
            Run(a, "Dispose");
            closedA = true;
            waiting.SetResult(client.SyntheticPage(0, 20));
            Drain();
            Require(closedStatus.Text == statusBeforeClose, "A queued error was delivered to the closed pane.");
            Require(Element<TextBlock>(b, "syncStatus").Text.Contains("8004011B"), "The open pane did not report the initial failure.");
            Require(!(bool)indexType.GetProperty("Stopped", Instance).GetValue(index), "An ordinary sync error stopped searching.");
            var results = Element<ListBox>(b, "list");
            Require(results.Items.Count == 20, "An ordinary sync error interrupted an in-flight search.");
            Run(b, "More");
            Drain();
            Require(results.Items.Count == 40, "The other pane could not load a second page after closing the first pane.");

            var deniedResponse = new TaskCompletionSource<SearchPage>(TaskCreationOptions.RunContinuationsAsynchronously);
            client.DelayNext = deniedResponse;
            input.Text = "status last";
            Drain();
            Require(client.DelayNext == null, "The denial must coincide with an outstanding search.");
            Run(index,"BeginProgress",OLS.Core.SyncPhase.Scanning,"同步中",200L,true,false,false,0L);
            FailOnThreadPool(index, 0x80004004, "NameSpace.GetItemFromID.Move");
            deniedResponse.SetResult(client.SyntheticPage(0, 20));
            Drain();
            Require((bool)indexType.GetProperty("Stopped", Instance).GetValue(index), "Access denial did not stop the index.");
            Require(results.Items.Count == 0, "An old result survived the access denial.");
            Require(Element<Border>(b,"syncProgressPanel").Visibility == System.Windows.Visibility.Collapsed, "Denied progress remained visible.");
            int searchesBeforeEdit = client.searchCount;
            input.Text = "status again";
            Drain();
            Require(client.searchCount == searchesBeforeEdit, "Search retried after access denial.");

            string log = Path.Combine(diagnostics, "sync-errors.jsonl");
            var rows = File.ReadAllLines(log);
            Require(rows.Length == 2 && rows[0].Contains("Table.Sort") && rows[0].Contains("8004011B") &&
                rows[1].Contains("NameSpace.GetItemFromID.Move") && rows[1].Contains("80004004"),
                "The first original error and the access denial were not recorded in order.");
            Require(rows.All(row => !row.Contains("sensitive text") && !row.Contains("status")),
                "The diagnostic included exception text or a search query.");
            Require(Directory.GetFiles(diagnostics, "denied-*.json").Length == 1, "The existing access-denied report was not emitted.");

            string unwritable = Path.Combine(diagnostics, "diagnostic-path-is-a-file");
            File.WriteAllText(unwritable, "");
            var noLog = constructor.Invoke(new object[] { client, unwritable });
            try
            {
                FailOnThreadPool(noLog, 0x80070005, "Folder.GetTable");
                Drain();
                Require((bool)indexType.GetProperty("Stopped", Instance).GetValue(noLog),
                    "A diagnostic write failure prevented the access-denied stop.");
            }
            finally { Run(noLog, "Dispose"); }
        }
        finally
        {
            if (!closedA) Run(a, "Dispose");
            Run(b, "Dispose");
            Run(index, "Dispose");
        }
        Console.WriteLine("PASS background sync failure while searching, disposed pane, original-error diagnostic, and denial stop");
    }

    private static void CheckFrameDuringSync(object pane,object index)
    {
        string ticket=Guid.NewGuid().ToString("N");
        string directory=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "OutlookLocalSearch","PaneMeasurements");
        Directory.CreateDirectory(directory);
        string sample=Path.Combine(directory,ticket+".json");
        try
        {
            Run(pane,"InvalidateSearch");
            long generation=Element<long>(pane,"generation");
            var search=(Task)pane.GetType().GetMethod("Search",Instance).Invoke(pane,new object[]{
                generation,System.Diagnostics.Stopwatch.GetTimestamp(),ticket,false,0});
            Require(search.IsCompleted,"The frame fixture needs a synchronous first page.");
            search.GetAwaiter().GetResult();
            Run(index,"Revoke","bench",new[]{"absent-fixture-row"});
            for(int n=0;n<6 && !File.Exists(sample);n++)Drain();
            Require(File.Exists(sample),"Releasing a retired cursor discarded a visible first-page frame.");
            string recorded=File.ReadAllText(sample);
            Require(recorded.Contains("\"debounceTargetMs\":0") && recorded.Contains("\"prepareMs\":") &&
                recorded.Contains("\"pipeConnectMs\":null") && recorded.Contains("\"queryMs\":null") &&
                recorded.Contains("\"pipeRoundTripMs\":null") && recorded.Contains("\"dispatcherWaitMs\":null") &&
                recorded.Contains("\"workerMs\":null") && recorded.Contains("\"sqlMs\":null") && recorded.EndsWith("}"),
                "The first-frame timing sample lost the split phases or reported a fake pipe connection.");
            Console.WriteLine("PASS first visible frame survives an unrelated committed revocation");
        }
        finally { if(File.Exists(sample))File.Delete(sample); }
    }

    private void CheckAdaptiveDebounce(object pane,TextBox editor)
    {
        var clock=System.Diagnostics.Stopwatch.Frequency;
        var tick=pane.GetType().GetField("lastEditTick",Instance);
        editor.Clear();
        Drain();
        tick.SetValue(pane,System.Diagnostics.Stopwatch.GetTimestamp()-clock);
        int queries=searchCount;
        editor.AppendText("a");
        Require(Element<int>(pane,"lastDebounceMs")==80 && searchCount==queries,"An edit after a pause did not wait for the 80 ms debounce.");
        tick.SetValue(pane,System.Diagnostics.Stopwatch.GetTimestamp());
        editor.AppendText("b");
        Require(Element<int>(pane,"lastDebounceMs")==125 && searchCount==queries,"Rapid character-by-character input did not use a 125 ms debounce.");
        tick.SetValue(pane,System.Diagnostics.Stopwatch.GetTimestamp());
        editor.Text="bulk replacement";
        Require(Element<int>(pane,"lastDebounceMs")==80 && searchCount==queries,"A bulk replacement inside a burst did not use 80 ms.");
        Drain();
        Require(searchCount==queries+1 && latest.Query=="bulk replacement","The bulk edit did not replace its pending predecessor.");

        void RaisePaste() => editor.RaiseEvent(new DataObjectPastingEventArgs(
            new DataObject(DataFormats.UnicodeText,"pasted edit"),false,DataFormats.UnicodeText){RoutedEvent=DataObject.PastingEvent});
        tick.SetValue(pane,System.Diagnostics.Stopwatch.GetTimestamp());
        RaisePaste();
        editor.Text="pasted edit";
        Require(Element<int>(pane,"lastDebounceMs")==80 && searchCount==queries+1,"A paste inside a typing burst did not use 80 ms.");
        Drain();
        Require(searchCount==queries+2 && latest.Query=="pasted edit","The paste did not produce exactly one search.");

        RaisePaste();
        Drain();
        tick.SetValue(pane,System.Diagnostics.Stopwatch.GetTimestamp());
        editor.AppendText("s");
        Require(Element<int>(pane,"lastDebounceMs")==125,"A paste with no text change marked the next keystroke as pasted.");
        Drain();
        var order=Element<ComboBox>(pane,"sort");
        order.SelectedIndex=order.SelectedIndex==0?1:0;
        Require(Element<int>(pane,"lastDebounceMs")==0 && searchCount==queries+4,"A filter selection inherited the text debounce.");
        Console.WriteLine("PASS paused, rapid, bulk and pasted edits, pending replacement and immediate filters");
    }

    private static void CheckRecycledCard()
    {
        var presenter=new SearchCardPresenter();
        presenter.DataContext=new SearchCard
        {
            Subject="project report",Snippet="resume",SenderDisplayName="Old sender",Reason="Old reason",
            AttachmentNames=new[]{"report.pdf"},Highlights=new[]{new CardHit {Field=0,Start=0,Length=7}}
        };
        var layout=(StackPanel)presenter.Child;
        var heading=(DockPanel)layout.Children[0];
        var subject=(TextBlock)heading.Children[1];
        var metadata=(TextBlock)layout.Children[1];
        var attachments=(TextBlock)layout.Children[3];
        ((SearchCard)presenter.DataContext).LocationPending=true;
        Require(metadata.Text.Contains("位置待確認"),"An unresolved location was not visible on the current result card.");
        Require(subject.Inlines.Cast<System.Windows.Documents.Run>().Any(run=>run.FontWeight==FontWeights.Bold) && attachments.Text.Contains("report.pdf"),
            "A highlighted card lost its style or attachment.");
        presenter.DataContext=new SearchCard {Subject="no attachment",SenderDisplayName="New sender"};
        Require(ReferenceEquals(layout,presenter.Child) && ReferenceEquals(subject,heading.Children[1]) && subject.Text=="no attachment" &&
            subject.Inlines.Cast<System.Windows.Documents.Run>().All(run=>run.Background==null) && metadata.ToolTip==null && metadata.Text.Contains("New sender") &&
            !metadata.Text.Contains("位置待確認") &&
            attachments.Visibility==Visibility.Collapsed && attachments.Text.Length==0,
            "Recycling a card recreated the layout or retained details from the previous row.");
        presenter.DataContext=null;
        Require(subject.Text.Length==0 && metadata.Text.Length==0,"A disconnected presenter retained its last result.");
        Console.WriteLine("PASS recycled card retains its layout and clears previous highlights and attachments");
    }

    private static void CheckSyncProgress(object pane, object index, ListBox results, ScrollViewer scroll, TextBox input)
    {
        var panel = Element<Border>(pane,"syncProgressPanel");
        var text = Element<TextBlock>(panel,"summary");
        var bar = Element<ProgressBar>(panel,"bar");
        void Begin(OLS.Core.SyncPhase phase, string name, long? total, bool folders=false, bool defer=false) =>
            Run(index,"BeginProgress",phase,name,total,false,folders,defer,0L);
        Require(panel.Visibility == System.Windows.Visibility.Collapsed, "Idle progress must be collapsed.");
        Begin(OLS.Core.SyncPhase.Discovering,"盤點",null,defer:true);
        Begin(OLS.Core.SyncPhase.Scanning,"檢查郵件更新",27,folders:true,defer:true);
        Drain();
        Require(panel.Visibility == System.Windows.Visibility.Collapsed, "A short incremental check flashed.");
        Run(index,"CancelScan");
        Drain();
        Require(panel.Visibility == System.Windows.Visibility.Collapsed, "A cancelled reveal timer reopened the strip.");
        Begin(OLS.Core.SyncPhase.Scanning,"檢查郵件更新",27,folders:true,defer:true);
        Run(index,"CompletedWork",8L,"fixture");
        for (int i=0;i<5;i++) Drain();
        Require(text.Text == "已檢查 8 / 27 個資料夾" && panel.Visibility == System.Windows.Visibility.Visible, "Deferred folder progress failed.");
        Run(index,"FinishProgress");

        Keyboard.Focus(input);
        var focused = Keyboard.FocusedElement;
        var selected = results.SelectedItem;
        double offset = scroll.VerticalOffset;
        Begin(OLS.Core.SyncPhase.RepairingMissing,"補漏舊信中",60);
        var other = pane.GetType().GetConstructors(Instance).Single().Invoke(new object[] {new PaneFilterCheck(),index,
            new Action<SearchCard>(_=>{}),new Action(()=>{})});
        var otherPanel = Element<Border>(other,"syncProgressPanel");
        var otherText = Element<TextBlock>(otherPanel,"summary");
        IDisposable Foreground(string label, bool priority = false) =>
            (IDisposable)panel.GetType().GetMethod("BeginForeground", Instance).Invoke(panel, new object[] { label, priority });
        try
        {
            Require(otherPanel.Visibility == System.Windows.Visibility.Visible, "A new window missed current progress.");
            for (int i=0;i<61;i++) Run(index,"CompletedWork",1L,"fixture");
            Require(bar.IsIndeterminate && text.Text.Contains("盤點量已變動") &&
                otherText.Text == text.Text, "Overrun or second-window update failed.");

            Begin(OLS.Core.SyncPhase.Discovering, "盤點資料夾", 12, folders:true);
            Require(panel.Visibility == Visibility.Collapsed && otherPanel.Visibility == Visibility.Collapsed,
                "Routine discovery did not replace the previous visible sync stage.");
            Begin(OLS.Core.SyncPhase.ReconcilingFolders, "對帳資料夾", 12, folders:true);
            Require(panel.Visibility == Visibility.Collapsed, "Routine folder reconciliation was visible.");
            Begin(OLS.Core.SyncPhase.ConfirmingRemovals, "確認舊索引", 10);
            Run(index, "CompletedWork", 4L, "fixture");
            var progress = (OLS.Core.SyncProgressSnapshot)index.GetType().GetProperty("CurrentProgress", Instance).GetValue(index);
            Drain();
            Require(panel.Visibility == Visibility.Collapsed && otherPanel.Visibility == Visibility.Collapsed && progress.Completed == 4,
                "Confirming removals was visible or the hidden work stopped being tracked.");

            var rebuilding = index.GetType().GetField("rebuilding", Instance);
            rebuilding.SetValue(index, true);
            try
            {
                Begin(OLS.Core.SyncPhase.Discovering, "準備重建索引", null);
                Require(panel.Visibility == Visibility.Visible && bar.IsIndeterminate,
                    "Explicit rebuild preparation did not remain visible.");
            }
            finally { rebuilding.SetValue(index, false); }

            Begin(OLS.Core.SyncPhase.RepairingMissing, "補漏舊信中", 10);
            string syncSummary = text.Text;
            using (var oldSearch = Foreground("搜尋舊請求…"))
            using (var search = Foreground("正在搜尋…"))
            {
                oldSearch.Dispose();
                Require(text.Text == syncSummary, "A short foreground operation obscured visible sync progress.");
                Drain();
                Require(panel.Visibility == Visibility.Visible && bar.IsIndeterminate && text.Text == "正在搜尋…" &&
                    otherPanel.Visibility == Visibility.Visible && otherText.Text == syncSummary,
                    "Foreground progress was not delayed or isolated to its window.");
                using (var central = Foreground("正在準備中央篩選…", true))
                {
                    Require(text.Text == "正在搜尋…", "Undisplayed central progress displaced visible foreground progress.");
                    Run(panel, "ShowForegroundNow", central, "正在套用中央篩選…");
                    Require(text.Text == "正在套用中央篩選…" && bar.IsIndeterminate &&
                        Element<TextBlock>(panel, "eta").Text.Length == 0,
                        "Central apply did not take priority with indeterminate progress.");
                }
                Require(text.Text == "正在搜尋…", "Finishing central apply did not restore the still-running search.");
            }
            Require(panel.Visibility == Visibility.Visible && text.Text == syncSummary && !bar.IsIndeterminate,
                "Finishing the foreground operation did not restore visible sync progress.");
        }
        finally { Run(other,"Dispose"); }
        Begin(OLS.Core.SyncPhase.RepairingMissing,"補漏舊信中",10);
        Require(!bar.IsIndeterminate && text.Text.Contains("0 / 10"), "A disposed pane blocked the next stage.");
        Drain();
        Require(ReferenceEquals(focused,input) && ReferenceEquals(Keyboard.FocusedElement,focused) &&
            ReferenceEquals(results.SelectedItem,selected) && Math.Abs(scroll.VerticalOffset-offset)<2, "Showing progress disturbed reading or input focus.");
        Run(index,"FinishProgress"); Drain();
        Require(panel.Visibility == System.Windows.Visibility.Collapsed && ReferenceEquals(Keyboard.FocusedElement,focused) &&
            ReferenceEquals(results.SelectedItem,selected) && Math.Abs(scroll.VerticalOffset-offset)<2, "Hiding progress disturbed reading.");
        Console.WriteLine("PASS hidden routine sync, rebuild visibility, foreground priority, multi-window progress and reading position");
    }

    private static void CheckSearchProgress(Assembly assembly)
    {
        var client = new PaneFilterCheck { Multiple = true };
        var index = assembly.GetType("OLS.AddIn.OutlookIndex", true).GetConstructors(Instance)
            .Single(constructor => constructor.GetParameters().Length == 1).Invoke(new object[] { client });
        var pane = assembly.GetType("OLS.AddIn.SearchPane", true).GetConstructors(Instance).Single()
            .Invoke(new object[] { client, index, new Action<SearchCard>(_ => { }), new Action(() => { }) });
        var input = Element<TextBox>(pane, "input");
        var strip = Element<Border>(pane, "syncProgressPanel");
        var text = Element<TextBlock>(strip, "summary");
        var bar = Element<ProgressBar>(strip, "bar");
        var page = new SearchPage { Items = new[] { new SearchCard { StoreId = "bench", EntryId = "slow-page", Subject = "Fixture" } },
            HasMore = true };
        bool Shows(string title) => strip.Visibility == Visibility.Visible && text.Text == title && bar.IsIndeterminate;

        try
        {
            Run(pane, "ActivatePane");
            Drain();
            Require(strip.Visibility == Visibility.Collapsed, "Fast search left a progress indicator.");

            var obsolete = new TaskCompletionSource<SearchPage>();
            client.DelayNext = obsolete;
            input.Text = "obsolete fixture";
            Require(strip.Visibility == Visibility.Collapsed, "Search progress appeared during input debounce.");
            Drain();
            if (!Shows("正在搜尋…")) Drain();
            Require(Shows("正在搜尋…"), "A slow search did not show indeterminate progress.");

            var replacement = new TaskCompletionSource<SearchPage>();
            client.DelayNext = replacement;
            input.Text = "replacement fixture";
            Require(strip.Visibility == Visibility.Collapsed, "A superseded search left its progress visible.");
            Drain();
            if (!Shows("正在搜尋…")) Drain();
            obsolete.SetResult(page);
            Drain();
            Require(Shows("正在搜尋…"), "A superseded completion hid the live search progress.");
            replacement.SetResult(page);
            Drain();
            Require(strip.Visibility == Visibility.Collapsed, "Finishing a search left its progress visible.");

            var paging = new TaskCompletionSource<SearchPage>();
            client.delayNextPage = paging;
            int pageCount = client.nextPageCount;
            var more = (Task)pane.GetType().GetMethod("More", Instance).Invoke(pane, null);
            Drain();
            Require(client.nextPageCount == pageCount + 1 && Shows("正在載入更多結果…"),
                "Slow paging did not show its own indeterminate progress.");
            Run(pane, "DeactivatePane");
            Require(strip.Visibility == Visibility.Collapsed, "A closed pane left paging progress visible.");
            paging.SetResult(page);
            Drain();
            Require(more.IsCompleted && strip.Visibility == Visibility.Collapsed,
                "An inactive pane showed progress after a late page reply.");
        }
        finally
        {
            Run(pane, "Dispose");
            Run(index, "Dispose");
        }
        Console.WriteLine("PASS slow search and paging progress, superseded replies and pane deactivation");
    }

    private static void CheckFolderScope(Assembly assembly, string diagnostics)
    {
        var aClient = new PaneFilterCheck { Multiple = true };
        var bClient = new PaneFilterCheck { Multiple = true };
        var indexType = assembly.GetType("OLS.AddIn.OutlookIndex", true);
        var index = indexType.GetConstructor(Instance, null, new[] { typeof(IMailSearchClient) }, null)
            .Invoke(new object[] { aClient });
        var sourceType = assembly.GetType("OLS.AddIn.MailSource", true);
        var pst = Activator.CreateInstance(sourceType, true);
        sourceType.GetField("Id", Instance).SetValue(pst, "pst");
        sourceType.GetField("Name", Instance).SetValue(pst, "Archive");
        sourceType.GetField("Pst", Instance).SetValue(pst, true);
        var mounted = Element<System.Collections.IList>(index, "mounted");
        mounted.Add(pst);
        var selected = Element<System.Collections.Generic.HashSet<string>>(index, "selected");
        selected.Add("pst");

        var paneType = assembly.GetType("OLS.AddIn.SearchPane", true);
        var createPane = paneType.GetConstructors(Instance).Single();
        object MakePane(PaneFilterCheck client) => createPane.Invoke(new object[] { client, index,
            new Action<SearchCard>(_ => { }), new Action(() => { }) });
        object a = MakePane(aClient), b = MakePane(bClient);
        var targetType = assembly.GetType("OLS.AddIn.FolderTarget", true);
        object Target(string store, string name, string entry, string path, bool excluded = false) =>
            targetType.GetConstructors(Instance).Single().Invoke(new object[] { store, name, entry, path,
                true, excluded, store == "pst" });
        var inbox = Target("bench", "Fixture", "inbox", @"\\Fixture\收件匣");
        var project = Target("bench", "Fixture", "project", @"\\Fixture\專案 A");
        var archive = Target("pst", "Archive", "archive", @"\\Archive\專案 A");
        var renamed = Target("pst", "Archive", "archive", @"\\Archive\專案 B");
        string profile = Path.Combine(diagnostics, "scope-profile");
        Func<object> onPick = () => null;
        void Bind(object pane, object target)
        {
            Func<object> invoke = () => onPick();
            var picker = Expression.Lambda(typeof(Func<>).MakeGenericType(targetType),
                Expression.Convert(Expression.Invoke(Expression.Constant(invoke)), targetType)).Compile();
            Run(pane, "BindFolderScope", target, picker, null);
        }
        void BindPreferences(object pane)
        {
            Func<string, string, object> resolve = (store, entry) => store == "pst" && entry == "archive" ? archive : null;
            var storeParameter = Expression.Parameter(typeof(string));
            var folderParameter = Expression.Parameter(typeof(string));
            var resolver = Expression.Lambda(typeof(Func<,,>).MakeGenericType(typeof(string), typeof(string), targetType),
                Expression.Convert(Expression.Invoke(Expression.Constant(resolve), storeParameter, folderParameter), targetType),
                storeParameter, folderParameter).Compile();
            Run(pane, "BindFolderScopePreferences", profile, resolver);
        }
        void Choose(object pane, string label)
        {
            var combo = Element<ComboBox>(pane, "scope");
            combo.SelectedItem = combo.Items.Cast<ComboBoxItem>().Single(item => (string)item.Content == label);
        }
        string CurrentChoice(object pane) => (string)((ComboBoxItem)Element<ComboBox>(pane, "scope").SelectedItem).Content;

        try
        {
            BindPreferences(a);
            Bind(a, inbox);Bind(b, project);
            Run(a, "ActivatePane");Run(b, "ActivatePane");Drain();
            var aSub = Element<CheckBox>(a, "includeSubfolders");
            var bSub = Element<CheckBox>(b, "includeSubfolders");
            Require(aClient.latest.StoreIds.SequenceEqual(new[] { "bench" }) && aClient.latest.FolderPathExact == "//Fixture/收件匣" &&
                !aSub.IsChecked.Value && aSub.Visibility == System.Windows.Visibility.Visible,
                "A new pane did not default to the exact current folder.");
            Choose(a, "所有已選來源");
            var reopenedClient = new PaneFilterCheck { Multiple = true };
            var reopened = MakePane(reopenedClient);
            try
            {
                BindPreferences(reopened);
                Bind(reopened, project);
                Run(reopened, "ActivatePane");Drain();
                Require(CurrentChoice(reopened) == "所有已選來源" && reopenedClient.latest.StoreIds.SequenceEqual(new[] { "bench", "pst" }) &&
                    reopenedClient.latest.FolderPathExact == null, "A new pane forgot the profile's selected search scope.");
            }
            finally { Run(reopened, "Dispose"); }
            Element<TextBox>(a, "input").Text = "有附件 to16";
            Element<ComboBox>(a, "sort").SelectedIndex = 1;
            Choose(a, "目前資料夾");
            Require(aClient.latest.StoreId == "bench" && aClient.latest.FolderPathExact == "//Fixture/收件匣" &&
                aSub.Visibility == System.Windows.Visibility.Visible, "Current-folder mode did not start with the exact folder.");
            aSub.IsChecked = true;
            Run(a, "OnExplorerFolderSwitched", project);
            Require(aClient.latest.FolderPathPrefix == "//Fixture/專案 A" && aClient.latest.FolderPathExact == null &&
                aClient.latest.Query == "to16" && aClient.latest.HasRealAttachment == true && aClient.latest.SortOrder == "oldest" &&
                aSub.IsChecked.Value, "Following this Explorer did not retain subfolder, sorting and search filters.");
            var previousFolder = new TaskCompletionSource<SearchPage>(TaskCreationOptions.RunContinuationsAsynchronously);
            var centralRequest = paneType.GetMethod("CurrentCentralRequest", Instance);
            aClient.DelayNext = previousFolder;
            Run(a, "OnExplorerFolderSwitched", inbox);
            Require(aClient.DelayNext == null && centralRequest.Invoke(a, null) == null,
                "Central import could consume a stale request while the destination search was incomplete.");
            Run(a, "OnExplorerFolderSwitched", project);
            previousFolder.SetResult(new SearchPage { Items = new[] { new SearchCard { StoreId = "bench", EntryId = "outgoing" } } });
            Drain();
            var criteria = (MailSearchRequest)centralRequest.Invoke(a, null);
            Require(criteria?.FolderPathPrefix == "//Fixture/專案 A" && criteria.Query == "to16" &&
                criteria.HasRealAttachment == true, "Only the latest folder's completed search should be ready for central import.");
            var addIn = assembly.GetType("OLS.AddIn.ThisAddIn", true);
            var shellType = addIn.GetNestedType("WindowShell", BindingFlags.NonPublic);
            var shell = Activator.CreateInstance(shellType, true);
            var pendingFolder = shellType.GetField("CentralFollowTarget", Instance);
            var track = shellType.GetMethod("TrackCentralFolder", Instance);
            var finish = shellType.GetMethod("FinishCentralFollow", Instance);
            bool Track(object previous, object next) => (bool)track.Invoke(shell, new[] { previous, next });
            bool Finish(object target, bool viewSwitch) => (bool)finish.Invoke(shell, new[] { target, (object)viewSwitch });
            Require(Track(inbox, project) && pendingFolder.GetValue(shell) == null,
                "Switching folders implicitly enabled central filtering before the user imported a search.");
            Run(shell, "ArmCentralFollow", criteria, true);
            Require(Track(inbox, project) && pendingFolder.GetValue(shell) == project &&
                !Track(project, project) && pendingFolder.GetValue(shell) == project &&
                Track(project, archive) && pendingFolder.GetValue(shell) == archive,
                "A hidden pane, duplicate event or newer destination failed to retain the correct follow target.");
            Require(!Finish(project, true) && Finish(archive, true) && Finish(archive, true) &&
                !Finish(archive, true) && pendingFolder.GetValue(shell) == null,
                "A late view switch retried a superseded folder or failed to stop after two retries.");
            Require(Track(archive, inbox) && !Finish(inbox, false) && Track(inbox, project) &&
                pendingFolder.GetValue(shell) == project, "A zero-result completion disarmed a validated follow request.");
            var scopeFollow = addIn.GetMethod("ScopeCentralFollow", BindingFlags.Static | BindingFlags.NonPublic);
            var stores = new[] { "bench", "pst" };
            MailSearchRequest Follow(bool current, object target, string[] available) =>
                (MailSearchRequest)scopeFollow.Invoke(null, new object[] { criteria, current, target, available });
            var retargeted = Follow(true, archive, stores);
            Require(retargeted?.StoreId == "pst" && retargeted.FolderPathExact == "//Archive/專案 A" &&
                retargeted.FolderPathPrefix == null && retargeted.Query == criteria.Query && retargeted.HasRealAttachment == true &&
                criteria.StoreId == "bench" && criteria.FolderPathPrefix == "//Fixture/專案 A" &&
                Follow(false, archive, stores) == null && Follow(true, archive, new[] { "bench" }) == null &&
                Follow(true, Target("bench", "Fixture", "excluded", @"\\Fixture\排除", true), stores) == null,
                "The hidden import did not preserve query and explicit scope or accepted an excluded or unavailable folder.");
            var aRows = Element<ListBox>(a, "list").Items.Cast<SearchCard>();
            Require(aRows.Count()==20 && aRows.All(card=>card.EntryId!="outgoing" && card.FolderPath=="//Fixture/專案 A"),
                "A stale response from the previous folder replaced the current folder results.");
            onPick = () => archive;
            Choose(b, "指定資料夾…");
            Require(bClient.latest.StoreIds.SequenceEqual(new[] { "pst" }) && bClient.latest.FolderPathExact == "//Archive/專案 A" &&
                CurrentChoice(b) == "Archive › 專案 A", "The fixed folder was not scoped to its PST.");
            int queries = bClient.searchCount;
            Run(b, "OnExplorerFolderSwitched", inbox);
            Require(bClient.searchCount == queries, "An unrelated Explorer switch changed a fixed folder search.");
            onPick = () => Target("unmounted", "Unavailable", "invalid", @"\\Unavailable\收件匣");
            Choose(b, "指定資料夾…");
            Require(bClient.searchCount==queries && CurrentChoice(b)=="Archive › 專案 A" &&
                Element<ListBox>(b, "list").Items.Count==20, "An unavailable picker target replaced the valid folder scope.");
            var people = (Task<MailPerson[]>)paneType.GetMethod("ResolvePeople", Instance)
                .Invoke(b, new object[] { "Amy", CancellationToken.None });
            people.GetAwaiter().GetResult();
            Require(bClient.peopleStores.SequenceEqual(new[] { "pst" }), "Person autocomplete queried an unrelated store.");

            bSub.IsChecked = true;
            Run(b, "More");Drain();
            var rows = Element<ListBox>(b, "list");
            rows.SelectedIndex = 25;
            var selectedRow = rows.SelectedItem;
            queries = bClient.searchCount;
            onPick = () => { Run(b, "DeactivatePane");Run(b, "ActivatePane");return null; };
            Choose(b, "指定資料夾…");
            Require(bClient.searchCount == queries && rows.Items.Count == 40 && rows.SelectedItem == selectedRow &&
                bSub.IsChecked.Value, "Cancelling the modal folder picker replaced the second page or its selection.");
            onPick = () => archive;
            Choose(b, "指定資料夾…");
            Require(bClient.searchCount == queries && rows.SelectedItem == selectedRow && bSub.IsChecked.Value,
                "Picking the same folder reset its reading position or subfolder setting.");
            onPick = () => { Run(index, "Revoke", "pst", new[] { "25" });return null; };
            Choose(b, "指定資料夾…");
            Require(bClient.searchCount == queries && rows.Items.Count == 39 &&
                ((SearchCard)rows.SelectedItem).EntryId == "26", "Revocation during PickFolder was not delivered immediately.");

            Run(b, "DeactivatePane");
            Run(b, "OnWatchedFolderChanged", archive, renamed, true);
            Require(rows.Items.Count == 0 && Element<TextBlock>(b, "status").Text == "正在更新資料夾範圍" &&
                bClient.searchCount == queries, "A background relocation exposed stale folder results.");
            Run(b, "ActivatePane");
            Run(b, "OnWatchedFolderChanged", renamed, renamed, false);
            Require(bClient.latest.FolderPathPrefix == "//Archive/專案 B" && CurrentChoice(b) == "Archive › 專案 B",
                "A relocated folder did not search its new path.");
            Run(b, "OnWatchedFolderChanged", renamed, null, false);
            Require(CurrentChoice(b) == "目前資料夾" && bClient.latest.FolderPathExact == "//Fixture/收件匣" &&
                Element<TextBlock>(b, "scopeNotice").Text.Contains("已切回目前資料夾"),
                "A deleted fixed folder did not fall back to the current folder.");

            onPick = () => project;
            Choose(b, "指定資料夾…");
            Require(bClient.latest.FolderPathExact == "//Fixture/專案 A" && !bSub.IsChecked.Value,
                "Picking a different folder retained the previous subfolder selection.");
            onPick = () => archive;
            Choose(b, "指定資料夾…");
            selected.Remove("pst");
            Run(index, "Revoke", "pst", null);
            Run(index, "PublishChanged");
            Require(CurrentChoice(b) == "目前資料夾" && bClient.latest.FolderPathExact == "//Fixture/收件匣" &&
                rows.Items.Cast<SearchCard>().All(row => row.StoreId == "bench"),
                "Unchecking the source did not retract its rows and fall back to the current folder.");
            mounted.Remove(pst);
            Run(index, "PublishChanged");
            Require(CurrentChoice(b) == "目前資料夾" && Element<TextBlock>(b, "scopeNotice").Text.Contains("已切回目前資料夾"),
                "An unavailable PST changed the fallback to a wider scope.");
            Run(a, "ClearFilters");Drain();
            Require(aClient.latest.Query == "to16" && aClient.latest.FolderPathExact == null && aClient.latest.FolderPathPrefix == "//Fixture/專案 A" &&
                aSub.Visibility == System.Windows.Visibility.Visible && aSub.IsChecked.Value,
                "Clear Filters did not preserve the keyword, selected scope and subfolders.");
        }
        finally { Run(a, "Dispose");Run(b, "Dispose");Run(index, "Dispose"); }
        Console.WriteLine("PASS exact default folder, remembered profile scope, fixed PST selection, modal second page, revocation and fallback");
    }

    private sealed class TestComposition : TextComposition
    {
        internal TestComposition(TextBox editor) : base(InputManager.Current, editor, "", TextCompositionAutoComplete.Off)
        {
            SetPreedit("ㄓ");
        }

        internal void SetPreedit(string value) => CompositionText = value;
    }

    private static TestComposition StartComposition(TextBox editor)
    {
        var composition = new TestComposition(editor);
        RaiseComposition(editor, composition, TextCompositionManager.PreviewTextInputStartEvent);
        return composition;
    }

    private static void RaiseComposition(TextBox editor, TextComposition composition, System.Windows.RoutedEvent stage)
    {
        editor.RaiseEvent(new TextCompositionEventArgs(Keyboard.PrimaryDevice, composition) { RoutedEvent = stage });
    }

    private void CheckIme(object pane, TextBox editor, HwndSource source)
    {
        // Raise WPF composition events, then mirror the TextBox change applied by native IME.
        int queries = searchCount;
        var completed = StartComposition(editor);
        editor.Text = "status preview";
        Drain();
        Require(searchCount == queries, "Composing text launched a search before commit.");
        RaiseComposition(editor, completed, TextCompositionManager.PreviewTextInputEvent);
        editor.Text = "狀態";
        Drain();
        Require(searchCount == queries + 1 && latest.Query == "狀態" && Element<int>(pane,"lastDebounceMs")==80,
            "A Chinese commit did not use the 80 ms debounce and search exactly once.");

        var cancelled = StartComposition(editor);
        editor.RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice, source, Environment.TickCount, Key.Escape)
        { RoutedEvent = Keyboard.PreviewKeyDownEvent });
        Drain();
        var tracker = Element<object>(pane, "inputComposition");
        var defersChanges = tracker.GetType().GetProperty("DefersChanges", Instance);
        Require((bool)defersChanges.GetValue(tracker), "Closing the candidate list ended an active composition prematurely.");
        cancelled.SetPreedit("");
        RaiseComposition(editor, cancelled, TextCompositionManager.PreviewTextInputUpdateEvent);
        Drain();
        Require(!(bool)defersChanges.GetValue(tracker), "Cancelling the composition left the editor deferred.");
        queries = searchCount;
        editor.Text = "status";
        Drain();
        Require(searchCount == queries + 1 && latest.Query == "status", "English input remained blocked after IME cancellation.");

        var stale = StartComposition(editor);
        RaiseComposition(editor, stale, TextCompositionManager.PreviewTextInputEvent);
        Run(pane, "DeactivatePane");
        Run(pane, "ActivatePane");
        int afterReopen=searchCount;
        Require(!(bool)defersChanges.GetValue(tracker) && afterReopen>=queries+1 && afterReopen<=queries+2 && latest.Query=="status",
            "Reopening retained uncommitted composition state or dispatched an unrelated query.");
        editor.Text = "status next";
        Drain();
        Require(searchCount == afterReopen + 1 && latest.Query == "status next", "A composition callback survived closing and reopening the pane.");
        var sender = Element<object>(pane, "senderBox");
        var address = Element<TextBox>(sender, "editor");
        StartComposition(address);
        address.Text = "Amy";
        address.RaiseEvent(new KeyboardFocusChangedEventArgs(Keyboard.PrimaryDevice, Environment.TickCount, address, editor)
        { RoutedEvent = Keyboard.LostKeyboardFocusEvent });
        Drain();
        Require(searchCount == afterReopen + 2 && latest.From == "Amy", "Losing focus discarded a committed person filter.");
        Console.WriteLine("PASS WPF composition commit, cancel and stale callback on pane reactivation");
    }

    private static void CheckTimingPage(Assembly assembly)
    {
        var method = assembly.GetType("OLS.AddIn.PaneTiming").GetMethod("Ticket", BindingFlags.Static | BindingFlags.NonPublic);
        Require(method.Invoke(null,null) == null, "An idle pane emitted a measurement ticket.");
        using (var process = System.Diagnostics.Process.GetCurrentProcess())
        using (var map = System.IO.MemoryMappedFiles.MemoryMappedFile.OpenExisting(@"Local\OLS.PaneTiming." + process.Id))
        using (var page = map.CreateViewAccessor(0,32))
        {
            Guid ticket = Guid.NewGuid();
            byte[] bytes = ticket.ToByteArray();
            page.Write(4,Environment.TickCount);
            page.Write(8,BitConverter.ToInt64(bytes,0));
            page.Write(16,BitConverter.ToInt64(bytes,8));
            page.Write(0,1);
            Require((string)method.Invoke(null,null) == ticket.ToString("N"), "The in-memory measurement ticket was lost.");
            page.Write(4,unchecked(Environment.TickCount - 6000));
            Require(method.Invoke(null,null) == null, "An abandoned driver's ticket stayed active.");
            page.Write(0,0);
        }
        Console.WriteLine("PASS memory-only timing tickets and abandoned driver expiry");
    }

    private static void DrainInput() =>
        Dispatcher.CurrentDispatcher.Invoke(new Action(()=>{}),DispatcherPriority.ContextIdle);

    private static void CheckCardNavigation(object pane, ListBox list,
        System.Collections.Generic.List<string> located, System.Collections.Generic.List<string> opened)
    {
        var cards = list.Items.Cast<SearchCard>().Take(5).ToArray();
        Require(cards.Length == 5, "Five distinct result cards are required.");
        cards[1].Subject = cards[0].Subject;
        var cardAt = pane.GetType().GetMethod("CardAt",Instance);
        for (int i = 0; i < cards.Length; ++i)
        {
            var card = cards[i];
            list.ScrollIntoView(card);
            DrainInput();
            list.UpdateLayout();
            var row = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(card);
            Require(row != null, "The clicked result row was not realized.");
            var rowBounds = new System.Windows.Rect(row.TranslatePoint(new System.Windows.Point(), list), row.RenderSize);
            var host = System.Windows.Media.VisualTreeHelper.GetParent(row);
            var viewport = System.Windows.Media.VisualTreeHelper.GetParent(host) as ScrollContentPresenter;
            var visible = System.Windows.Rect.Intersect(rowBounds, viewport == null
                ? new System.Windows.Rect(new System.Windows.Point(), list.RenderSize)
                : new System.Windows.Rect(viewport.TranslatePoint(new System.Windows.Point(), list), viewport.RenderSize));
            Require(!visible.IsEmpty && visible.Width > 56 && visible.Height > 0, "Scrolling left no exposed result row to click.");
            double x = i % 3 == 0 ? visible.Right - 55 : i % 3 == 1 ? visible.Right - 6 : visible.Left + 12;
            var point = new System.Windows.Point(x, visible.Top + Math.Min(12, visible.Height / 2));
            Require(ReferenceEquals(card,cardAt.Invoke(pane,new object[] { point })), "A card click point missed its row.");

            // ClickCount from WPF can be 2 even when the second click lands on a different card.
            // Simulate input releasing a card whose WPF SelectedItem still points to the prior one.
            Run(pane,"QueueCardClick",card,i%2+1,1L+i*System.Diagnostics.Stopwatch.Frequency/20);
            DrainInput();
            Require(ReferenceEquals(list.SelectedItem,card), "The first click did not select its result.");
        }
        Require(located.SequenceEqual(cards.Select(card=>card.EntryId)) && opened.Count==0,
            "Rapid clicks on different cards were dropped or opened a message.");

        Run(pane,"QueueCardClick",cards[4],2,2L);
        DrainInput();
        Require(opened.SequenceEqual(new[] {cards[4].EntryId}) && located.Count==5,
            "A same-card double-click did not open exactly one original.");

        Run(pane,"QueueCardClick",cards[0],1,3L);
        Run(pane,"CancelResultLocation");
        Run(pane,"QueueCardClick",cards[0],2,4L);
        DrainInput();
        Require(opened.Count==1 && located.Count==6 && located.Last()==cards[0].EntryId,
            "An unaccepted first click counted as part of a double-click.");

        list.SelectedItem=cards[1];
        DrainInput();
        Require(located.Count==6 && opened.Count==1, "Selection without a pointer gesture initiated navigation.");
    }

    private static void CheckNavigationCancellation(Assembly assembly)
    {
        var addIn = assembly.GetType("OLS.AddIn.ThisAddIn",true);
        var shellType = addIn.GetNestedType("WindowShell",BindingFlags.NonPublic);
        var shell = Activator.CreateInstance(shellType,true);
        var pending = shellType.GetField("PendingFolderSequence",Instance);
        var sequence = shellType.GetField("NavigateSequence",Instance);
        pending.SetValue(shell,7L);
        sequence.SetValue(shell,7L);
        shellType.GetField("PendingFolderStore",Instance).SetValue(shell,"store");
        shellType.GetField("PendingFolderEntry",Instance).SetValue(shell,"folder");
        var matches = shellType.GetMethod("IsNavigationFolderSwitch",Instance);
        Require((bool)matches.Invoke(shell,new object[] {(Func<string,string,bool>)((s,f)=>s=="store" && f=="folder")}),
            "A cross-folder navigation rejected its own folder switch.");
        Require((bool)matches.Invoke(shell,new object[] {(Func<string,string,bool>)((s,f)=>s=="store" && f=="folder")}),
            "A repeated switch to the target folder cancelled navigation.");
        Require(!(bool)matches.Invoke(shell,new object[] {(Func<string,string,bool>)((s,f)=>false)}),
            "A manual switch was treated as part of navigation.");
        sequence.SetValue(shell,8L);
        Require(!(bool)matches.Invoke(shell,new object[] {(Func<string,string,bool>)((s,f)=>true)}),
            "An obsolete navigation claimed a folder switch.");

        var worker = addIn.GetMethod("RunNavigation",BindingFlags.NonPublic|BindingFlags.Static);
        var old = new CancellationTokenSource();
        var superseded = new CancellationTokenSource();
        var latest = new CancellationTokenSource();
        var nativeReturn = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        Exception failure = null;
        Action<Exception> report = error=>failure=error;
        int started = 0, staleUpdates = 0, lastUpdated = 0, skipped = 0;
        Action onSkipped = () => skipped++;
        Task first = (Task)worker.Invoke(null,new object[] {Task.CompletedTask,shell,old,
            (Func<CancellationToken,Task>)(async token => {
                started++;
                await nativeReturn.Task;
                if (!token.IsCancellationRequested) staleUpdates++;
            }),report,onSkipped});
        DrainInput();
        Require(started==1, "The first navigation did not enter its native call.");
        old.Cancel();
        Task middle = (Task)worker.Invoke(null,new object[] {first,shell,superseded,
            (Func<CancellationToken,Task>)(_=>{staleUpdates++;return Task.CompletedTask;}),report,onSkipped});
        superseded.Cancel();
        Task last = (Task)worker.Invoke(null,new object[] {middle,shell,latest,
            (Func<CancellationToken,Task>)(_=>{lastUpdated++;return Task.CompletedTask;}),report,onSkipped});
        DrainInput();
        Require(lastUpdated==0, "The new navigation started while the previous native call was still active.");
        nativeReturn.SetResult(true);
        DrainInput();
        Require(last.IsCompleted && staleUpdates==0 && lastUpdated==1 && skipped==1 && failure==null,
            "A superseded navigation updated state or blocked the latest card.");
        var gate = assembly.GetType("OLS.AddIn.ViewportProbeGate",true);
        typeof(PaneFilterCheck).GetMethod("CheckBoundedViewport",BindingFlags.NonPublic|BindingFlags.Static)
            .MakeGenericMethod(assembly.GetType("OLS.AddIn.NavigationReason",true)).Invoke(null,new object[] {gate});
        var resume = addIn.GetMethod("CanResumeStoppedSession",BindingFlags.NonPublic|BindingFlags.Static);
        var draining = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        Task<bool> WaitForExit() => (Task<bool>)resume.Invoke(null,new object[] {draining.Task,25});
        var blocked = WaitForExit();
        PumpUntilComplete(blocked);
        Require(!blocked.Result && !draining.Task.IsCompleted,"Resume blocked on a background Worker or released it early.");
        draining.SetResult(true);
        var ready = WaitForExit();
        PumpUntilComplete(ready);
        Require(ready.Result,"Resume did not recover after old Worker ownership was released.");

        var central = assembly.GetType("OLS.AddIn.CentralMailList",true);
        var samples = central.GetMethod("VisiblePoints",BindingFlags.NonPublic|BindingFlags.Static);
        var row = new System.Windows.Rect(0,0,400,24);
        var panel = new System.Windows.Rect(300,0,100,24);
        var ball = new System.Windows.Rect(125,0,50,24);
        var exposed = ((System.Collections.Generic.IEnumerable<System.Windows.Point>)samples
            .Invoke(null,new object[] {row,panel,ball,24d,12d})).ToArray();
        Require(exposed.Length == 2 && exposed.All(p=>row.Contains(p) && !panel.Contains(p) && !ball.Contains(p)),
            "A float covering the row midpoint hid an exposed part of the row.");
        Require(!((System.Collections.Generic.IEnumerable<System.Windows.Point>)samples
            .Invoke(null,new object[] {row,row,ball,24d,12d})).Any(), "A completely covered row was considered visible.");
        Console.WriteLine("PASS serialized navigation, folder ownership and unobscured viewport geometry");
    }

    private static void PumpUntilComplete(Task task)
    {
        var timeout = System.Diagnostics.Stopwatch.StartNew();
        while (!task.IsCompleted && timeout.ElapsedMilliseconds < 3000)
        {
            DrainInput();
            Thread.Sleep(5);
        }
        Require(task.IsCompleted,"A bounded asynchronous fixture did not complete.");
    }

    private static void CheckBoundedViewport<TReason>(Type gateType)
    {
        var gate = Activator.CreateInstance(gateType,true);
        var invoke = gateType.GetMethod("Run",Instance);
        var busy = gateType.GetProperty("Busy",Instance);
        var late = new TaskCompletionSource<(bool,bool,TReason)>(TaskCreationOptions.RunContinuationsAsynchronously);
        var entered = new TaskCompletionSource<CancellationToken>(TaskCreationOptions.RunContinuationsAsynchronously);
        var handled = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        var denied = new System.Runtime.InteropServices.COMException("fixture",unchecked((int)0x80070005));
        int duplicates=0;
        var ok = (true,true,(TReason)Enum.Parse(typeof(TReason),"ok"));
        Task<(bool,bool,TReason)> Probe(Func<CancellationToken,Task<(bool,bool,TReason)>> read,int milliseconds) =>
            (Task<(bool,bool,TReason)>)invoke.Invoke(gate,new object[] {read,CancellationToken.None,
                (Action<Exception>)(error=>handled.TrySetResult(ReferenceEquals(error,denied))),milliseconds});
        var first=Probe(token=>{entered.TrySetResult(token);return late.Task;},200);
        PumpUntilComplete(entered.Task);
        PumpUntilComplete(first);
        Require(first.Result.Item3.ToString()=="viewport_probe_timeout" && entered.Task.Result.IsCancellationRequested &&
            (bool)busy.GetValue(gate),"A timed-out UIA provider retained navigation control.");
        var second=Probe(_=>{duplicates++;return Task.FromResult(ok);},50);
        PumpUntilComplete(second);
        Require(second.Result.Item3.ToString()=="viewport_probe_timeout" && duplicates==0,
            "A second provider was started while the first was still running.");
        late.SetException(denied);
        PumpUntilComplete(handled.Task);
        DrainInput();
        Require(handled.Task.Result,"A late Outlook access denial was discarded.");
        var third=Probe(_=>Task.FromResult(ok),1500);
        PumpUntilComplete(third);
        Require(third.Result.Item1,"A timed-out Explorer could not recover when its provider completed.");
    }

    private static void CheckNavigationRecovery(Assembly assembly)
    {
        var addIn = assembly.GetType("OLS.AddIn.ThisAddIn",true);
        typeof(PaneFilterCheck).GetMethod("CheckSelectionGate",BindingFlags.NonPublic|BindingFlags.Static)
            .MakeGenericMethod(assembly.GetType("OLS.AddIn.NavigationReason",true))
            .Invoke(null,new object[] {addIn.GetMethod("ProbeSelection",BindingFlags.NonPublic|BindingFlags.Static)});
        CheckConfirmScrollSelection(addIn,assembly);
        var stabilize = addIn.GetMethod("WaitForStableSelection",BindingFlags.NonPublic|BindingFlags.Static);
        long tick = 0;
        int retries = 0;
        bool current = true, selected = true;
        Func<long> now = () => tick;
        Func<bool> active = () => current;
        Func<bool> selection = () => selected;
        Func<Task<bool>> recover = () =>
        {
            if (retries != 0) return Task.FromResult(false);
            retries++;
            selected = true;
            return Task.FromResult(true);
        };
        Task<bool> Observe(Func<Task> wait) =>
            (Task<bool>)stabilize.Invoke(null,new object[] {0L,0L,now,active,selection,recover,wait});
        Require(Observe(() =>
        {
            tick += 50;
            if (tick == 650) selected = false;
            return Task.CompletedTask;
        }).GetAwaiter().GetResult() && retries == 1 && tick == 800,
            "A recovered selection did not get its own 150 ms stability window.");
        tick = 0;
        retries = 0;
        selected = true;
        Require(!Observe(() =>
        {
            tick += 50;
            if (tick == 300 || tick == 450) selected = false;
            return Task.CompletedTask;
        }).GetAwaiter().GetResult() && retries == 1 && tick == 450,
            "A second selection overwrite caused another selection write.");
        tick = 0;
        retries = 0;
        selected = true;
        Require(!Observe(() =>
        {
            tick += 50;
            selected = false;
            current = false;
            return Task.CompletedTask;
        }).GetAwaiter().GetResult() && retries == 0,
            "Manual takeover allowed automatic selection recovery.");

        var native = assembly.GetType("OLS.AddIn.NativeFolderView",true);
        var format = native.GetMethod("FormatDaslUtcMinute",BindingFlags.NonPublic|BindingFlags.Static);
        var tw = new System.Globalization.CultureInfo("zh-TW",false);
        tw.DateTimeFormat.ShortDatePattern = "yyyy/M/d";
        tw.DateTimeFormat.ShortTimePattern = "tt hh:mm:ss";
        string Dasl(DateTime utc) => (string)format.Invoke(null,new object[] {utc,tw});
        var midnight = new DateTime(2026,11,30,0,0,59,DateTimeKind.Utc);
        Require(Dasl(midnight) == "2026/11/30 12:00 上午" &&
            Dasl(midnight.AddHours(12)) == "2026/11/30 12:00 下午" &&
            Dasl(midnight.AddMinutes(-1)) == "2026/11/29 11:59 下午",
            "DASL UTC minute boundaries lost the date, AM/PM or removed the wrong fields.");
        var dateRank = native.GetMethod("ReadDateRank",BindingFlags.NonPublic|BindingFlags.Static);
        var boundaries = new List<DateTime>();
        DateTime minute = midnight.AddSeconds(-59);
        int Count(DateTime boundary)
        {
            boundaries.Add(boundary);
            return boundaries.Count <= 2 ? 3 : boundaries.Count == 3 ? 2 : 4;
        }
        var rank = ((int First, int Last, int Total)?)dateRank.Invoke(null,
            new object[] { minute,true,10,(Func<DateTime,int>)Count,(Func<bool>)(()=>true) });
        Require(rank == (2,3,10) && boundaries.SequenceEqual(new[] {
            minute.AddMinutes(1),minute,minute.AddMinutes(2),minute.AddMinutes(-1)
        }), "An empty descending date interval was not widened once across midnight.");
        int readsAfterCancel = 0;
        Func<DateTime,int> cancelDuringCount = _ => ++readsAfterCancel;
        Require(dateRank.Invoke(null,new object[] {
            minute,false,10,cancelDuringCount,(Func<bool>)(()=>readsAfterCancel==0)
        }) == null && readsAfterCancel==1, "A cancelled rank sent another Outlook restriction.");

        var central = assembly.GetType("OLS.AddIn.CentralMailList",true);
        CheckNativeScrollbar(assembly,central);
        var viewport = central.GetMethod("EstimateVisibleRows",BindingFlags.NonPublic|BindingFlags.Static);
        int Rows(double viewSize, double height, double median) =>
            (int)viewport.Invoke(null,new object[] {1000,viewSize,height,median});
        Require(Rows(5,500,10) == 50 && Rows(95,500,20) < 32 && Rows(-1,500,20) == 25 &&
            Rows(100,500,0) == 0, "Scroll range used an unreliable viewport capacity.");
        var measure = central.GetMethod("MeasureRowHeight",BindingFlags.NonPublic|BindingFlags.Static)
            .MakeGenericMethod(typeof(string));
        Func<string,string> first = node => node == "grid" ? "scrollbar" :
            node == "group" ? "letter" : node == "nested-group" ? "second" : null;
        Func<string,string> next = node => node == "scrollbar" ? "group" :
            node == "group" ? "nested-group" : node == "letter" ? "cut-off" : null;
        Func<string,(bool Group,bool Row,bool Offscreen,Rect Bounds)> inspect = node =>
        {
            if (node == "scrollbar") return (false,false,false,new Rect(383,0,17,514));
            if (node == "group" || node == "nested-group") return (true,false,false,new Rect(0,0,400,28));
            if (node == "cut-off") return (false,true,false,new Rect(0,480,380,150));
            return (false,true,false,new Rect(0,node == "letter" ? 28 : 200,380,93));
        };
        var rowHeight = (double)measure.Invoke(null,new object[] {
            "grid", new Rect(0,0,400,514), first, next, inspect, (Func<bool>)(()=>true)
        });
        Require(rowHeight == 93 && Rows(100,514,rowHeight) == 6,
            "A misleading 100% UIA view lost nested mail-row heights or measured a group header.");
        int visits = 0, siblings = 0;
        Func<string,(bool,bool,bool,Rect)> countNode = node =>
        { visits++; return (false,false,false,Rect.Empty); };
        (double Height, int Visits, int Siblings) BoundedMeasure(Func<bool> current)
        {
            visits = siblings = 0;
            var height = (double)measure.Invoke(null,new object[] {"grid",new Rect(0,0,400,514),
                (Func<string,string>)(_=>"row"),(Func<string,string>)(_=>{siblings++;return "row";}),countNode,current});
            return (height,visits,siblings);
        }
        Require(BoundedMeasure(()=>true) == (0d,24,23) && BoundedMeasure(()=>visits<3) == (0d,3,2),
            "Reading nested viewport geometry exceeded its node or cancellation limit.");
        var wheel = central.GetMethod("WheelNotches",BindingFlags.NonPublic|BindingFlags.Static);
        Require((int)wheel.Invoke(null,new object[] {50d,0.01d,false}) == 96 &&
            (int)wheel.Invoke(null,new object[] {50d,0.01d,true}) == 8,
            "Wheel step or correction exceeded its limit.");
        var center = central.GetMethod("CenterNotches",BindingFlags.NonPublic|BindingFlags.Static);
        Require((int)center.Invoke(null,new object[] {3d,0.5d,2}) == 2 &&
            (int)center.Invoke(null,new object[] {-0.25d,0.5d,4}) == 0 &&
            (int)center.Invoke(null,new object[] {0d,0.5d,4}) == 0,
            "The centering move went beyond one page or guessed at the midpoint.");
        var wheelPoints = central.GetMethod("WheelPoints",BindingFlags.NonPublic|BindingFlags.Static);
        var points = ((IEnumerable<Point>)wheelPoints.Invoke(null,new object[] {
            new Rect(0,0,400,300),new Rect(300,0,60,300),new Rect(165,105,65,90),32d,1d
        })).Distinct().ToArray();
        Require(points.Length >= 2 && points.All(p=>p.X<368 &&
            !new Rect(300,0,60,300).Contains(p) && !new Rect(165,105,65,90).Contains(p)),
            "Wheel points did not exclude a scrollbar or overlay.");
        var readback = central.GetMethod("WaitForScrollReadback",BindingFlags.NonPublic|BindingFlags.Static);
        int elapsed = 0;
        int reads = 0;
        bool ObserveWheel(bool sent, Func<int,bool> wait, Func<bool> settled) =>
            (bool)readback.Invoke(null,new object[] {sent,wait,settled});
        Require(ObserveWheel(true, ms => { elapsed += ms; return true; }, () => ++reads == 3) &&
            elapsed == 160 && reads == 3, "A late selected row was discarded before the wheel had settled.");
        elapsed = 0;
        reads = 0;
        Require(!ObserveWheel(true, ms => { elapsed += ms; return elapsed <= 65; }, () => { reads++; return false; }) &&
            reads == 1, "Wheel readback kept inspecting after cancellation.");
        elapsed = 0;
        Require(!ObserveWheel(false, ms => { elapsed += ms; return true; }, () => false) && elapsed == 165,
            "An unconfirmed wheel message waited past its readback budget.");
        var budget = Activator.CreateInstance(central.GetNestedType("ScrollBudget",BindingFlags.NonPublic),true);
        var reverse = budget.GetType().GetMethod("Reverse",Instance);
        var takeStep = budget.GetType().GetMethod("TakeStep",Instance);
        foreach (string name in new[] {"TryCenter","TryChangePoint"})
        {
            var takeOne = budget.GetType().GetMethod(name,Instance);
            Require((bool)takeOne.Invoke(budget,null) && !(bool)takeOne.Invoke(budget,null),
                "A new selection snapshot reset a one-shot scroll correction.");
        }
        Require((bool)reverse.Invoke(budget,null) && (bool)reverse.Invoke(budget,null) &&
            !(bool)reverse.Invoke(budget,null), "A third reversal was allowed.");
        for (int i = 0; i < 20; i++) Require((bool)takeStep.Invoke(budget,null), "Scroll budget cut off a valid step.");
        Require(!(bool)takeStep.Invoke(budget,null), "Scroll budget allowed a 21st step.");
        var cause = budget.GetType().GetProperty("StopCause",Instance);
        Require(cause.GetValue(budget).ToString()=="step_limit", "Step exhaustion lost its diagnostic reason.");
        var budgetType = budget.GetType();
        long clock = 0;
        var timed = Activator.CreateInstance(budgetType, Instance, null, new object[] { (Func<long>)(() => clock) }, null);
        var beginProbe = budgetType.GetMethod("BeginProbe", Instance);
        var endProbe = budgetType.GetMethod("EndProbe", Instance);
        var remaining = budgetType.GetProperty("RemainingMilliseconds", Instance);
        var timeoutReason = budgetType.GetProperty("TimeoutReason", Instance);
        beginProbe.Invoke(timed, new object[] { false });
        clock = 1600;
        Require(!(bool)takeStep.Invoke(timed, null) && cause.GetValue(timed).ToString() == "none" &&
            timeoutReason.GetValue(timed).ToString() == "viewport_probe_timeout",
            "Preparation timeout was reported as a native scroll timeout or allowed movement.");
        endProbe.Invoke(timed, null);
        clock = 5000;
        beginProbe.Invoke(timed, new object[] { false });
        clock += 1000;
        Require((bool)takeStep.Invoke(timed, null) && (int)remaining.GetValue(timed) == 1600,
            "Cross-folder readiness or viewport preparation consumed the first native move's budget.");
        clock += 600;
        endProbe.Invoke(timed, null);
        clock = 10000;
        beginProbe.Invoke(timed, new object[] { true });
        clock += 1250;
        Require((int)remaining.GetValue(timed) == 350, "A final visibility check used the scroll stopwatch.");
        endProbe.Invoke(timed, null);
        beginProbe.Invoke(timed, new object[] { false });
        Require((int)remaining.GetValue(timed) == 1000, "Cross-folder stability or read-only verification depleted scrolling time.");
        clock += 1000;
        Require(!(bool)takeStep.Invoke(timed, null) && cause.GetValue(timed).ToString() == "time_limit",
            "A late provider result could start a move after the time budget or report the wrong stop cause.");
        endProbe.Invoke(timed, null);

        object CrossBudget() => Activator.CreateInstance(budgetType, Instance, null,
            new object[] { true, (Func<long>)(() => clock) }, null);
        var cross = CrossBudget();
        clock += 5000;
        beginProbe.Invoke(cross, new object[] { false });
        clock += 2200;
        Require((int)remaining.GetValue(cross) == 800,
            "A 2.2 second cross-folder probe expired or charged time spent before view preparation.");
        endProbe.Invoke(cross, null);
        clock += 500;
        beginProbe.Invoke(cross, new object[] { false });
        Require((int)remaining.GetValue(cross) == 300, "Ranked probing or selection recovery renewed the cross-folder deadline.");
        var markStage = budgetType.GetMethod("MarkProbeStage", Instance);
        markStage.Invoke(cross, new[] { Enum.Parse(markStage.GetParameters()[0].ParameterType, "ranked_viewport") });
        clock += 300;
        Require(!(bool)takeStep.Invoke(cross, null) && timeoutReason.GetValue(cross).ToString() == "viewport_probe_timeout" &&
            (long?)budgetType.GetProperty("ProbeElapsedMs", Instance).GetValue(cross) == 3000L &&
            (int?)budgetType.GetProperty("ProbeLimitMs", Instance).GetValue(cross) == 3000 &&
            budgetType.GetProperty("ProbeTimeoutStage", Instance).GetValue(cross).ToString() == "ranked_viewport",
            "The cross-folder deadline did not preserve the timed-out probe stage and duration.");
        endProbe.Invoke(cross, null);
        beginProbe.Invoke(cross, new object[] { true });
        Require((int)remaining.GetValue(cross) == 2500 && !(bool)takeStep.Invoke(cross, null),
            "The final read-only visibility check did not apply the cross-folder verification limit or allowed movement.");
        endProbe.Invoke(cross, null);

        var crossMotion = CrossBudget();
        beginProbe.Invoke(crossMotion, new object[] { false });
        clock += 2999;
        Require((bool)takeStep.Invoke(crossMotion, null) && (int)remaining.GetValue(crossMotion) == 1600,
            "The first cross-folder move did not start an independent movement budget.");
        clock += 1600;
        Require(!(bool)takeStep.Invoke(crossMotion, null) &&
            timeoutReason.GetValue(crossMotion).ToString() == "budget_exhausted" &&
            budgetType.GetProperty("ProbeElapsedMs", Instance).GetValue(crossMotion) == null,
            "Cross-folder movement inherited more time or reported a preparation timeout.");
        endProbe.Invoke(crossMotion, null);
        beginProbe.Invoke(crossMotion, new object[] { true });
        clock += 2500;
        Require((int)remaining.GetValue(crossMotion) == 0 &&
            timeoutReason.GetValue(crossMotion).ToString() == "viewport_probe_timeout" &&
            budgetType.GetProperty("ProbeTimeoutStage", Instance).GetValue(crossMotion).ToString() == "verify_visibility" &&
            (int?)budgetType.GetProperty("ProbeLimitMs", Instance).GetValue(crossMotion) == 2500,
            "Late final verification was reported as expired motion or used the wrong limit.");
        endProbe.Invoke(crossMotion, null);
        Console.WriteLine("PASS cross-folder reselection, manual takeover, DASL UTC boundaries and bounded scrolling");
    }

    private static void CheckColdPreviewProbe(Assembly assembly)
    {
        var type = assembly.GetType("OLS.AddIn.ColdPreviewProbe", true);
        var core = type.GetMethod("TrySelectCoreAsync", Instance).MakeGenericMethod(typeof(object));
        object probe = Activator.CreateInstance(type, true);
        object row = new object();
        bool enabled = false;
        long clock = 0;
        int reads = 0, confirmations = 0, selects = 0;

        string Run(object window, Func<Task<bool>> confirm, Func<object> selectedRow,
            CancellationToken token = default)
        {
            var task = (Task)core.Invoke(window, new object[] {
                (Func<bool>)(() => enabled), (Func<long>)(() => clock), (Func<bool>)(() => true),
                confirm, selectedRow, (Func<object,object,bool>)ReferenceEquals,
                (Func<object,Action>)(_ => () => selects++), token
            });
            task.GetAwaiter().GetResult();
            return task.GetType().GetProperty("Result").GetValue(task).ToString();
        }
        Task<bool> Confirm() { confirmations++; return Task.FromResult(true); }
        object Read() { reads++; return row; }

        Require(Run(probe, Confirm, Read) == "disabled" && reads == 0 && confirmations == 0 && selects == 0,
            "Disabled cold-preview prototype queried Outlook or the list.");
        enabled = true;
        Require(Run(probe, Confirm, Read) == "selection_requested" && reads == 2 && confirmations == 1 && selects == 1 &&
            Run(probe, Confirm, Read) == "already_attempted" && selects == 1,
            "Cold preview did not confirm the same row or attempted selection more than once in one Explorer.");
        object another = Activator.CreateInstance(type, true);
        Require(Run(another, () => Task.FromResult(false), Read) == "identity_changed" && selects == 1,
            "Preview changed selection after the original identity check failed.");
        another = Activator.CreateInstance(type, true);
        Require(Run(another, Confirm, () => new object()) == "row_unavailable" && selects == 1,
            "Preview selected a replacement UIA row.");
        another = Activator.CreateInstance(type, true);
        Require(Run(another, () => { clock = 301; return Task.FromResult(true); }, Read) == "expired" && selects == 1,
            "A late original-identity result started a UIA selection.");
        another = Activator.CreateInstance(type, true);
        Require(Run(another, Confirm, Read, new CancellationToken(true)) == "interrupted" && selects == 1,
            "A cancelled navigation changed the selection.");
        Console.WriteLine("PASS optional one-shot cold preview, exact identity, cancellation and deadline");
    }

    private static void CheckCentralFilter(Assembly assembly)
    {
        const BindingFlags members = BindingFlags.Static | BindingFlags.NonPublic;
        var builder = assembly.GetType("OLS.AddIn.DaslFilterBuilder", true);
        var native = assembly.GetType("OLS.AddIn.NativeFolderView", true);
        var single = builder.GetMethod("BuildSingleMailFilter", members);
        var utcMinute = native.GetMethod("FormatDaslUtcMinute", members);
        var culture = System.Globalization.CultureInfo.GetCultureInfo("zh-TW");
        var start = new DateTime(2026, 12, 1, 16, 0, 0, DateTimeKind.Utc);
        string DateLiteral(DateTime utc) => (string)utcMinute.Invoke(null, new object[] { utc, culture });
        const string received = "\"urn:schemas:httpmail:datereceived\"";

        string messageId = (string)single.Invoke(null, new object[] { "<o'neil@example.test>", null, null, culture });
        Require(messageId == "\"http://schemas.microsoft.com/mapi/proptag/0x1035001F\" = '<o''neil@example.test>'",
            "The single-mail predicate did not quote the transport ID as an equality literal.");
        string fallback = (string)single.Invoke(null, new object[] { null, start.AddSeconds(47), "測試 O'Neil", culture });
        Require(fallback.Contains("= '測試 O''Neil'") && fallback.Contains(received + " >= '" + DateLiteral(start.AddMinutes(-1)) + "'") &&
            fallback.Contains(received + " < '" + DateLiteral(start.AddMinutes(2)) + "'"),
            "The single-mail fallback did not preserve the subject literal and UTC minute band.");

        var compose = native.GetMethod("ComposeOlsFilter", members);
        string Compose(string original, string applied) => (string)compose.Invoke(null, new object[] { original, applied });
        string first = Compose("@SQL=first OR second", "previous result");
        string replaced = Compose("@SQL=first OR second", "next result");
        Require(first == "(first OR second) AND (previous result)" && replaced == "(first OR second) AND (next result)" &&
            Compose("", "@SQL=next result") == "next result",
            "The central predicate did not preserve parentheses and permit replacing the previous restriction.");
        var unique = native.GetMethod("IsUniqueOriginal", members);
        bool Unique(Array ids) => (bool)unique.Invoke(null, new object[] { ids, "OUTLOOK-ID",
            (Func<string, string, bool>)((left, right) => string.Equals(left, right, StringComparison.OrdinalIgnoreCase)) });
        Require(Unique(new object[,] { { "outlook-id" } }) &&
            !Unique(new object[,] { { "outlook-id" }, { "different-original" } }) &&
            !Unique(new object[,] { { "different-original" } }) &&
            !Unique(new object[,] { { null } }), "An ambiguous or different message could be treated as the exact original.");

        var contains = native.GetMethod("ContainsOriginal", members);
        bool Contains(string[] ids, bool duplicates) => (bool)contains.Invoke(null, new object[] { ids, "original",
            (Func<string, string, bool>)((left, right) => string.Equals(left, right, StringComparison.OrdinalIgnoreCase)), duplicates });
        Require(Contains(new[] { "second-copy", "ORIGINAL" }, true) && !Contains(new[] { "second-copy", "original" }, false) &&
            !Contains(new[] { "second-copy" }, true) && !Contains(Enumerable.Repeat("original", 11).ToArray(), true),
            "Duplicate-capable lookup did not require the intended message and enforce its candidate limit.");
        var validateImport = native.GetMethod("ValidateImportEntries", members);
        var expected = new HashSet<string>(new[] { "kept", "moved" }, StringComparer.OrdinalIgnoreCase);
        HashSet<string> Imported(Array ids) => (HashSet<string>)validateImport.Invoke(null, new object[] { ids, expected });
        Require(Imported(new object[,] { { "KEPT" } }).SetEquals(new[] { "kept" }) &&
            Imported(new object[0]).Count == 0 && Imported(new object[,] { { "kept" }, { "external" } }) == null &&
            Imported(new object[,] { { "kept" }, { "KEPT" } }) == null && Imported(new object[,] { { null } }) == null,
            "An import could not retain a verified subset or accepted an unrelated, duplicated or invalid Outlook row.");

        var includes = assembly.GetType("OLS.AddIn.ThisAddIn", true).GetMethod("CentralFilterIncludesFolder", members);
        var request = new MailSearchRequest { StoreIds = new[] { "a", "b" } };
        bool Includes(string store, string path) => (bool)includes.Invoke(null, new object[] { request, store, path });
        Require(Includes("a", "ROOT/Current") && !Includes("c", "ROOT/Current"), "Selected stores were not respected.");
        request.StoreId = "a";
        request.FolderPathExact = "root/current";
        Require(Includes("a", "ROOT\\Current") && !Includes("a", "ROOT/Current/Child") && !Includes("b", "ROOT/Current"),
            "Exact folder scope accepted another folder or store.");
        request.FolderPathExact = null;
        request.FolderPathPrefix = "root/current";
        Require(Includes("a", "ROOT/Current/Child") && !Includes("a", "ROOT/CurrentOther"),
            "Folder-prefix scope crossed a folder boundary.");
        Console.WriteLine("PASS quoted identity and date, bounded true duplicates, verified import subset and scoped folder");
    }

    private static void CheckCentralImportDatePruning(Assembly assembly)
    {
        const BindingFlags members = BindingFlags.Static | BindingFlags.NonPublic;
        var native = assembly.GetType("OLS.AddIn.NativeFolderView", true);
        var build = native.GetMethod("BuildImportDatePredicate", members);
        var culture = (System.Globalization.CultureInfo)System.Globalization.CultureInfo.GetCultureInfo("zh-TW").Clone();
        culture.DateTimeFormat.ShortDatePattern = "yyyy/MM/dd";
        culture.DateTimeFormat.ShortTimePattern = "HH:mm:ss";
        var midnight = new DateTimeOffset(2026, 12, 2, 0, 0, 0, TimeSpan.Zero);
        CentralFilterMatch Match(string entry, DateTimeOffset date) => new CentralFilterMatch
        {
            StoreId = "synthetic-store", EntryId = entry, InternetMessageId = "<" + entry + "@example.test>",
            ReceivedUtc = date.ToUnixTimeSeconds(), Subject = "synthetic subject"
        };
        string Predicate(params CentralFilterMatch[] matches) =>
            (string)build.Invoke(null, new object[] { matches, culture });
        const string received = "\"urn:schemas:httpmail:datereceived\"";
        string corrected = Predicate(Match("before-midnight", midnight.AddSeconds(-20)),
                                     Match("after-midnight", midnight.AddSeconds(20)));
        Require(corrected != null && corrected.Contains(received + " >= '2026/12/01 23:57'") &&
            corrected.Contains(received + " < '2026/12/02 00:03'") &&
            corrected.Contains("'<before-midnight@example.test>'") && corrected.Contains("'<after-midnight@example.test>'"),
            "Date narrowing lost a midnight boundary, used seconds, or failed to retain the candidate identities.");

        string sparse = Predicate(Match("newest", midnight), Match("old", midnight.AddDays(-270)),
                                  Match("middle-older", midnight.AddDays(-120)), Match("middle-newer", midnight.AddDays(-119)));
        Require(sparse != null, "Sparse valid dates did not produce a bounded import predicate.");
        string[] windows = sparse.Split(new[] { received + " >= " }, StringSplitOptions.None);
        int IdentityWindow(string entry) =>
            Array.FindIndex(windows, window => window.Contains("'<" + entry + "@example.test>'"));
        int newest = IdentityWindow("newest");
        int old = IdentityWindow("old");
        int middle = IdentityWindow("middle-older");
        Require(windows.Length == 4 && newest > 0 && old > 0 && middle > 0 &&
            new[] { newest, old, middle }.Distinct().Count() == 3 && IdentityWindow("middle-newer") == middle,
            "Date clustering failed to form three disjoint windows with only their original identities.");

        var invalid = Match("date-sentinel", midnight);
        invalid.ReceivedUtc = long.MaxValue;
        Require(Predicate(Match("valid", midnight), invalid) == null,
            "An invalid candidate timestamp was silently omitted from a narrowed batch.");

        var expected = new HashSet<string>(new[] { "present", "stale-date" }, StringComparer.OrdinalIgnoreCase);
        var present = Match("present", midnight);
        var missing = Match("stale-date", midnight.AddDays(-2));
        var missingPredicate = native.GetMethod("BuildMissingIdentityPredicate", members);
        string OnlyMissing(CentralFilterMatch[] candidates, params string[] known) =>
            (string)missingPredicate.Invoke(null,
                new object[] { candidates, new HashSet<string>(known, StringComparer.OrdinalIgnoreCase), culture });
        string targeted = OnlyMissing(new[] { present, missing }, "present");
        Require(targeted.Contains("'<stale-date@example.test>'") &&
            !targeted.Contains("'<present@example.test>'"),
            "Partial date proof widened the fallback to all identities.");
        missing.InternetMessageId = present.InternetMessageId;
        Require(OnlyMissing(new[] { present, missing }, "present").Contains("'<present@example.test>'"),
            "A shared transport identity was lost even though one of its candidates needed verification.");
        Require(OnlyMissing(new[] { present, missing }, "present", "stale-date").Length == 0,
            "A verified set requested a redundant raw predicate.");

        var prefix = native.GetMethod("SameCandidatePrefix", members);
        bool Same(CentralFilterMatch[] original, CentralFilterMatch[] fresh) =>
            (bool)prefix.Invoke(null, new object[] { original, fresh });
        Require(Same(new[] { present, missing }, new[] { present, missing }) &&
            !Same(new[] { present, missing }, new[] { missing, present }) &&
            !Same(new[] { present, missing }, new[] { present }), "A changed ordered prefix reused a live proof.");
        var changed = Match("present", midnight);
        changed.LocationPending = true;
        Require(!Same(new[] { present }, new[] { changed }), "A pending location reused a live proof.");

        var validate = native.GetMethod("ValidateImportEntries", members);
        var liveRows = new[] { "present", "fresh-unindexed-copy" };
        Require(validate.Invoke(null, new object[] { liveRows, expected }) == null,
            "An unindexed live copy was accepted because the raw row count was within the import cap.");
        var projection = native.GetMethod("ValidateImportEntryRows", members);
        var defaultRows = new object[,] {
            { "present", "stale-date" },
            { "ignored synthetic subject", "ignored synthetic subject" },
            { "ignored date", "ignored date" }
        };
        var defaultIds = (HashSet<string>)projection.Invoke(null, new object[] { defaultRows, expected, 3 });
        Require(defaultIds.SetEquals(expected), "Default columns lost the EntryID projection.");
        defaultRows[0, 1] = "unexpected";
        Require(projection.Invoke(null, new object[] { defaultRows, expected, 3 }) == null,
            "Default columns hid an unexpected native EntryID.");
        Console.WriteLine("PASS bounded UTC date clustering, targeted fallback, changed prefix and live duplicates");
    }

    private static void CheckViewFilterRecovery(Assembly assembly, string diagnostics)
    {
        var native = assembly.GetType("OLS.AddIn.NativeFolderView", true);
        var snapshot = native.GetNestedType("Snapshot", BindingFlags.NonPublic);
        object View(string folder, string filter, string xml)
        {
            var value = Activator.CreateInstance(snapshot, true);
            snapshot.GetField("Store", Instance).SetValue(value, "store");
            snapshot.GetField("Folder", Instance).SetValue(value, folder);
            snapshot.GetField("View", Instance).SetValue(value, "Table");
            snapshot.GetField("Filter", Instance).SetValue(value, filter);
            snapshot.GetField("Xml", Instance).SetValue(value, xml);
            return value;
        }
        var owned = View("folder-a", "@SQL= exact filter", "small width");
        var matches = snapshot.GetMethod("MatchesFilter", Instance);
        bool Matches(object active) => (bool)matches.Invoke(owned, new[] { active });
        Require(Matches(View("folder-a", "exact filter", "wide columns and different sorting")) &&
            !Matches(View("folder-a", "new filter", "small width")) && !Matches(View("folder-b", "exact filter", "small width")),
            "Ownership was orphaned by layout changes or accepted a foreign filter or folder.");
        var owner = Activator.CreateInstance(native, Instance, null, new object[] { null, null, null, null, null }, null);
        var state = native.GetNestedType("OlsFilterState", BindingFlags.NonPublic);
        var ownership = native.GetField("olsFilter", Instance);
        ownership.SetValue(owner, Activator.CreateInstance(state, Instance, null,
            new[] { View("folder-a", "original", ""), owned, (object)false, owned }, null));
        Run(owner, "ReleaseDepartedOlsFilter", new object[] { null });
        Require(ownership.GetValue(owner) != null, "An unresolved current view discarded ownership prematurely.");
        Run(owner, "ReleaseDepartedOlsFilter", View("folder-b", "exact filter", ""));
        Require(ownership.GetValue(owner) == null, "Leaving a folder with no journal entries retained its in-memory ownership.");

        var type = assembly.GetType("OLS.AddIn.ViewFilterJournal", true);
        string path = Path.Combine(diagnostics, "active-view-filters-test.json");
        object Journal(string profile) => Activator.CreateInstance(type, Instance, null, new object[] { profile, path }, null);
        var record = type.GetMethod("Record", Instance);
        bool Record(object journal, string folder, string original, string applied, string pending, bool newOwner = false) =>
            (bool)record.Invoke(journal, new object[] { "store", folder, "Table", original, applied, pending, newOwner });
        Array Entries(object journal) => (Array)type.GetMethod("Entries", Instance).Invoke(journal, null);
        const string original = "fixture original condition for recovery";
        Require(Record(Journal("profile-a"), "folder-a", original, "applied filter", "pending filter") &&
            Record(Journal("profile-a"), "folder-b", "", "second", null) &&
            Record(Journal("profile-b"), "folder-a", "", "third", null), "Failed to persist filter recovery intents.");
        string contents = File.ReadAllText(path);
        Require(!contents.Contains(original) && !contents.Contains("pending filter") && !contents.Contains("folder-a") &&
            Entries(Journal("profile-a")).Length == 2 && Entries(Journal("profile-b")).Length == 1,
            "Restart lost a journal entry, mixed profiles or wrote plain-text recovery data.");
        Require(!Record(Journal("profile-a"), "folder-a", "wrong original", "@SQL= pending filter", "next", true),
            "A surviving pending filter could be taken over as a new original after restart.");
        var foreign = native.GetMethod("HasForeignJournalFilter", BindingFlags.Static | BindingFlags.NonPublic);
        bool Foreign(string folder, string view, string filter) => (bool)foreign.Invoke(null,
            new object[] { Entries(Journal("profile-a")), "store", folder, view, filter });
        Require(Foreign("folder-c", "table", "@SQL= pending filter") && Foreign("folder-c", "Table", "applied filter") &&
            !Foreign("folder-a", "Table", "applied filter") && !Foreign("folder-c", "Different view", "applied filter") &&
            !Foreign("folder-c", "Table", original), "An inherited filter was taken as original, or a valid original was rejected.");
        Require(Record(Journal("profile-a"), "folder-b", "applied filter", "second", null) &&
            !Foreign("folder-b", "Table", "applied filter"), "An exact destination journal's original lost to a foreign match.");
        Run(Journal("profile-a"), "Remove", "store", "folder-a", "Table");
        Require(Entries(Journal("profile-a")).Length == 1 && Entries(Journal("profile-b")).Length == 1,
            "Removing the restored journal entry cleared an unrelated folder or profile.");
        Console.WriteLine("PASS view ownership across layout changes and encrypted recovery across reopens");
    }

    private static void CheckCentralPane(object pane, PaneFilterCheck client, Func<int> applyCount, Func<int> restoreRequests)
    {
        var apply = Element<Button>(pane, "applyCentralFilter");
        var restore = Element<Button>(pane, "restoreCentralFilter");
        Require((string)apply.Content == "導入中央篩選" && !restore.IsEnabled,
            "Central filtering did not start with one import command and inactive restore.");
        var getRequest = pane.GetType().GetMethod("CurrentCentralRequest", Instance);
        var snapshot = (MailSearchRequest)getRequest.Invoke(pane, null);
        Require(snapshot?.StoreIds?.Length > 0, "Central filtering could not capture a completed request.");
        string originalStore = snapshot.StoreIds[0];
        snapshot.StoreIds[0] = "modified-copy";
        var fresh = (MailSearchRequest)getRequest.Invoke(pane, null);
        Require(fresh.StoreIds[0] == originalStore && !ReferenceEquals(fresh.FromAddresses, snapshot.FromAddresses),
            "Central filtering exposed mutable arrays from the paging request.");
        Run(pane, "ShowCentralFilterStatus", "正在套用中央篩選…");
        Run(pane, "UpdateCentralFilterActions", true, true, true);
        Require(!apply.IsEnabled && !restore.IsEnabled &&
            Element<TextBlock>(pane, "centralFilterStatus").Visibility == Visibility.Visible,
            "A pending central filter did not show status and guard repeated actions.");
        var status = Element<TextBlock>(pane, "centralFilterStatus");
        var strip = Element<Border>(pane, "syncProgressPanel");
        var completeCount = pane.GetType().GetMethod("CompleteCentralFilterCount", Instance);
        bool CompleteCount(long count) => (bool)completeCount.Invoke(pane, new object[] { 50, count });
        var originalProgress = strip.Visibility;
        Run(pane, "UpdateCentralFilterActions", true, false, true);
        Run(pane, "ShowCentralFilterImportResult", 50, 51L, true);
        Require(status.Text.Contains("已導入 50 封") && status.Text.Contains("正在統計總數…") &&
            apply.IsEnabled && restore.IsEnabled && strip.Visibility == originalProgress,
            "A pending total changed the displayed import count, blocked actions, or reopened the progress strip.");
        Run(pane, "CancelCentralFilterCountStatus");
        Require(!CompleteCount(1414) && status.Text.Contains("初次查詢至少命中 51 封") && !status.Text.Contains("正在統計總數"),
            "A cancelled background count presented the confirmed lower bound as an exact total or stayed pending.");
        Run(pane, "ShowCentralFilterImportResult", 50, 51L, true);
        Require(CompleteCount(1414), "The active background count could not complete its pending status.");
        Run(pane, "CancelCentralFilterCountStatus");
        Require(!CompleteCount(9) && status.Text.Contains("已導入 50 封") &&
            status.Text.Contains("目前索引共命中 " + (1414L).ToString("N0") + " 封"),
            "An old cancellation replaced the exact count for a newer import.");
        Run(pane, "ShowCentralFilterImportResult", 50, 51L, true);
        Run(pane, "ShowCentralFilterStatus", "已還原中央清單");
        Run(pane, "CancelCentralFilterCountStatus");
        Require(!CompleteCount(1414) && status.Text == "已還原中央清單",
            "An old completion or cancellation replaced a later native filter status.");
        Run(pane, "ShowCentralFilterStatus", "已導入 12 封，共 12 封。");
        Run(pane, "UpdateCentralFilterActions", true, false, true);
        int before = restoreRequests();
        Run(pane, "Schedule", null, false, 0, false);
        Drain();
        Require(restoreRequests() == before && (string)apply.Content == "導入中央篩選",
            "A background refresh requested a central restore or marked the manual filter stale.");
        var searchInput = Element<TextBox>(pane, "input");
        searchInput.Text += " restore-test";
        Drain();
        Require(restoreRequests() == before + 1 && (string)apply.Content == "更新中央篩選" && restore.IsEnabled &&
            Element<TextBlock>(pane, "centralFilterStatus").Text.Contains("條件已變更") && applyCount() == 0,
            "A committed edit did not retain the manual import and offer a refresh.");
        Run(pane, "ConfirmCentralFilterCriteria");
        Require((string)apply.Content == "導入中央篩選", "A confirmed manual update left the filter stale.");

        var independentSubject = Element<TextBox>(pane, "subject");
        independentSubject.Text = "獨立主旨";
        Element<CheckBox>(pane, "attached").IsChecked = true;
        var delayed = new TaskCompletionSource<SearchPage>(TaskCreationOptions.RunContinuationsAsynchronously);
        client.DelayNext = delayed;
        searchInput.Text = "obsolete-query";
        Drain();
        Require(client.DelayNext == null, "A query was not pending before testing the clear button.");
        var oldComposition = StartComposition(searchInput);
        searchInput.Text = "正在組字";
        int queries = client.searchCount;
        before = restoreRequests();
        var clear = Element<Button>(pane, "clearSearchInput");
        Require(System.Windows.Automation.AutomationProperties.GetAutomationId(clear) == "OlsClearSearchInput",
            "The clear search button has no stable accessibility ID.");
        clear.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Require(client.searchCount == queries + 1 && string.IsNullOrEmpty(client.latest.Query) &&
            client.latest.SubjectContains == "獨立主旨" && client.latest.HasRealAttachment == true,
            "Clearing the search input was delayed or discarded separately entered conditions.");
        var late = new TextCompositionEventArgs(Keyboard.PrimaryDevice, oldComposition)
        { RoutedEvent = TextCompositionManager.PreviewTextInputEvent };
        searchInput.RaiseEvent(late);
        delayed.SetResult(new SearchPage { Items = new[] { new SearchCard { StoreId = "bench", EntryId = "obsolete-query" } } });
        Drain();
        Require(late.Handled && searchInput.Text.Length == 0 && client.searchCount == queries + 1 &&
            restoreRequests() == before + 1 && Element<ListBox>(pane, "list").Items.Cast<SearchCard>().All(x => x.EntryId != "obsolete-query"),
            "A cleared composition or a superseded search response survived the clear action.");
        Run(pane, "ShowCentralFilterStatus", (object)null);
        Run(pane, "UpdateCentralFilterActions", false, false, false);
        Console.WriteLine("PASS central criteria snapshot, background total status ownership, and immediate keyword clear across IME and stale search");
    }

    private static void CheckNavigationTelemetry(Assembly assembly)
    {
        var central = assembly.GetType("OLS.AddIn.CentralMailList", true);
        var budgetType = central.GetNestedType("ScrollBudget", BindingFlags.NonPublic);
        var position = assembly.GetType("OLS.AddIn.DateScrollbar", true)
            .GetNestedType("Position", BindingFlags.NonPublic);
        object budget = Activator.CreateInstance(budgetType, true);
        void Read(double value, double maximum)
        {
            object sample = Activator.CreateInstance(position, Instance, null,
                new object[] { value, 0d, maximum, 1d, 6d, false }, null);
            budgetType.GetMethod("ObserveScroll", Instance).Invoke(budget, new[] { sample });
        }
        Read(71.5, 16802);
        Read(59.5, 16802);
        Read(30, 5000);
        budgetType.GetProperty("ClosedLoopDirection", Instance).SetValue(budget, -1);
        var evidence = assembly.GetType("OLS.AddIn.ViewportAnchorEvidence", true);
        budgetType.GetProperty("Anchor", Instance).SetValue(budget,
            Activator.CreateInstance(evidence, Instance, null, new[] {
                Enum.Parse(assembly.GetType("OLS.AddIn.ViewportDirection", true), "Up"),
                Enum.Parse(assembly.GetType("OLS.AddIn.ViewportAnchorSource", true), "Rows"),
                (object)6, 2, (int?)14,
                Enum.Parse(assembly.GetType("OLS.AddIn.ViewportAnchorScanStop", true), "SampleLimit"),
                96, 7
            }, null));
        const BindingFlags members = BindingFlags.Static | BindingFlags.NonPublic;
        var format = assembly.GetType("OLS.AddIn.PaneTiming", true).GetMethod("NavigationJson", members);
        object reason = Enum.Parse(assembly.GetType("OLS.AddIn.NavigationReason", true), "dir_zero");
        object preview = Enum.Parse(assembly.GetType("OLS.AddIn.ColdPreviewProbeResult", true), "not_attempted");
        string json = (string)format.Invoke(null, new object[] {
            0L, null, null, false, false, true, false, false, reason, budget, preview, false, null
        });
        Require(new[] { "\"scrollStart\":71.5", "\"scrollEnd\":59.5", "\"scrollMax\":16802",
            "\"closedLoopDir\":-1", "\"anchorSource\":\"rows\"", "\"anchorRows\":6",
            "\"anchorGroups\":2", "\"anchorScanStop\":\"SampleLimit\"", "\"anchorVisitedNodes\":96",
            "\"anchorVisibleRows\":7", "\"targetDeltaDays\":14", "\"visibleMs\":null",
            "\"probeTimeoutStage\":\"none\"", "\"probeElapsedMs\":null", "\"probeLimitMs\":null",
            "\"usedViewFilter\":false", "\"viewFilterMode\":\"none\"", "\"viewFilterMs\":null" }
            .All(field => json.Contains(field)), "Navigation diagnostics lost bounded numeric scroll evidence.");

        long clock = 0;
        var cross = Activator.CreateInstance(budgetType, Instance, null,
            new object[] { true, (Func<long>)(() => clock) }, null);
        budgetType.GetMethod("BeginProbe", Instance).Invoke(cross, new object[] { false });
        var stage = central.GetNestedType("ProbeStage", BindingFlags.NonPublic);
        budgetType.GetMethod("MarkProbeStage", Instance).Invoke(cross, new[] { Enum.Parse(stage, "ranked_viewport") });
        clock = 3021;
        reason = budgetType.GetProperty("TimeoutReason", Instance).GetValue(cross);
        json = (string)format.Invoke(null, new object[] {
            0L, null, null, true, false, true, false, false, reason, cross, preview, true, 12.5
        });
        Require(new[] { "\"reason\":\"viewport_probe_timeout\"", "\"budgetStop\":\"none\"",
            "\"probeTimeoutStage\":\"ranked_viewport\"", "\"probeElapsedMs\":3021", "\"probeLimitMs\":3000",
            "\"usedViewFilter\":true", "\"viewFilterMode\":\"single_mail\"", "\"viewFilterMs\":12.5" }
            .All(field => json.Contains(field)), "Cross-folder preparation expiry was lost or reported as motion exhaustion.");
        Console.WriteLine("PASS numeric navigation diagnostics and changed-range isolation");
    }

    private static void CheckCentralImportTelemetry(Assembly assembly)
    {
        var type = assembly.GetType("OLS.AddIn.CentralImportTiming", true);
        var timing = Activator.CreateInstance(type, true);
        void Set(string member, object value)
        {
            var field = type.GetField(member, Instance);
            if (field != null) field.SetValue(timing, value);
            else type.GetProperty(member, Instance).SetValue(timing, value);
        }
        Set("QueueMs", 2.5d);
        Set("WorkerMs", 13.25d);
        Set("PreflightMs", 46.5d);
        Set("ApplyMs", 211.25d);
        Set("VerifyMs", 47.125d);
        Set("PreflightReads", 2);
        Set("DatePruned", true);
        Set("DateFallback", true);
        var format = assembly.GetType("OLS.AddIn.PaneTiming", true)
            .GetMethod("ViewFilterJson", BindingFlags.Static | BindingFlags.NonPublic);
        object mode = Enum.Parse(assembly.GetType("OLS.AddIn.ViewFilterMode", true), "search_ids");
        string json = (string)format.Invoke(null, new object[] {mode, true, 320.25d, 51L, 48, 48, timing, false});
        Require(new[] { "\"viewFilterMode\":\"search_ids\"", "\"usedViewFilter\":true", "\"viewFilterMs\":320.25",
            "\"olsMatched\":51", "\"confirmedInOriginalView\":48", "\"displayed\":48", "\"matchedExact\":false",
            "\"queueMs\":2.5", "\"workerMs\":13.25", "\"preflightMs\":46.5", "\"applyMs\":211.25",
            "\"verifyMs\":47.125", "\"preflightReads\":2", "\"datePruned\":true", "\"dateFallback\":true" }
            .All(field => json.Contains(field)),
            "Central import diagnostics lost a phase value or represented its lower bound as a precise count.");
        Console.WriteLine("PASS central import phase latency and lower-bound diagnostics");
    }

    private static void CheckNativeScrollbar(Assembly assembly,Type central)
    {
        const BindingFlags members = BindingFlags.NonPublic|BindingFlags.Static;
        var scrollbar = assembly.GetType("OLS.AddIn.DateScrollbar",true);
        var position = scrollbar.GetNestedType("Position",BindingFlags.NonPublic);
        object Range(double value,double maximum = 16802,bool readOnly = false,
            double small = 1,double large = 6,double minimum = 0) =>
            Activator.CreateInstance(position,Instance,null,new object[]{value,minimum,maximum,small,large,readOnly},null);
        var direction = position.GetMethod("MovedToward",Instance);
        var target = position.GetMethod("Target",Instance);
        var distance = position.GetMethod("DistanceToInterval",Instance);
        var before = Range(1);
        var after = Range(4);
        const double stalePercent = 0.00595;
        var readback = central.GetMethod("WaitForScrollReadback",members);
        double reportedPercent = stalePercent;
        double sampledValue = 1;
        int polls = 0;
        bool moved = (bool)readback.Invoke(null,new object[] {
            false,(Func<int,bool>)(_=>true),(Func<bool>)(() =>
            {
                sampledValue = ++polls < 3 ? 1 : 4;
                return (bool)direction.Invoke(before,new object[]{Range(sampledValue),1});
            })
        });
        Require(moved && polls==3 && sampledValue==4 && reportedPercent==stalePercent,
            "A stale SuperGrid percentage invalidated a genuine native scrollbar move.");
        Require(!(bool)direction.Invoke(before,new object[]{after,-1}) &&
            !(bool)direction.Invoke(before,new object[]{Range(4,17000),1}) &&
            !(bool)direction.Invoke(before,new object[]{Range(4,16802,true),1}),
            "An opposite movement, changed range or read-only scrollbar was accepted.");
        double? Target(object state,double lower,double upper,bool correcting = false) =>
            (double?)target.Invoke(state,new object[]{lower,upper,correcting});
        double Distance(object state,double lower,double upper) =>
            (double)distance.Invoke(state,new object[]{lower,upper});

        // The nearest interval edge is 5,000 native units away in each direction.
        var above = Range(1000,20000);
        var below = Range(12000,20000);
        Require(Math.Abs(Distance(above,30,35)-5000)<0.000001 &&
            Math.Abs(Distance(below,30,35)-5000)<0.000001 &&
            Target(above,30,35)==5000 && Target(below,30,35)==8000,
            "A distant scrollbar jump used the viewport midpoint or ignored the direction of the nearest edge.");
        foreach (double start in new[] {1000d,12000d})
        {
            double current = start;
            for (int step=0;step<20 && Distance(Range(current,20000),30,35)>0.000001;step++)
            {
                var next = Target(Range(current,20000),30,35);
                Require(next.HasValue && Distance(Range(next.Value,20000),30,35) <
                    Distance(Range(current,20000),30,35), "A distant jump failed to approach the estimated interval.");
                current = next.Value;
            }
            Require(Distance(Range(current,20000),30,35)<0.000001,
                "A distant scrollbar jump could not reach the interval within the existing step budget.");
        }
        Require(Target(Range(1000,100000),80,85)==5096 &&
            Target(Range(1000,12000),80,85)==4000 &&
            Target(Range(1100,20100,minimum:100),30,35)==5100,
            "A distant move exceeded its native-unit or full-range cap, or ignored the scrollbar minimum.");
        Require(Target(Range(1,1000),1,2)==7 && Target(above,30,35,true)==1003 &&
            Target(below,30,35,true)==11997 &&
            Target(Range(1,1000),0,0)==0 && Target(Range(0,1000),0,0)==null,
            "Near or reversed movement exceeded its precision step or overshot the scrollbar endpoint.");

        // The live failure started at 72 with an estimated midpoint about 0.99 units away.
        Require(Target(Range(72,16803,large:5),0.4107142857142857,0.43452380952380953)==71 &&
            Target(Range(50,100),48.5,50.5)==null &&
            Target(Range(50,100),48,52)==null &&
            Target(Range(50,100),49.1,50)==null,
            "A viable one-unit centering move was lost, or an equidistant/out-of-interval step was accepted.");
        var unknownStep = Target(Range(1000,20000,small:double.NaN),30,35);
        var unknownPage = Target(Range(1000,20000,large:double.NaN),30,35);
        Require((!unknownStep.HasValue || (unknownStep>1000 && unknownStep<=1006)) &&
            (!unknownPage.HasValue || (unknownPage>1000 && unknownPage<=1003)) &&
            Target(Range(1000,20000,true),30,35)==null &&
            Target(Range(double.NaN,20000),30,35)==null && Target(Range(0,0),30,35)==null &&
            Target(above,35,30)==null && Target(above,double.NaN,35)==null,
            "An unusable interval or scrollbar accepted a move, or unknown metrics enabled a distant jump.");
        var bounds = new Rect(0,0,800,514);
        var geometry = scrollbar.GetMethod("IsVerticalEdge",members);
        bool Vertical(Rect rectangle) => (bool)geometry.Invoke(null,new object[]{bounds,rectangle,1d});
        Require(Vertical(new Rect(782,0,18,514)) && Vertical(new Rect(-18,0,18,514)) &&
            !Vertical(new Rect(400,0,18,514)) && !Vertical(new Rect(0,490,800,24)),
            "A nearby pane or horizontal scrollbar matched the central vertical scrollbar.");
        typeof(PaneFilterCheck).GetMethod("CheckNativeScrollGuard",members)
            .MakeGenericMethod(assembly.GetType("OLS.AddIn.NavigationReason",true))
            .Invoke(null,new object[]{central.GetMethod("CheckScroll",members),
                Activator.CreateInstance(central.GetNestedType("ScrollBudget",BindingFlags.NonPublic),true)});
        CheckNativeScrollbarDiscovery(scrollbar,bounds);
        Console.WriteLine("PASS native scrollbar movement despite stale percentage, bounded distant jumps, one-unit centering and original selection guard");
    }

    private static void CheckNativeScrollbarDiscovery(Type scrollbar,Rect bounds)
    {
        var find = scrollbar.GetMethod("FindVerticalRangePattern",BindingFlags.NonPublic|BindingFlags.Static)
            .MakeGenericMethod(typeof(string),typeof(string));
        string Find(string[] children,string[] siblings,
            Func<string,(bool Scrollbar,bool Offscreen,Rect Bounds)> inspect,
            Func<string,string> readRange,Func<bool> current = null)
        {
            const string list = "grid", host = "host";
            Func<string,string> first = node =>
            {
                if (node == list) return children.Length > 0 ? children[0] : null;
                if (node == host && siblings != null && siblings.Length > 0) return siblings[0];
                return null;
            };
            Func<string,string> next = node =>
            {
                int i = Array.IndexOf(children,node);
                if (i >= 0 && i + 1 < children.Length) return children[i + 1];
                if (siblings != null)
                {
                    int s = Array.IndexOf(siblings,node);
                    if (s >= 0 && s + 1 < siblings.Length) return siblings[s + 1];
                }
                return null;
            };
            Func<string,string> parent = node => node == list && siblings != null ? host : null;
            Func<string,string,bool> same = (a,b) => string.Equals(a,b,StringComparison.Ordinal);
            return (string)find.Invoke(null,new object[] {
                list,bounds,1d,current ?? (Func<bool>)(()=>true),first,next,parent,inspect,readRange,same
            });
        }

        var rowsPlusVscroll = Enumerable.Range(0,34).Select(i => "row-" + i).Concat(new[] {"vscroll"}).ToArray();
        var manyWithHscroll = Enumerable.Range(0,30).Select(i => "row-" + i).Concat(new[] {"hscroll","vscroll"}).ToArray();
        Func<string,(bool,bool,Rect)> inspect = node => node == "vscroll" || node == "vscroll-2" || node == "vscroll-sibling"
            ? (true,false,new Rect(782,0,18,514))
            : node == "hscroll"
                ? (true,false,new Rect(0,490,800,24))
                : (false,false,new Rect(0,0,780,30));
        Func<string,string> range = node => node.StartsWith("vscroll",StringComparison.Ordinal) || node == "hscroll"
            ? node + "-range" : null;
        Require(Find(rowsPlusVscroll,null,inspect,range) == "vscroll-range",
            "Native vertical scrollbar after 34 list children was missed.");
        Require(Find(manyWithHscroll,null,inspect,range) == "vscroll-range",
            "Horizontal scrollbar prevented locating the vertical scrollbar.");
        Require(Find(new[] {"row-0","vscroll","vscroll-2"},null,inspect,range) == null,
            "Ambiguous multiple vertical scrollbars were not rejected.");
        Require(Find(Enumerable.Range(0,15).Select(i => "row-" + i).ToArray(),
            new[] {"other","grid","vscroll-sibling"},inspect,range) == "vscroll-sibling-range",
            "Sibling vertical scrollbar under the grid parent was not found.");
        bool active = true;
        int inspected = 0;
        Require(Find(rowsPlusVscroll,null,node => { if (++inspected >= 3) active = false; return inspect(node); },
            range,() => active) == null,
            "Cancelled native scrollbar scan still returned a result.");
    }

    private static void CheckNativeScrollGuard<TReason>(MethodInfo guard,object budget) where TReason : struct
    {
        bool active = true;
        int reads = 0;
        string Check(Func<Task<bool>> selected) =>
            ((Task<TReason>)guard.Invoke(null,new object[]{(Func<bool>)(()=>active),selected,budget}))
                .GetAwaiter().GetResult().ToString();
        Require(Check(()=>{reads++;return Task.FromResult(false);})=="selection_changed" && reads==1,
            "A scroll step accepted a different selected mail.");
        Require(Check(()=>{reads++;active=false;return Task.FromResult(true);})=="interrupted" && reads==2 &&
            Check(()=>{reads++;return Task.FromResult(true);})=="interrupted" && reads==2,
            "A cancelled scroll step reached the selection callback or approved a native move.");
    }

    private sealed class ViewportFixtureNode
    {
        internal readonly Rect Bounds;
        internal readonly bool IsRow;
        internal readonly bool Offscreen;
        internal readonly string GroupName;
        internal readonly DateTime? Date;
        internal readonly ViewportFixtureNode FirstChild;
        internal ViewportFixtureNode Next;

        internal ViewportFixtureNode(Rect bounds, bool isRow = false, bool offscreen = false,
            string groupName = null, DateTime? date = null, ViewportFixtureNode[] children = null)
        {
            Bounds = bounds;
            IsRow = isRow;
            Offscreen = offscreen;
            GroupName = groupName;
            Date = date;
            if (children == null || children.Length == 0) return;
            FirstChild = children[0];
            for (int i = 1; i < children.Length; i++) children[i - 1].Next = children[i];
        }
    }

    private static void CheckBoundedViewportEvidence(Type anchor, DateTime today)
    {
        const BindingFlags members = BindingFlags.NonPublic | BindingFlags.Static;
        var inspect = anchor.GetMethod("InspectViewport", members).MakeGenericMethod(typeof(ViewportFixtureNode));
        var parameters = inspect.GetParameters();
        var boundsType = parameters[7].ParameterType.GetGenericArguments().Last();
        var cellType = parameters[9].ParameterType.GetGenericArguments().Last();
        var intervalType = anchor.GetNestedType("DateInterval", BindingFlags.NonPublic);
        var viewport = new Rect(0, 0, 200, 100);
        var newest = today.AddHours(15);
        var oldest = today.AddHours(10);

        ViewportFixtureNode Row(double top, double height, DateTime? date, bool offscreen = false) =>
            new ViewportFixtureNode(new Rect(10, top, 180, height), isRow: true, offscreen: offscreen, date: date);
        ViewportFixtureNode Root(params ViewportFixtureNode[] children) =>
            new ViewportFixtureNode(viewport, children: children);
        Delegate NodeInfo(Type delegateType, Type resultType, Func<ViewportFixtureNode, object> read)
        {
            var node = Expression.Parameter(typeof(ViewportFixtureNode), "node");
            var args = delegateType.GetMethod("Invoke").GetParameters().Length == 1 ? new[] { node } :
                new[] { node, Expression.Parameter(typeof(DateTime?), "groupDay") };
            return Expression.Lambda(delegateType,
                Expression.Convert(Expression.Invoke(Expression.Constant(read), node), resultType), args).Compile();
        }
        object DateCell(ViewportFixtureNode node, Rect? compactSlot)
        {
            object interval = node.Date.HasValue
                ? Activator.CreateInstance(intervalType, Instance, null,
                    new object[] { node.Date.Value, node.Date.Value.AddMinutes(1).AddTicks(-1) }, null)
                : null;
            return Activator.CreateInstance(cellType, Instance, null,
                compactSlot.HasValue ? new object[] { interval, compactSlot.Value } : new[] { interval }, null);
        }

        (string Direction, string Source, int Rows, int Groups, string Stop, int Nodes, int Visible) Scan(
            ViewportFixtureNode tree, DateTime target, Func<bool> current = null, Action<ViewportFixtureNode> readDate = null,
            IReadOnlyList<(ViewportFixtureNode Row, ViewportFixtureNode Group)> seeds = null,
            Func<ViewportFixtureNode, Rect?> compactSlot = null, Func<ViewportFixtureNode, bool> acceptDate = null)
        {
            object result = inspect.Invoke(null, new object[]
            {
                tree, viewport, target, today, true,
                (Func<ViewportFixtureNode, ViewportFixtureNode>)(node => node.FirstChild),
                (Func<ViewportFixtureNode, ViewportFixtureNode>)(node => node.Next),
                NodeInfo(parameters[7].ParameterType, boundsType, node =>
                    Activator.CreateInstance(boundsType, Instance, null,
                        new object[] { node.Bounds, node.GroupName != null, node.IsRow, node.Offscreen }, null)),
                (Func<ViewportFixtureNode, string>)(node => node.GroupName),
                NodeInfo(parameters[9].ParameterType, cellType, node =>
                {
                    readDate?.Invoke(node);
                    return acceptDate?.Invoke(node) == false
                        ? Activator.CreateInstance(cellType)
                        : DateCell(node, compactSlot?.Invoke(node));
                }),
                seeds ?? Array.Empty<(ViewportFixtureNode Row, ViewportFixtureNode Group)>(),
                current ?? (() => true)
            });
            object Field(string name) => result.GetType().GetField(name, Instance).GetValue(result);
            return (Field("Direction").ToString(), Field("Source").ToString(), (int)Field("Rows"),
                (int)Field("Groups"), Field("ScanStop").ToString(), (int)Field("VisitedNodes"), (int)Field("VisibleRows"));
        }

        var first = Row(0, 20, newest);
        var last = Row(80, 20, oldest);
        var above = Row(-40, 30, today.AddDays(2));
        var clipped = Row(99.5, 20, today.AddDays(2));
        var hidden = Row(40, 20, today.AddDays(2), offscreen: true);
        var offscreenHeader = new ViewportFixtureNode(new Rect(0, -65, 200, 17), offscreen: true,
            groupName: "日期: 今天", children: new[] { above, first, hidden, last, clipped });
        var read = new List<ViewportFixtureNode>();
        var grouped = Scan(Root(offscreenHeader), oldest.AddHours(-1), readDate: read.Add);
        Require(grouped.Direction == "Down" && grouped.Groups == 1 && grouped.Visible == 2 &&
            read.SequenceEqual(new[] { first, last }),
            "Offscreen group headers discarded visible child rows or collected offscreen and clipped date cells.");

        var skipped = Enumerable.Range(0, 120).Select(_ => new ViewportFixtureNode(Rect.Empty)).ToArray();
        var seedFirst = Row(0, 20, newest);
        var seedLast = Row(80, 20, oldest);
        var capped = Scan(Root(skipped.Concat(new[] { seedFirst, seedLast }).ToArray()), oldest.AddHours(-1),
            seeds: new[] { (seedFirst, (ViewportFixtureNode)null), (seedLast, (ViewportFixtureNode)null) });
        Require(capped.Stop == "SampleLimit" && capped.Nodes <= 96 && capped.Rows == 2 && capped.Visible == 2 &&
            capped.Direction == "Down", "A traversal cap discarded bounded, unambiguous visible samples.");

        var tall = Enumerable.Range(0, 33).Select(i => Row(i * 3, 3, newest.AddMinutes(-i))).ToArray();
        var rowCapped = Scan(Root(tall), oldest);
        Require(rowCapped.Stop == "SampleLimit" && rowCapped.Rows == 32 && rowCapped.Visible == 32 &&
            rowCapped.Direction == "Unknown", "A row cap discarded its samples or inferred an unobserved lower edge.");

        ViewportFixtureNode Partial() => Root(Row(0, 20, newest), Row(40, 20, oldest), Row(80, 20, null));
        Require(Scan(Partial(), newest.AddHours(1)).Direction == "Up" &&
            Scan(Partial(), oldest.AddHours(-1)).Direction == "Unknown",
            "Partial viewport evidence ignored a verified edge or moved toward an unknown edge.");
        var slot = new Rect(0.72, 0, 0.26, 0.35);
        var compact = Scan(Root(Row(0, 35, newest), Row(65, 35, oldest)), oldest.AddHours(-1), compactSlot: _ => slot);
        var missingSlot = Scan(Root(Row(0, 35, newest)), oldest.AddHours(-1), compactSlot: _ => slot);
        var shiftedSlot = Scan(Root(Row(0, 35, newest), Row(65, 35, oldest)), oldest.AddHours(-1),
            compactSlot: node => node.Bounds.Top == 0 ? slot : new Rect(0.86, 0.22, 0.13, 0.22));
        Require(compact.Direction == "Down" && missingSlot.Direction == "Unknown" && shiftedSlot.Direction == "Unknown" &&
            Scan(Root(Row(0, 20, newest), Row(80, 20, newest)), oldest).Direction == "Down" &&
            Scan(Root(Row(0, 20, newest), Row(80, 20, newest)), newest.AddHours(1)).Direction == "Up" &&
            Scan(Root(Row(0, 20, newest), Row(80, 20, newest)), newest).Direction == "InBand",
            "Compact date evidence violated slot matching or same-day directional edges.");

        bool active = true;
        int dateReads = 0;
        var cancelled = Scan(Partial(), oldest.AddHours(-1), () => active, _ => active = ++dateReads < 2);
        Require(cancelled.Stop == "Cancelled" && cancelled.Direction == "Unknown" && dateReads == 2,
            "A cancelled viewport scan consumed stale evidence or kept reading rows.");
        var failed = Scan(Partial(), oldest.AddHours(-1), readDate: _ => throw new InvalidOperationException());
        Require(failed.Stop == "ProviderUnavailable" && failed.Direction == "Unknown",
            "A transient provider failure was mistaken for a usable snapshot.");
        const int accessDenied = unchecked((int)0x80070005);
        bool deniedPropagated = false;
        try { Scan(Partial(), oldest.AddHours(-1), readDate: _ => throw new COMException("synthetic denial", accessDenied)); }
        catch (TargetInvocationException error) when (error.InnerException is COMException denied && denied.HResult == accessDenied)
        { deniedPropagated = true; }
        Require(deniedPropagated, "A denied provider read was treated as an ordinary unavailable viewport.");

        var parseCompact = anchor.GetMethod("TryParseCompactDate", members);
        bool ParseCompact(string input) => (bool)parseCompact.Invoke(null,
            new[] { input, Activator.CreateInstance(intervalType) });
        var compactCell = anchor.GetMethod("IsCompactDateSlot", members);
        bool IsCompactCell(Rect cell) => (bool)compactCell.Invoke(null, new object[] { cell, new Rect(0, 0, 400, 48) });
        Require(ParseCompact("2026/11/30 下午 03:45") && ParseCompact("11/30/2026 3:45 PM") &&
            !ParseCompact("2026/11/30") && !ParseCompact("11/30/26 3:45 PM") &&
            !ParseCompact("RE: 11/30/2026 3:45 PM") &&
            IsCompactCell(new Rect(294, 0, 104, 15)) && !IsCompactCell(new Rect(12, 17, 175, 17)),
            "An unsupported date or a date-shaped subject cell was accepted as compact date evidence.");
        var field = anchor.GetMethod("IsDateCellForSort", members);
        bool MatchesSort(string id, string header, bool sent) =>
            (bool)field.Invoke(null, new object[] { id, header, sent });
        Require(MatchesSort("ReceivedTime", null, false) && MatchesSort(null, "寄出時間", true) &&
            !MatchesSort("SentOn", null, false) && !MatchesSort(null, "收到時間", true) &&
            !MatchesSort("SentOn", "Received Time", false) && !MatchesSort("SentOn", "Received Time", true),
            "A cell from the wrong date field or conflicting metadata could influence scroll direction.");
        var verifyTableDate = anchor.GetMethod("IsVerifiedTableDateCell", members);
        bool Verified(string id, string header, string expectedHeader, bool sent, bool sameGridRow) =>
            (bool)verifyTableDate.Invoke(null, new object[] { id, header, expectedHeader, sent, sameGridRow });
        Require(Verified(null, "收到時間", "收到時間", false, true) &&
            Verified(null, "寄出時間", "寄出時間", true, true) &&
            Verified(null, "Date", "Date", false, true) &&
            !Verified(null, "收到時間", "收到時間", false, false) &&
            !Verified(null, "收到時間", "收到時間", true, true) &&
            !Verified(null, "寄出時間", "寄出時間", false, true) &&
            !Verified("SentOn", "Date", "Date", false, true) &&
            !Verified("Subject", "Date", "Date", false, true) &&
            !Verified(null, "Received Time", "Received", false, true) &&
            !Verified(null, "收到時間", null, false, true) &&
            !Verified("ReceivedTime", null, "收到時間", false, true) &&
            !Verified(null, "Subject", "Subject", false, true),
            "A logical date cell lacked an exact trusted header, compatible sort field or same-row ownership.");

        // The provider supplies a trusted logical date cell on each visible row.
        // These cells contribute dates without relying on cell bounds or column ordinals.
        var logicalRows = Root(first, last);
        bool UseVerifiedTableDate(ViewportFixtureNode _) => Verified(null, "收到時間", "收到時間", false, true);
        var newerTarget = Scan(logicalRows, newest.AddHours(1), acceptDate: UseVerifiedTableDate);
        var olderTarget = Scan(logicalRows, oldest.AddHours(-1), acceptDate: UseVerifiedTableDate);
        var untrustedBottom = Scan(logicalRows, oldest.AddHours(-1),
            acceptDate: node => Verified(null, "收到時間", "收到時間", false, node == first));
        Require(newerTarget.Direction == "Up" && olderTarget.Direction == "Down" &&
            newerTarget.Source == "Rows" && olderTarget.Source == "Rows" &&
            untrustedBottom.Direction == "Unknown",
            "Verified logical dates failed to guide both viewport edges or reused an unrelated lower row.");
        Console.WriteLine("PASS viewport sample caps, clipped groups, compact date slots, directional edges and denial");
    }

    private static void CheckViewportClosedLoop(Assembly assembly)
    {
        var central = assembly.GetType("OLS.AddIn.CentralMailList", true);
        const BindingFlags staticMembers = BindingFlags.NonPublic | BindingFlags.Static;
        var anchor = assembly.GetType("OLS.AddIn.ViewportDateAnchor", true);
        var dirType = assembly.GetType("OLS.AddIn.ViewportDirection", true);
        var scrollbar = assembly.GetType("OLS.AddIn.DateScrollbar", true);
        var position = scrollbar.GetNestedType("Position", BindingFlags.NonPublic);
        var pageStep = position.GetMethod("PageStep", Instance, null, new[] { typeof(int) }, null);
        var pageStepPages = position.GetMethod("PageStep", Instance, null, new[] { typeof(int), typeof(int) }, null);
        object Range(double value, double maximum = 16804, bool readOnly = false,
            double small = 1, double large = 6, double minimum = 0) =>
            Activator.CreateInstance(position, Instance, null, new object[] { value, minimum, maximum, small, large, readOnly }, null);

        Require((double?)pageStep.Invoke(Range(71), new object[] { 1 }) == 77d &&
            (double?)pageStepPages.Invoke(Range(71), new object[] { 1, 2 }) == 83d &&
            (double?)pageStepPages.Invoke(Range(10), new object[] { -1, 2 }) == 0d &&
            (double?)pageStep.Invoke(Range(71), new object[] { -1 }) == 65d &&
            (double?)pageStep.Invoke(Range(2), new object[] { -1 }) == 0d &&
            (double?)pageStep.Invoke(Range(0), new object[] { -1 }) == null &&
            (double?)pageStep.Invoke(Range(16804), new object[] { 1 }) == null &&
            (double?)pageStep.Invoke(Range(71, readOnly: true), new object[] { 1 }) == null &&
            (double?)pageStep.Invoke(Range(71), new object[] { 0 }) == null,
            "DateScrollbar.Position.PageStep violated step sizing, endpoint clamping or guard checks.");

        var today = new DateTime(2026, 12, 2);
        CheckBoundedViewportEvidence(anchor, today);
        var parseGroup = anchor.GetMethod("TryParseDateGroupRank", staticMembers);
        (bool Ok, int Min, int Max, DateTime? SingleDay) ParseGroup(string name, DateTime? refDay = null)
        {
            object[] p = { name, refDay ?? today, 0, 0, null, (DayOfWeek?)DayOfWeek.Sunday };
            bool ok = (bool)parseGroup.Invoke(null, p);
            return (ok, (int)p[2], (int)p[3], (DateTime?)p[4]);
        }

        var gTodayZh = ParseGroup("日期: 今天 (5 個項目)");
        var gTodayEn = ParseGroup("Date: Today (3 items)");
        var gYestZh = ParseGroup("昨天");
        var gMonZh = ParseGroup("星期一");
        var gMonEn = ParseGroup("Monday (4 items)");
        var gEarlierWeek = ParseGroup("本週稍早");
        var gLastWeek = ParseGroup("上週 (10 個項目)");
        var gTwoWeeks = ParseGroup("Two Weeks Ago");
        var gThreeWeeks = ParseGroup("三週前");
        var gLastMonth = ParseGroup("上個月");
        var gOlder = ParseGroup("更早");
        Require(gTodayZh.Ok && gTodayZh.Min == 14 && gTodayZh.SingleDay == today &&
            gTodayEn.Ok && gTodayEn.Min == 14 && gTodayEn.SingleDay == today &&
            gYestZh.Ok && gYestZh.Min == 13 && gYestZh.SingleDay == new DateTime(2026, 12, 1) &&
            gMonZh.Ok && gMonZh.Min == 7 && gMonZh.SingleDay == new DateTime(2026, 11, 30) &&
            gMonEn.Ok && gMonEn.Min == 7 && gMonEn.SingleDay == new DateTime(2026, 11, 30) &&
            gEarlierWeek.Ok && gEarlierWeek.Min == 6 && gEarlierWeek.Max == 7 && !gEarlierWeek.SingleDay.HasValue &&
            gLastWeek.Ok && gLastWeek.Min == 5 && gTwoWeeks.Ok && gTwoWeeks.Min == 4 &&
            gThreeWeeks.Ok && gThreeWeeks.Min == 3 && gLastMonth.Ok && gLastMonth.Min == 1 &&
            gOlder.Ok && gOlder.Min == 0 && !gOlder.SingleDay.HasValue && !ParseGroup("Subject: Today").Ok,
            "TryParseDateGroupRank failed on zh-TW or en-US Outlook date headers.");

        var bucketRank = anchor.GetMethod("DateBucketRank", staticMembers);
        int RankOf(DateTime d, DateTime? refDay = null) =>
            (int)bucketRank.Invoke(null, new object[] { d, refDay ?? today, (DayOfWeek?)DayOfWeek.Sunday });
        Require(RankOf(new DateTime(2026, 12, 2)) == 14 &&
            RankOf(new DateTime(2026, 12, 1)) == 13 &&
            RankOf(new DateTime(2026, 11, 30)) == 7 &&
            RankOf(new DateTime(2026, 11, 29)) == 6 &&
            RankOf(new DateTime(2026, 11, 25)) == 5 &&
            RankOf(new DateTime(2026, 11, 18)) == 4 &&
            RankOf(new DateTime(2026, 11, 10)) == 3 &&
            RankOf(new DateTime(2026, 11, 5)) == 1 &&
            RankOf(new DateTime(2026, 10, 15)) == 0 &&
            RankOf(new DateTime(2026, 12, 3), new DateTime(2026, 12, 28)) == 2,
            "DateBucketRank misordered calendar date buckets across week/month boundaries.");

        var parseRow = anchor.GetMethod("TryParseRowDate", staticMembers);
        object intervalBox = Activator.CreateInstance(anchor.GetNestedType("DateInterval", BindingFlags.NonPublic));
        var minField = intervalBox.GetType().GetField("MinLocal", Instance);
        var maxField = intervalBox.GetType().GetField("MaxLocal", Instance);
        (bool Ok, DateTime Min, DateTime Max) ParseRow(string text, DateTime refDay, DateTime? singleDay = null)
        {
            object[] p = { text, refDay, singleDay, intervalBox };
            bool ok = (bool)parseRow.Invoke(null, p);
            return ok ? (true, (DateTime)minField.GetValue(p[3]), (DateTime)maxField.GetValue(p[3])) : (false, default, default);
        }

        var rowZh = ParseRow("2026/11/30 下午 03:45", today);
        var rowEn = ParseRow("11/30/2026 3:45 PM", today);
        var rowRollover = ParseRow("週四 12/25", new DateTime(2026, 1, 5));
        var rowWrongWeekday = ParseRow("週一 12/25", new DateTime(2026, 1, 5));
        var rowSingleDay = ParseRow("下午 02:15", today, new DateTime(2026, 12, 1));
        var rowNoDay = ParseRow("下午 02:15", today, null);
        var rowNoise1 = ParseRow("Chamber 12 Rev 2.1", today);
        var rowNoise2 = ParseRow("RE: 11/30 meeting agenda", today);
        Require(rowZh.Ok && rowZh.Min == new DateTime(2026, 11, 30, 15, 45, 0) &&
            rowEn.Ok && rowEn.Min == new DateTime(2026, 11, 30, 15, 45, 0) &&
            rowRollover.Ok && rowRollover.Min.Date == new DateTime(2025, 12, 25) &&
            rowSingleDay.Ok && rowSingleDay.Min == new DateTime(2026, 12, 1, 14, 15, 0) &&
            !rowWrongWeekday.Ok && !rowNoDay.Ok && !rowNoise1.Ok && !rowNoise2.Ok,
            "TryParseRowDate failed format parsing, year rollover, single-day gating, or subject noise rejection.");

        var nodeType = typeof(Tuple<double, bool, string, string[]>);
        var evalMethod = anchor.GetMethod("EvaluateViewportWithEvidence", staticMembers).MakeGenericMethod(nodeType);
        (string Direction, string Source, int Rows, int Groups, int? DeltaDays) EvalEvidence(
            IReadOnlyList<Tuple<double, bool, string, string[]>> nodes, DateTime targetLocal, bool desc)
        {
            object value = evalMethod.Invoke(null, new object[]
            {
                nodes,
                (Func<Tuple<double, bool, string, string[]>, double>)(n => n.Item1),
                (Func<Tuple<double, bool, string, string[]>, bool>)(n => n.Item2),
                (Func<Tuple<double, bool, string, string[]>, string>)(n => n.Item3),
                (Func<Tuple<double, bool, string, string[]>, IEnumerable<string>>)(n => n.Item4),
                targetLocal, today, desc, (DayOfWeek?)DayOfWeek.Sunday
            });
            object Field(string name) => value.GetType().GetField(name, Instance).GetValue(value);
            return (Field("Direction").ToString(), Field("Source").ToString(), (int)Field("Rows"),
                (int)Field("Groups"), (int?)Field("DeltaDays"));
        }

        string Eval(IReadOnlyList<Tuple<double, bool, string, string[]>> nodes, DateTime targetLocal, bool desc) =>
            EvalEvidence(nodes, targetLocal, desc).Direction;

        var descRows = new[]
        {
            Tuple.Create(10d, false, "", new[] { "Mail A", "2026/11/28 上午 10:00" }),
            Tuple.Create(40d, false, "", new[] { "Mail B", "2026/11/27 上午 09:00" })
        };
        Require(EvalEvidence(descRows, new DateTime(2026, 11, 26, 15, 0, 0), true) == ("Down", "Rows", 2, 0, -1) &&
            EvalEvidence(descRows, new DateTime(2026, 11, 29, 12, 0, 0), true) == ("Up", "Rows", 2, 0, 1) &&
            EvalEvidence(descRows, new DateTime(2026, 11, 28, 8, 0, 0), true) == ("InBand", "Rows", 2, 0, 0),
            "Descending row dates produced inconsistent direction, provenance or date delta.");

        var ascRows = new[]
        {
            Tuple.Create(10d, false, "", new[] { "2026/11/27 09:00" }),
            Tuple.Create(40d, false, "", new[] { "2026/11/28 10:00" })
        };
        Require(Eval(ascRows, new DateTime(2026, 11, 26, 15, 0, 0), false) == "Up" &&
            Eval(ascRows, new DateTime(2026, 11, 29, 12, 0, 0), false) == "Down",
            "EvaluateViewport returned wrong direction for ascending row dates.");

        var nonMonotonicWithGroup = new[]
        {
            Tuple.Create(5d, true, "上週 (5 個項目)", Array.Empty<string>()),
            Tuple.Create(20d, false, "", new[] { "2026/11/28 10:00" }),
            Tuple.Create(40d, false, "", new[] { "2026/11/10 08:00" }),
            Tuple.Create(60d, false, "", new[] { "2026/11/26 12:00" })
        };
        Require(Eval(nonMonotonicWithGroup, new DateTime(2026, 10, 15, 10, 0, 0), true) == "Unknown",
            "A group label overrode contradictory dates from verified rows.");

        var groupOnly = new[]
        {
            Tuple.Create(5d, true, "兩週前", Array.Empty<string>()),
            Tuple.Create(20d, false, "Chamber 12 Rev 2.1", new[] { "Chamber 12 Rev 2.1" })
        };
        Require(EvalEvidence(groupOnly, new DateTime(2026, 12, 1, 9, 0, 0), true) == ("Up", "Groups", 0, 1, 10) &&
            EvalEvidence(groupOnly, new DateTime(2026, 10, 15, 9, 0, 0), true) == ("Down", "Groups", 0, 1, -31),
            "Group-only viewport direction or day delta failed with noisy subject rows.");

        var unverifiedRows = new[]
        {
            Tuple.Create(10d, false, "2026/11/28", Array.Empty<string>()),
            Tuple.Create(40d, false, "2026/11/27", Array.Empty<string>())
        };
        var partialRows = new[] { descRows[0], unverifiedRows[1] };
        var unknownGroup = new[] { groupOnly[0], Tuple.Create(20d, true, "Subject: Today", Array.Empty<string>()) };
        Require(EvalEvidence(unverifiedRows, today, true) == ("Unknown", "None", 0, 0, (int?)null) &&
            EvalEvidence(partialRows, today, true) == ("Unknown", "None", 1, 0, (int?)null) &&
            Eval(unknownGroup, today, true) == "Unknown",
            "Date-like row subjects or incomplete group/row evidence supplied a direction.");

        var olderAmbiguous = new[]
        {
            Tuple.Create(5d, true, "更早 (120 個項目)", Array.Empty<string>()),
            Tuple.Create(20d, false, "Chamber 12 Rev 2.1", new[] { "Chamber 12 Rev 2.1" })
        };
        Require(Eval(olderAmbiguous, new DateTime(2026, 10, 15, 9, 0, 0), true) == "Unknown",
            "Shared Older bucket without parseable row dates should return Unknown instead of sweeping.");

        var groupSortMethod = anchor.GetMethod("GroupNameForSort", staticMembers);
        Require((string)groupSortMethod.Invoke(null, new object[] { "群組依據: 展開: 日期: 昨天", false }) != null &&
            (string)groupSortMethod.Invoke(null, new object[] { "Group By: Expanded: Date: Last Week", false }) != null &&
            (string)groupSortMethod.Invoke(null, new object[] { "Subject: Today", false }) == null,
            "GroupNameForSort mishandled multi-colon wrapper prefixes or non-date group headings.");

        var multiColonGroups = new[]
        {
            Tuple.Create(5d, true, "群組依據: 展開: 日期: 昨天", Array.Empty<string>()),
            Tuple.Create(25d, true, "Group By: Expanded: Date: Last Week", Array.Empty<string>())
        };
        Require(EvalEvidence(multiColonGroups, new DateTime(2026, 12, 2, 10, 0, 0), true).Direction == "Up" &&
            EvalEvidence(multiColonGroups, new DateTime(2026, 11, 10, 10, 0, 0), true).Direction == "Down",
            "Multi-colon group headers failed to guide viewport direction.");

        var sameDayUnknownGroup = new[]
        {
            Tuple.Create(5d, true, "未知群組", Array.Empty<string>()),
            Tuple.Create(20d, false, "", new[] { "2026/11/28 上午 10:00" }),
            Tuple.Create(40d, false, "", new[] { "2026/11/28 上午 10:00" }),
            Tuple.Create(60d, false, "", new[] { "2026/11/28 上午 10:00" }),
            Tuple.Create(80d, false, "", new[] { "2026/11/28 上午 10:00" }),
            Tuple.Create(100d, false, "", new[] { "2026/11/28 上午 10:00" })
        };
        Require(EvalEvidence(sameDayUnknownGroup, new DateTime(2026, 11, 20, 9, 0, 0), true) == ("Down", "Rows", 5, 0, -8) &&
            EvalEvidence(sameDayUnknownGroup, new DateTime(2026, 12, 1, 9, 0, 0), true) == ("Up", "Rows", 5, 0, 3),
            "Same-day visible rows under an unknown group header failed to keep verified row direction.");

        var budgetType = central.GetNestedType("ScrollBudget", BindingFlags.NonPublic);
        var coreMethod = central.GetMethod("RevealByScrollbarCore", staticMembers).MakeGenericMethod(typeof(string));
        var okReason = Enum.Parse(assembly.GetType("OLS.AddIn.NavigationReason", true), "ok");
        var closedLoopProp = budgetType.GetProperty("ClosedLoopSteps", Instance);
        var nativeStepsProp = budgetType.GetProperty("NativeSteps", Instance);
        var nativeStopProp = budgetType.GetProperty("NativeStop", Instance);

        object MakePos(double value) => Range(value);
        Func<object> makeBudget = () => Activator.CreateInstance(budgetType, true);

        // Scenario A: reproduces Value=72 -> 71 interval dead-end with +10 group-header offset -> converges 71 -> 77 -> 83.
        double livePos = 72;
        var moves = new List<double>();
        var posType = position;
        var valField = posType.GetField("Value", Instance);
        Delegate ReadDelegate()
        {
            var funcType = typeof(Func<>).MakeGenericType(posType);
            var param = Expression.Call(
                Expression.Constant((Func<double, object>)(v => MakePos(v))),
                typeof(Func<double, object>).GetMethod("Invoke"),
                Expression.Call(Expression.Constant((Func<double>)(() => livePos)), typeof(Func<double>).GetMethod("Invoke")));
            return Expression.Lambda(funcType, Expression.Unbox(param, posType)).Compile();
        }
        Delegate MoveDelegate()
        {
            var funcType = typeof(Func<,,>).MakeGenericType(posType, typeof(double), typeof(bool));
            var pPos = Expression.Parameter(posType, "pos");
            var pTarget = Expression.Parameter(typeof(double), "target");
            var callback = (Func<double, bool>)(targetVal =>
            {
                moves.Add(targetVal);
                livePos = targetVal;
                return true;
            });
            var call = Expression.Call(Expression.Constant(callback), callback.GetType().GetMethod("Invoke"), pTarget);
            return Expression.Lambda(funcType, call, pPos, pTarget).Compile();
        }
        Delegate DirDelegate(Func<string> choose)
        {
            var funcType = typeof(Func<>).MakeGenericType(dirType);
            var parse = Expression.Call(
                typeof(Enum).GetMethod("Parse", new[] { typeof(Type), typeof(string) }),
                Expression.Constant(dirType),
                Expression.Call(Expression.Constant(choose), typeof(Func<string>).GetMethod("Invoke")));
            return Expression.Lambda(funcType, Expression.Unbox(parse, dirType)).Compile();
        }
        var okTaskType = typeof(Task<>).MakeGenericType(okReason.GetType());
        var revealRow = Expression.Lambda(
            typeof(Func<,>).MakeGenericType(typeof(string), okTaskType),
            Expression.Call(typeof(Task).GetMethod("FromResult").MakeGenericMethod(okReason.GetType()), Expression.Constant(okReason)),
            Expression.Parameter(typeof(string), "row")).Compile();

        var budgetA = makeBudget();
        var taskA = (Task)coreMethod.Invoke(null, new object[]
        {
            0.40478599916661706d, 0.43454967557592716d,
            ReadDelegate(), MoveDelegate(),
            (Func<string>)(() => livePos >= 82 ? "row-target" : null),
            revealRow,
            DirDelegate(() => livePos < 82 ? "Down" : "InBand"),
            (Func<bool>)(() => true),
            (Func<Task<bool>>)(() => Task.FromResult(true)),
            CancellationToken.None,
            budgetA
        });
        taskA.GetAwaiter().GetResult();
        string reasonA = taskA.GetType().GetProperty("Result").GetValue(taskA).ToString();
        Require(reasonA == "ok" &&
            moves.Count == 3 && moves[0] == 71d && moves[1] == 77d && moves[2] == 83d &&
            (int)nativeStepsProp.GetValue(budgetA) == 3 &&
            (int)closedLoopProp.GetValue(budgetA) == 2 &&
            nativeStopProp.GetValue(budgetA).ToString() == "none",
            "Closed-loop stepping failed to recover from the damped dead-end at Value=71.");

        // Scenario B: InBand stops cleanly with crossed_target_band.
        livePos = 71;
        var movesB = 0;
        var budgetB = makeBudget();
        Delegate MoveCount()
        {
            var funcType = typeof(Func<,,>).MakeGenericType(posType, typeof(double), typeof(bool));
            var pPos = Expression.Parameter(posType, "pos");
            var pTarget = Expression.Parameter(typeof(double), "target");
            var callback = (Func<double, bool>)(_ => { movesB++; return true; });
            return Expression.Lambda(funcType,
                Expression.Call(Expression.Constant(callback), callback.GetType().GetMethod("Invoke"), pTarget),
                pPos, pTarget).Compile();
        }
        var taskB = (Task)coreMethod.Invoke(null, new object[]
        {
            0.40478599916661706d, 0.43454967557592716d,
            ReadDelegate(), MoveCount(),
            (Func<string>)(() => null), revealRow,
            DirDelegate(() => "InBand"),
            (Func<bool>)(() => true), (Func<Task<bool>>)(() => Task.FromResult(true)),
            CancellationToken.None, budgetB
        });
        taskB.GetAwaiter().GetResult();
        string reasonB = taskB.GetType().GetProperty("Result").GetValue(taskB).ToString();
        Require(reasonB == "dir_zero" && movesB == 0 &&
            nativeStopProp.GetValue(budgetB).ToString() == "crossed_target_band",
            "InBand closed-loop hint did not stop cleanly with crossed_target_band.");

        // Scenario C: Unknown stops cleanly with viewport_direction_unknown (no blind sweep).
        livePos = 71;
        movesB = 0;
        var budgetC = makeBudget();
        var taskC = (Task)coreMethod.Invoke(null, new object[]
        {
            0.40478599916661706d, 0.43454967557592716d,
            ReadDelegate(), MoveCount(),
            (Func<string>)(() => null), revealRow,
            DirDelegate(() => "Unknown"),
            (Func<bool>)(() => true), (Func<Task<bool>>)(() => Task.FromResult(true)),
            CancellationToken.None, budgetC
        });
        taskC.GetAwaiter().GetResult();
        string reasonC = taskC.GetType().GetProperty("Result").GetValue(taskC).ToString();
        Require(reasonC == "dir_zero" && movesB == 0 &&
            nativeStopProp.GetValue(budgetC).ToString() == "viewport_direction_unknown",
            "Unknown closed-loop hint allowed a blind sweep instead of viewport_direction_unknown.");

        Console.WriteLine("PASS viewport date/group sensing and closed-loop native scrollbar stepping");
    }

    private static void CheckRealContentScrollLoop(Assembly assembly)
    {
        var central = assembly.GetType("OLS.AddIn.CentralMailList", true);
        const BindingFlags staticMembers = BindingFlags.NonPublic | BindingFlags.Static;
        var wheelCore = central.GetMethod("RevealByWheelCore", staticMembers).MakeGenericMethod(typeof(string));
        var dirType = assembly.GetType("OLS.AddIn.ViewportDirection", true);
        var anchorEvidenceType = assembly.GetType("OLS.AddIn.ViewportAnchorEvidence", true);
        var anchorSourceType = assembly.GetType("OLS.AddIn.ViewportAnchorSource", true);
        var scanStopType = assembly.GetType("OLS.AddIn.ViewportAnchorScanStop", true);
        var budgetType = central.GetNestedType("ScrollBudget", BindingFlags.NonPublic);
        var okReason = Enum.Parse(assembly.GetType("OLS.AddIn.NavigationReason", true), "ok");
        var closedLoopProp = budgetType.GetProperty("ClosedLoopSteps", Instance);
        var nativeStepsProp = budgetType.GetProperty("NativeSteps", Instance);
        var nativeStopProp = budgetType.GetProperty("NativeStop", Instance);
        var anchorProp = budgetType.GetProperty("Anchor", Instance);

        Delegate DirDelegate(Func<string> choose)
        {
            var funcType = typeof(Func<>).MakeGenericType(dirType);
            var parse = Expression.Call(
                typeof(Enum).GetMethod("Parse", new[] { typeof(Type), typeof(string) }),
                Expression.Constant(dirType),
                Expression.Call(Expression.Constant(choose), typeof(Func<string>).GetMethod("Invoke")));
            return Expression.Lambda(funcType, Expression.Unbox(parse, dirType)).Compile();
        }

        var okTaskType = typeof(Task<>).MakeGenericType(okReason.GetType());
        var revealRow = Expression.Lambda(
            typeof(Func<,>).MakeGenericType(typeof(string), okTaskType),
            Expression.Call(typeof(Task).GetMethod("FromResult").MakeGenericMethod(okReason.GetType()), Expression.Constant(okReason)),
            Expression.Parameter(typeof(string), "row")).Compile();

        object MakeAnchor(string dir, int? deltaDays) =>
            Activator.CreateInstance(anchorEvidenceType, Instance, null, new object[]
            {
                Enum.Parse(dirType, dir),
                Enum.Parse(anchorSourceType, "Rows"),
                6, 0, deltaDays,
                Enum.Parse(scanStopType, "Complete"),
                8, 6
            }, null);

        // 1) SetScrollPercent changes percent but leaves topRow stuck (fake scrollbar move) -> disables after 1 attempt and converges via wheel.
        double percent1 = 78.0;
        int topIndex1 = 220;
        int jumpCalls1 = 0;
        int wheelCalls1 = 0;
        var budget1 = Activator.CreateInstance(budgetType, true);
        var task1 = (Task)wheelCore.Invoke(null, new object[]
        {
            0.40d, 0.45d, 78.0d, 2, 0.05d, true,
            (Func<double>)(() => percent1),
            (Func<string>)(() => "row-" + topIndex1),
            (Func<string, string, bool>)((a, b) => string.Equals(a, b, StringComparison.Ordinal)),
            (Func<double, bool>)(target => { jumpCalls1++; percent1 = target; return true; }),
            (Func<int, bool>)(delta => { wheelCalls1++; topIndex1 = Math.Max(0, topIndex1 - delta); return true; }),
            (Func<bool>)(() => false),
            (Action)null,
            (Func<string>)(() => topIndex1 <= 72 ? "row-target" : null),
            revealRow,
            DirDelegate(() => topIndex1 > 72 ? "Up" : "InBand"),
            (Func<bool>)(() => true),
            (Func<Task<bool>>)(() => Task.FromResult(true)),
            CancellationToken.None,
            budget1
        });
        task1.GetAwaiter().GetResult();
        string reason1 = task1.GetType().GetProperty("Result").GetValue(task1).ToString();
        Require(reason1 == "ok" && jumpCalls1 == 1 && wheelCalls1 >= 1 && topIndex1 <= 72 &&
            nativeStopProp.GetValue(budget1).ToString() == "none",
            "Fake SetScrollPercent movement was retried repeatedly or blocked wheel fallback.");

        // 2) Real SetScrollPercent reaches band, then Stage II closed-loop wheel uses double-page (4 notches) when |DeltaDays| >= 3.
        double percent2 = 0.1;
        int rowIndex2 = 1;
        int jumpCalls2 = 0;
        var wheelHistory2 = new List<int>();
        var budget2 = Activator.CreateInstance(budgetType, true);
        var task2 = (Task)wheelCore.Invoke(null, new object[]
        {
            4.0d, 4.5d, 0.1d, 2, 0.05d, true,
            (Func<double>)(() => percent2),
            (Func<string>)(() => "row-" + rowIndex2),
            (Func<string, string, bool>)((a, b) => string.Equals(a, b, StringComparison.Ordinal)),
            (Func<double, bool>)(target => { jumpCalls2++; percent2 = target; rowIndex2 = (int)Math.Round(target * 100); return true; }),
            (Func<int, bool>)(delta => { wheelHistory2.Add(delta); rowIndex2 -= delta * 4; percent2 += -delta * 0.05; return true; }),
            (Func<bool>)(() => false),
            (Action)null,
            (Func<string>)(() => rowIndex2 >= 450 ? "row-target" : null),
            revealRow,
            DirDelegate(() =>
            {
                anchorProp.SetValue(budget2, MakeAnchor("Down", -10));
                return "Down";
            }),
            (Func<bool>)(() => true),
            (Func<Task<bool>>)(() => Task.FromResult(true)),
            CancellationToken.None,
            budget2
        });
        task2.GetAwaiter().GetResult();
        string reason2 = task2.GetType().GetProperty("Result").GetValue(task2).ToString();
        Require(reason2 == "ok" && jumpCalls2 >= 1 &&
            (int)closedLoopProp.GetValue(budget2) >= 2 &&
            wheelHistory2.Count >= 3 &&
            wheelHistory2.Contains(-2) && wheelHistory2[wheelHistory2.Count - 1] == -4,
            "Real SetScrollPercent + Stage II closed-loop double-page wheel acceleration did not converge as expected.");

        // 3) Safety stops (InBand / Unknown) and single wheel-point retry on no-move.
        int wheelCalls3 = 0;
        var budget3a = Activator.CreateInstance(budgetType, true);
        var task3a = (Task)wheelCore.Invoke(null, new object[]
        {
            49.5d, 50.5d, 50.0d, 2, 0.5d, false,
            (Func<double>)(() => 50.0d),
            (Func<string>)(() => "row-50"),
            (Func<string, string, bool>)((a, b) => string.Equals(a, b, StringComparison.Ordinal)),
            (Func<double, bool>)(_ => false),
            (Func<int, bool>)(_ => { wheelCalls3++; return true; }),
            (Func<bool>)(() => false),
            (Action)null,
            (Func<string>)(() => null),
            revealRow,
            DirDelegate(() => "InBand"),
            (Func<bool>)(() => true),
            (Func<Task<bool>>)(() => Task.FromResult(true)),
            CancellationToken.None,
            budget3a
        });
        task3a.GetAwaiter().GetResult();
        Require(task3a.GetType().GetProperty("Result").GetValue(task3a).ToString() == "dir_zero" &&
            wheelCalls3 == 0 && nativeStopProp.GetValue(budget3a).ToString() == "crossed_target_band",
            "InBand wheel stop fired unexpected wheel steps or wrong NativeStop.");

        var budget3b = Activator.CreateInstance(budgetType, true);
        var task3b = (Task)wheelCore.Invoke(null, new object[]
        {
            49.5d, 50.5d, 50.0d, 2, 0.5d, false,
            (Func<double>)(() => 50.0d),
            (Func<string>)(() => "row-50"),
            (Func<string, string, bool>)((a, b) => string.Equals(a, b, StringComparison.Ordinal)),
            (Func<double, bool>)(_ => false),
            (Func<int, bool>)(_ => { wheelCalls3++; return true; }),
            (Func<bool>)(() => false),
            (Action)null,
            (Func<string>)(() => null),
            revealRow,
            DirDelegate(() => "Unknown"),
            (Func<bool>)(() => true),
            (Func<Task<bool>>)(() => Task.FromResult(true)),
            CancellationToken.None,
            budget3b
        });
        task3b.GetAwaiter().GetResult();
        Require(task3b.GetType().GetProperty("Result").GetValue(task3b).ToString() == "dir_zero" &&
            wheelCalls3 == 0 && nativeStopProp.GetValue(budget3b).ToString() == "viewport_direction_unknown",
            "Unknown wheel stop allowed blind sweeping.");

        int wheelCalls3c = 0, pointChanges3c = 0;
        var budget3c = Activator.CreateInstance(budgetType, true);
        var task3c = (Task)wheelCore.Invoke(null, new object[]
        {
            40.0d, 45.0d, 10.0d, 2, 0.5d, false,
            (Func<double>)(() => 10.0d),
            (Func<string>)(() => "row-10"),
            (Func<string, string, bool>)((a, b) => string.Equals(a, b, StringComparison.Ordinal)),
            (Func<double, bool>)(_ => false),
            (Func<int, bool>)(_ => { wheelCalls3c++; return true; }),
            (Func<bool>)(() => { pointChanges3c++; return true; }),
            (Action)null,
            (Func<string>)(() => null),
            revealRow,
            DirDelegate(() => "Down"),
            (Func<bool>)(() => true),
            (Func<Task<bool>>)(() => Task.FromResult(true)),
            CancellationToken.None,
            budget3c
        });
        task3c.GetAwaiter().GetResult();
        Require(task3c.GetType().GetProperty("Result").GetValue(task3c).ToString() == "scroll_no_move" &&
            wheelCalls3c == 2 && pointChanges3c == 1 &&
            nativeStopProp.GetValue(budget3c).ToString() == "no_progress",
            "Stalled wheel did not retry once with a changed point before returning scroll_no_move.");

        Console.WriteLine("PASS content-verified SetScrollPercent fallback, wheel closed-loop stepping and safety stops");
    }

    private static void CheckSelectionGate<TReason>(MethodInfo gate) where TReason : struct
    {
        long revision = 0;
        int probes = 0;
        int yields = 0;
        bool active = true;
        bool matches = true;
        bool canRetry = true;
        var interrupted = (TReason)Enum.Parse(typeof(TReason),"interrupted");
        var ok = (TReason)Enum.Parse(typeof(TReason),"ok");
        Func<long,Task<(bool Visible,bool InitiallyVisible,TReason Reason)>> probe = snapshot =>
        {
            Require(snapshot == revision,"A dirty selection snapshot reached the scroll action.");
            if (++probes <= 6)
            {
                revision++;
                return Task.FromResult((false,false,interrupted));
            }
            return Task.FromResult((true,false,ok));
        };
        (bool Visible,bool InitiallyVisible,TReason Reason) Run(Action yielded)
        {
            var result = (Task<(bool,bool,TReason)>)gate.Invoke(null,new object[] {
                (Func<bool>)(()=>active),(Func<bool>)(()=>matches),(Func<long>)(()=>revision),
                (Func<bool>)(()=>canRetry),(Func<Task>)(()=>{yields++;yielded();return Task.CompletedTask;}),probe
            });
            return result.GetAwaiter().GetResult();
        }
        Require(Run(()=>{}).Visible && yields==6 && probes==7,
            "Repeated Outlook events for the original exhausted a fixed selection retry count.");
        yields = probes = 0;
        Require(Run(()=>matches=false).Reason.ToString()=="selection_changed" && probes==1 && yields==1,
            "The selection gate resumed scrolling after a different mail was selected.");
        matches = true;
        yields = probes = 0;
        Require(Run(()=>active=false).Reason.ToString()=="interrupted" && probes==1,
            "A cancelled selection gate issued a second scroll.");
        active = true;
        yields = probes = 0;
        Require(Run(()=>canRetry=false).Reason.ToString()=="budget_exhausted" && probes==1,
            "Selection churn escaped the shared wall-clock budget.");
        canRetry = true;
        probe = _ =>
        {
            canRetry = false;
            return Task.FromResult((true, false, ok));
        };
        var late = Run(() => { });
        Require(!late.Visible && late.Reason.ToString() == "budget_exhausted",
            "A visible row returned after the deadline was accepted.");
    }

    private static void CheckConfirmScrollSelection(Type addIn,Assembly assembly)
    {
        var central = assembly.GetType("OLS.AddIn.CentralMailList",true);
        typeof(PaneFilterCheck).GetMethod("CheckConfirmScrollSelectionCore",BindingFlags.NonPublic|BindingFlags.Static)
            .MakeGenericMethod(assembly.GetType("OLS.AddIn.NavigationReason",true))
            .Invoke(null,new object[] {
                addIn.GetMethod("ConfirmScrollSelection",BindingFlags.NonPublic|BindingFlags.Static),
                central.GetMethod("CheckScroll",BindingFlags.NonPublic|BindingFlags.Static),
                Activator.CreateInstance(central.GetNestedType("ScrollBudget",BindingFlags.NonPublic),true)
            });
    }

    private static void CheckConfirmScrollSelectionCore<TReason>(MethodInfo confirm,MethodInfo checkScroll,object budget)
        where TReason : struct
    {
        long version = 4, confirmed = 1;
        bool active = true, inTarget = true, sameMail = true;
        bool ActiveTarget()
        {
            if (!active) return false;
            if (inTarget) return true;
            active = false;
            return false;
        }
        bool RunConfirm() => (bool)confirm.Invoke(null,new object[] {
            (Func<bool>)ActiveTarget,(Func<bool>)(()=>sameMail),(Func<long>)(()=>version),
            (Action<long>)(latest => confirmed = latest)
        });
        string CheckStep() =>
            ((Task<TReason>)checkScroll.Invoke(null,new object[]{(Func<bool>)(()=>active),(Func<Task<bool>>)(()=>Task.FromResult(RunConfirm())),budget}))
                .GetAwaiter().GetResult().ToString();

        Require(CheckStep()=="ok" && confirmed==4,
            "A duplicate SelectionChange for the original mail interrupted scrolling or failed to advance.");

        version = 5; sameMail = false;
        Require(CheckStep()=="selection_changed" && confirmed==4,
            "Selecting a different mail during scroll did not stop with selection_changed.");

        version = 6; sameMail = true; inTarget = false;
        Require(CheckStep()=="interrupted" && confirmed==4,
            "Leaving the target folder reported selection_changed instead of interrupted.");

        active = true; inTarget = true; sameMail = false; active = false;
        Require(CheckStep()=="interrupted" && confirmed==4,
            "An inactive scroll reported selection_changed instead of interrupted.");
    }

    private static void CheckHeaderOverlay(Assembly assembly, IntPtr owner)
    {
        var type = assembly.GetType("OLS.AddIn.HeaderArrows");
        var arrows = type.GetConstructors(Instance).Single().Invoke(new object[] {
            owner, (Action)(() => { }), (Action<Exception>)(e => { throw e; }), null });
        try
        {
            var draw = type.GetMethod("Draw",Instance);
            var positions = Enumerable.Range(0,6).Select(i => new System.Windows.Rect(-14000 + i*60, -14000,15,15)).ToArray();
            draw.Invoke(arrows,new object[] { positions });
            var strip = Element<System.Windows.Window>(arrows,"strip");
            var first = ((Canvas)strip.Content).Children[0];
            IntPtr handle = new WindowInteropHelper(strip).Handle;
            draw.Invoke(arrows,new object[]{ positions.Skip(2).ToArray() });
            draw.Invoke(arrows,new object[]{ new System.Windows.Rect[0] });
            draw.Invoke(arrows,new object[]{ positions });
            Require(handle != IntPtr.Zero && handle == new WindowInteropHelper(strip).Handle &&
                ReferenceEquals(first, ((Canvas)strip.Content).Children[0]) && ((Canvas)strip.Content).Children.Count == 6,
                "Header layout changes rebuilt the overlay or arrow buttons.");
            Require(!Element<DispatcherTimer>(arrows,"debounce").IsEnabled,"Idle headers polled the provider.");
            type.GetField("nativeHeader", Instance).SetValue(arrows, new IntPtr(101));
            type.GetField("nativeList", Instance).SetValue(arrows, new IntPtr(202));
            bool Affects(int handle, int objectId) => (bool)type.GetMethod("AffectsHeader", Instance)
                .Invoke(arrows, new object[] { new IntPtr(handle), objectId });
            Require(Affects(101, 0) && Affects(202, -6) && !Affects(202, -5) && !Affects(303, 0),
                "Vertical scrolling or an unrelated window dirtied the header geometry.");
        }
        finally { ((IDisposable)arrows).Dispose(); }
        Console.WriteLine("PASS idle header timer, one retained header HWND and six pooled buttons");
    }

    private static void CheckWorkerStartupRecord(Assembly assembly)
    {
        const BindingFlags members = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Static;
        var type = assembly.GetType("OLS.AddIn.WorkerStartupRecord",true);
        var record = Activator.CreateInstance(type,true);
        var build = Guid.NewGuid();
        void Set(string field, object value) => type.GetField(field,members).SetValue(record,value);
        void Stage(string name) => Set("Phase",Enum.Parse(type.GetField("Phase",members).FieldType,name));
        var failureType = type.GetField("Failure",members).FieldType;
        void Failure(string name) => Set("Failure",Enum.Parse(failureType,name));
        var launchBlock = type.GetMethod("LaunchBlock",members);
        var canResume = type.GetMethod("CanResume",members);
        var classify = type.GetMethod("ClassifyFailure",members);
        string Classify(Exception error, int? exitCode, bool handshake = true, bool cancelled = false) =>
            classify.Invoke(null,new object[] {error,exitCode,handshake,cancelled}).ToString();
        bool Resume(int owner, long ownerStarted, int session, Guid version) =>
            (bool)canResume.Invoke(record,new object[] {owner,ownerStarted,session,version});
        bool Launch(int host, Guid binary, bool previousOwnerGone, bool previousChildGone, bool untracked = false)
        {
            Func<int,long,int,bool> gone = (pid,started,session) =>
            {
                Require(session == 4 && (pid == 10 && started == 50L || pid == 20 && started == 100L),
                    "Worker startup liveness lost the session or process-start identity.");
                return pid == 10 ? previousOwnerGone : previousChildGone;
            };
            return launchBlock.Invoke(record,new object[] {
                host,host == 10 ? 50L : 200L,4,binary,gone,gone,new Func<bool>(()=>untracked)
            }).ToString()=="None";
        }
        Set("Build",build); Set("HostPid",10); Set("HostStartUtcTicks",50L); Set("Session",4);
        Stage("Starting");
        Require(!Launch(11,build,false,true) && !Launch(10,build,true,true,true) && !Launch(11,build,true,true,true) &&
            Launch(11,build,true,true) && Launch(10,build,true,true),
            "Interrupted startup retried despite a live owner or failed to recover with the startup lock and no child.");
        Set("WorkerPid",20); Set("WorkerStartUtcTicks",100L);
        Require(!Launch(11,build,true,false) && Launch(11,build,true,true), "Recorded previous child was not checked.");

        Stage("Ready");
        Require(!Launch(10,build,false,false) && Launch(10,build,false,true), "Ready Worker lifecycle accepted a duplicate.");
        Require(Resume(10,50L,4,build) && !Resume(11,200L,4,build) &&
            !Resume(10,50L,4,Guid.NewGuid()), "A ready Worker was not bound to its Outlook process and signed build.");
        Stage("Retriable");
        Require(!Launch(10,build,false,false) && Launch(10,build,false,true), "Busy startup retried before the child exited.");
        Failure("HandshakeTimeout");
        Require(Resume(10,50L,4,build) && !Resume(10,51L,4,build) && !Resume(10,50L,5,build) &&
            !Resume(10,50L,4,Guid.NewGuid()) && !Resume(11,50L,4,build),
            "Handshake recovery adopted a Worker outside its recorded Outlook lifetime.");
        Require(Launch(11,build,true,true), "A retryable startup blocked the same build after both processes exited.");
        Require(Classify(new TimeoutException(),null)=="HandshakeTimeout" &&
            Classify(new OperationCanceledException(),null)=="HandshakeTimeout" &&
            Classify(new OperationCanceledException(),null,true,true)=="Cancelled" &&
            Classify(new EndOfStreamException(),null)=="PipeInterrupted" &&
            Classify(new IOException("fixture",unchecked((int)0x80070079)),null)=="PipeInterrupted" &&
            Classify(new IOException("fixture",unchecked((int)0x80070079)),null,false)=="Unexpected" &&
            Classify(new TimeoutException(),5)=="Busy" && Classify(new TimeoutException(),1)=="Unexpected" &&
            Classify(new TimeoutException(),7)=="IndexIntegrity" && Classify(new TimeoutException(),9)=="AccessDenied" &&
            Classify(new UnauthorizedAccessException(),null)=="AccessDenied" &&
            Classify(new UnauthorizedAccessException {Data={ ["OlsPipePhase"]="peer" }},null)=="IdentityMismatch" &&
            Classify(new UnauthorizedAccessException("worker_handshake_mismatch"),null)=="IdentityMismatch",
            "Startup failure classification confused a transient connection error with a hard stop.");
        var isDenied = type.GetMethod("IsAccessDenied",members);
        foreach (var deniedError in new Exception[] {new System.ComponentModel.Win32Exception(5),
            new System.ComponentModel.Win32Exception(1260), new OperationCanceledException(),
            new TimeoutException(),new IOException()})
        {
            int? workerExit = deniedError is System.ComponentModel.Win32Exception ? (int?)null : 9;
            deniedError.Data["OlsWorkerFailure"] = Classify(deniedError,workerExit);
            Require((bool)isDenied.Invoke(null,new object[] {deniedError}),
                "A classified AppLocker/process/exit-code denial bypassed the UI and sync stop gate.");
        }
        Require(!(bool)isDenied.Invoke(null,new object[] {new InvalidOperationException()}),
            "An ordinary startup error was treated as an access denial.");
        Stage("Blocked");
        Failure("None"); // Older marker with no reliable reason.
        Require(!Resume(10,50L,4,build), "An ambiguous older marker allowed reattachment.");
        Require(Launch(11,build,true,true) && !Launch(10,build,false,true) && !Launch(11,Guid.NewGuid(),true,false),
            "An old ambiguous failure did not recover in a new host or bypassed a live child.");
        Failure("Unexpected");
        Require(Launch(11,build,true,true) && !Launch(11,build,false,true) && !Launch(11,build,true,false) &&
            !Launch(10,build,false,true), "Same-build restart recovery ignored recorded owner or child liveness.");
        Require(Launch(11,build,true,true,true), "A different profile's Worker blocked a fully recorded, exited child.");
        var authorize = type.GetMethod("AuthorizeManualRetry",members);
        bool Retry() => (bool)authorize.Invoke(record,new object[] {10,50L,4,build,
            new Func<bool>(()=>true),new Func<bool>(()=>false)});
        Require(Retry() && Launch(10,build,false,true), "Explicit recovery could not authorize one clean retry.");
        Stage("Blocked");
        Require(!Retry(), "A repeated user click bypassed the one-retry budget.");
        foreach (string failure in new[] { "AccessDenied", "IdentityMismatch" })
        {
            Failure(failure);
            Require(Launch(11,build,true,true) && !Launch(10,build,false,true) && !Retry() &&
                !Launch(11,build,false,true) && !Launch(11,build,true,false),
                "Security restart recovery bypassed a live process or allowed a same-host retry.");
        }
        Failure("IndexIntegrity");
        Require(!Launch(11,build,true,true) && !Retry(), "Index integrity was retried without compatible repair.");
        var processGone = type.GetMethod("IsRecordedProcessGone",members);
        using (var process = Process.GetCurrentProcess())
        {
            long started = process.StartTime.ToUniversalTime().Ticks;
            bool Gone(string name,long ticks) => (bool)processGone.Invoke(null,new object[] {
                name,process.Id,ticks,process.SessionId
            });
            Require(!Gone(process.ProcessName,started) && Gone(process.ProcessName,started-1) &&
                Gone("NotTheRecordedOlsExecutable",started),
                "Process liveness accepted a recycled PID or dismissed the actual recorded instance.");
        }
        typeof(PaneFilterCheck).GetMethod("CheckPriorWorkerWait",members)
            .MakeGenericMethod(assembly.GetType("OLS.AddIn.WorkerLaunchBlock",true))
            .Invoke(null,new object[]{assembly.GetType("OLS.AddIn.ThisAddIn",true).GetMethod("WaitForPriorWorker",members)});

        var addin = assembly.GetType("OLS.AddIn.ThisAddIn",true);
        var shutdown = addin.GetMethod("TryPriorWorkerShutdown",members);
        foreach (var failure in new Exception[] { new IOException(), new UnauthorizedAccessException(),
            new InvalidOperationException(), new PipeRpcException(-1,"fixture"), new TimeoutException(),
            new OperationCanceledException() })
        {
            shutdown.Invoke(null,new object[] {(Action)(()=>throw failure),CancellationToken.None});
        }
        using (var cancelled = new CancellationTokenSource())
        {
            cancelled.Cancel();
            try
            {
                shutdown.Invoke(null,new object[] {(Action)(()=>{}),cancelled.Token});
                throw new Exception("A cancelled orphan wait was continued.");
            }
            catch (TargetInvocationException error) when (error.InnerException is OperationCanceledException) { }
        }

        string locks = Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"startup-locks-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(locks);
        var probeLocks = addin.GetMethod("WriterLocksReleasedInDirectory",members);
        bool LocksReleased() => (bool)probeLocks.Invoke(null,new object[] {locks});
        string writerLock = Path.Combine(locks,"writer-session.lock");
        Require(LocksReleased(),"Absent writer locks prevented recovery.");
        using (var held = new FileStream(writerLock,FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None))
            Require(!LocksReleased(),"An active writer lock allowed recovery.");
        Require(LocksReleased(),"Released writer lock prevented recovery.");
        File.Delete(writerLock);
        Directory.CreateDirectory(writerLock);
        Require(!LocksReleased(),"An inaccessible writer-lock path allowed recovery or escaped as a denial.");

        string diagnostics = Path.Combine(locks,"diagnostics");
        var timing = assembly.GetType("OLS.AddIn.PaneTiming",true).GetMethod("RecordSyncError",members);
        var repeated = new InvalidOperationException("fixture");
        repeated.Data["OlsOutlookOperation"] = "WorkerStartup.Failed";
        for (int i=0;i<2;i++) timing.Invoke(null,new object[]{repeated,false,"Outlook.ExplorerUi",1,diagnostics});
        Require(File.ReadAllLines(Path.Combine(diagnostics,"sync-errors.jsonl")).Length==1,
            "The same startup exception was logged twice through the UI boundary.");

        string marker = Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"worker-startup-fixture-"+Guid.NewGuid().ToString("N")+".json");
        var read = type.GetMethod("Read",members);
        var write = type.GetMethod("Write",members);
        try
        {
            Require(read.Invoke(null,new object[] {marker}) == null, "Absent startup marker became a failure.");
            write.Invoke(record,new object[] {marker});
            Stage("Retriable");
            Failure("HandshakeTimeout");
            write.Invoke(record,new object[] {marker});
            var roundTrip = read.Invoke(null,new object[] {marker});
            Require(type.GetField("Phase",members).GetValue(roundTrip).ToString()=="Retriable" &&
                type.GetField("Failure",members).GetValue(roundTrip).ToString()=="HandshakeTimeout" &&
                (int)type.GetField("WorkerPid",members).GetValue(roundTrip)==20,"Atomic startup marker did not retain process facts.");
            File.WriteAllText(marker,"{\"mode\":\"worker\"}");
            try { read.Invoke(null,new object[] {marker}); throw new InvalidOperationException("Wrong startup marker format was trusted."); }
            catch (TargetInvocationException error) when (error.InnerException is InvalidDataException) { }
            var recoveringRead = type.GetMethod("ReadForStartup",members);
            try { recoveringRead.Invoke(null,new object[] {marker,new Func<bool>(()=>false)}); throw new Exception("Unsafe marker recovery succeeded."); }
            catch (TargetInvocationException error) when (error.InnerException is InvalidDataException) { }
            Require(File.Exists(marker), "Unsafe marker recovery moved the source.");
            Require(recoveringRead.Invoke(null,new object[] {marker,new Func<bool>(()=>true)}) == null &&
                !File.Exists(marker) && Directory.GetFiles(Path.GetDirectoryName(marker),Path.GetFileName(marker)+".corrupt-*").Length == 1,
                "Safe corrupt-marker recovery did not preserve exactly one backup.");
            Set("FormatVersion",2);
            write.Invoke(record,new object[] {marker});
            Set("FormatVersion",1);
            try { recoveringRead.Invoke(null,new object[] {marker,new Func<bool>(()=>true)}); throw new Exception("Unknown format recovered as corrupt JSON."); }
            catch (TargetInvocationException error) when (error.InnerException is InvalidDataException) { }
            Require(File.Exists(marker), "Unknown format was removed.");
        }
        finally { if (File.Exists(marker)) File.Delete(marker); }
        Console.WriteLine("PASS atomic startup marker, PID reuse guard, interrupted owner, live child and blocked retry");
    }

    private static void CheckWorkerStartupRecovery(Assembly assembly)
    {
        const BindingFlags members = BindingFlags.NonPublic | BindingFlags.Static;
        var start = assembly.GetType("OLS.AddIn.ThisAddIn",true).GetMethod("StartWorkerLocked",members);
        string image = Assembly.GetExecutingAssembly().Location;
        string profile = Guid.NewGuid().ToString("N");
        string folder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"startup-recovery-"+profile);
        Directory.CreateDirectory(folder);
        Guid build = Guid.NewGuid();
        var children = new List<(Process Process,EventWaitHandle Exit,long Started)>();
        Func<string,string,int,Process> launch = (path,_,__) =>
        {
            string name = @"Local\OLS-startup-fixture-" + Guid.NewGuid().ToString("N");
            var stopped = new EventWaitHandle(false,EventResetMode.ManualReset,name);
            var child = Process.Start(new ProcessStartInfo(path,"--startup-fixture " + name)
                {UseShellExecute=false,CreateNoWindow=true});
            children.Add((Process.GetProcessById(child.Id),stopped,child.StartTime.ToUniversalTime().Ticks));
            return child;
        };
        IDisposable Run(string name, Func<Process,PipeMailSearchClient,int,bool,CancellationToken,WorkerHello> handshake)
        {
            try
            {
                return (IDisposable)start.Invoke(null,new object[] {
                    image,Path.Combine(folder,name+".json"),profile,build,CancellationToken.None,launch,handshake
                });
            }
            catch (TargetInvocationException error) { throw error.InnerException; }
        }
        void ExitLast()
        {
            var child = children.Last();
            child.Exit.Set();
            Require(child.Process.WaitForExit(5000),"Startup fixture child did not exit.");
        }
        try
        {
            int calls = 0;
            try
            {
                Run("next-click",(_,__,___,____,_____) => { calls++; throw new TimeoutException(); });
                throw new InvalidOperationException("Stalled handshake was accepted.");
            }
            catch (TimeoutException error) when (error.Message=="worker_start_retryable") { }
            Require(children.Count==1 && calls==2,"Handshake retry exceeded its budget or duplicated the Worker.");
            using (Run("next-click",(child,_,host,resuming,__) =>
            {
                Require(resuming && child.Id==children.Last().Process.Id,"The next attempt lost the original Worker.");
                return new WorkerHello {OutlookPid=host,Version=1};
            }))
                Require(children.Count==1,"Explicit retry created a duplicate Worker.");
            using (Run("next-click",(child,_,host,resuming,__) =>
            {
                Require(resuming && child.Id==children.Last().Process.Id,"A Ready record lost its live Worker.");
                return new WorkerHello {OutlookPid=host,Version=1};
            }))
                Require(children.Count==1,"Reconnecting to a Ready Worker duplicated it.");
            ExitLast();

            calls = 0;
            using (Run("exited-process",(_,__,host,resuming,___) =>
            {
                Require(!resuming,"An exited Worker was reused.");
                if (++calls==1) { ExitLast(); throw new EndOfStreamException(); }
                return new WorkerHello {OutlookPid=host,Version=1};
            }))
                Require(children.Count==3 && calls==2,"An exited Worker was not restarted exactly once.");
            ExitLast();

            var denied = new UnauthorizedAccessException("synthetic denial");
            denied.Data["OlsOutlookOperation"] = "WorkerStartup.FixtureDenied";
            try
            {
                Run("denied",(_,__,___,____,_____) => { ExitLast(); throw denied; });
                throw new InvalidOperationException("Access denial was ignored.");
            }
            catch (UnauthorizedAccessException error)
            {
                Require(ReferenceEquals(error,denied) && Equals(error.Data["OlsWorkerFailure"],"AccessDenied") &&
                    Equals(error.Data["OlsOutlookOperation"],"WorkerStartup.FixtureDenied"),
                    "Startup denial lost its original operation or diagnostic identity.");
            }
            try
            {
                Run("denied",(_,__,host,___,____) => new WorkerHello {OutlookPid=host,Version=1});
                throw new InvalidOperationException("Access denial permitted a later launch.");
            }
            catch (InvalidOperationException error) when (error.Message=="worker_start_not_safe_to_retry") { }
            Require(children.Count==4,"A protected startup failure launched a second Worker.");

            var recordType = assembly.GetType("OLS.AddIn.WorkerStartupRecord",true);
            const BindingFlags fields = BindingFlags.Instance | BindingFlags.NonPublic;
            var old = Activator.CreateInstance(recordType,true);
            void SetOld(string field, object value) => recordType.GetField(field,fields).SetValue(old,value);
            using (var host = Process.GetCurrentProcess())
            {
                var dead = children[0].Process;
                SetOld("Build",build);
                SetOld("Phase",Enum.Parse(recordType.GetField("Phase",fields).FieldType,"Blocked"));
                SetOld("Failure",Enum.Parse(recordType.GetField("Failure",fields).FieldType,"Unexpected"));
                SetOld("Session",host.SessionId);
                SetOld("HostPid",dead.Id);
                SetOld("HostStartUtcTicks",children[0].Started);
                SetOld("WorkerPid",dead.Id);
                SetOld("WorkerStartUtcTicks",children[0].Started);
                recordType.GetMethod("Write",fields).Invoke(old,new object[] {Path.Combine(folder,"new-host.json")});
                using (Run("new-host",(_,__,id,resuming,___) =>
                {
                    Require(!resuming,"A dead blocked Worker was reused.");
                    return new WorkerHello {OutlookPid=id,Version=1};
                })) Require(children.Count==5,"A same-build Blocked record did not recover in a new host.");

                var liveChild = children.Last().Process;
                SetOld("WorkerPid",liveChild.Id);
                SetOld("WorkerStartUtcTicks",liveChild.StartTime.ToUniversalTime().Ticks);
                string orphanMarker = Path.Combine(folder,"orphan-wait.json");
                recordType.GetMethod("Write",fields).Invoke(old,new object[] {orphanMarker});
                byte[] originalOrphan = File.ReadAllBytes(orphanMarker);
                try
                {
                    Run("orphan-wait",(_,__,id,___,____) => new WorkerHello {OutlookPid=id,Version=1});
                    throw new Exception("A still-running orphan was replaced.");
                }
                catch (TimeoutException error) when (error.Message == "worker_start_previous_busy") { }
                var waitingRecord = recordType.GetMethod("Read",BindingFlags.Static|BindingFlags.NonPublic).Invoke(null,new object[] {orphanMarker});
                Require(recordType.GetField("Phase",fields).GetValue(waitingRecord).ToString()=="Blocked" && children.Count==5 &&
                    File.ReadAllBytes(orphanMarker).SequenceEqual(originalOrphan),
                    "Waiting for an orphan changed the original Blocked evidence or duplicated a child.");
                ExitLast();
                using (Run("orphan-wait",(_,__,id,___,____) => new WorkerHello {OutlookPid=id,Version=1}))
                    Require(children.Count==6,"Orphan recovery did not resume after its process exited.");
                ExitLast();
            }
        }
        finally
        {
            foreach (var child in children)
            {
                child.Exit.Set();
                child.Process.WaitForExit(5000);
                child.Process.Dispose();
                child.Exit.Dispose();
            }
        }
        Console.WriteLine("PASS Worker startup retry, real process identity, next-click recovery and denial gate");
    }

    private static void CheckPriorWorkerWait<TBlock>(MethodInfo wait) where TBlock : struct
    {
        TBlock Result(string name) => (TBlock)Enum.Parse(typeof(TBlock),name);
        int samples = 0;
        wait.Invoke(null,new object[] {
            (Func<TBlock>)(()=>Result(++samples <= 2 ? "PreviousWorker" : "None")),CancellationToken.None
        });
        Require(samples==3,"Startup did not wait for an exiting previous Worker.");
        samples = 0;
        try
        {
            wait.Invoke(null,new object[] {(Func<TBlock>)(()=>{samples++;return Result("HardFailure");}),CancellationToken.None});
            throw new InvalidOperationException("A hard startup block was ignored.");
        }
        catch (TargetInvocationException failure) when (failure.InnerException is InvalidOperationException error &&
            error.Message=="worker_start_not_safe_to_retry")
        {
            Require(samples==1,"A hard startup block was retried.");
        }
        samples = 0;
        var waiting = Stopwatch.StartNew();
        try
        {
            wait.Invoke(null,new object[] {(Func<TBlock>)(()=>Result("PreviousWorker")),CancellationToken.None});
            throw new InvalidOperationException("An active old Worker was accepted.");
        }
        catch (TargetInvocationException failure) when (failure.InnerException is TimeoutException error &&
            error.Message == "worker_start_previous_busy")
        {
            Require(waiting.ElapsedMilliseconds >= 1400 && waiting.ElapsedMilliseconds < 2500,
                "Old-worker wait did not return within its bounded budget.");
        }
        samples = 0;
        using (var cancel = new CancellationTokenSource())
        {
            try
            {
                wait.Invoke(null,new object[] {(Func<TBlock>)(()=>{samples++;cancel.Cancel();return Result("PreviousOutlook");}),cancel.Token});
                throw new InvalidOperationException("A cancelled startup wait proceeded.");
            }
            catch (TargetInvocationException failure) when (failure.InnerException is OperationCanceledException)
            {
                Require(samples==1,"A cancelled startup continued checking the previous Outlook.");
            }
        }
    }

    [STAThread]
    public static int Main(string[] args)
    {
        try { return RunChecks(args); }
        catch (Exception error)
        {
            var cause = error.GetBaseException();
            Console.Error.WriteLine(cause.GetType().FullName + ": " + cause.Message);
            return 1;
        }
    }

    private static int RunChecks(string[] args)
    {
        if (args.Length==2 && args[0]=="--startup-fixture")
        {
            using (var stopped = EventWaitHandle.OpenExisting(args[1]))
                return stopped.WaitOne(15000) ? 0 : 1;
        }
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        CheckWorkerStartupRecord(typeof(SearchCard).Assembly);
        CheckWorkerStartupRecovery(typeof(SearchCard).Assembly);
        SyncPipelineCheck.Run();
        if (args.Length==1 && args[0]=="--sync-pipeline") return 0;
        var assembly=typeof(SearchCard).Assembly;
        CheckTimingPage(assembly);
        var exitJson = assembly.GetType("OLS.AddIn.PaneTiming").GetMethod("SessionExitJson",BindingFlags.Static | BindingFlags.NonPublic);
        Require((string)exitJson.Invoke(null,new object[] { 123,0,24.125 }) ==
            "{\"workerPid\":123,\"exitCode\":0,\"elapsedMs\":24.125}", "Session-exit receipt lost its numeric duration on .NET Framework.");
        var sliceJson = assembly.GetType("OLS.AddIn.PaneTiming").GetMethod("SyncSliceSummaryJson",BindingFlags.Static | BindingFlags.NonPublic);
        Require((string)sliceJson.Invoke(null,new object[] { 42L,200,21.0,40.125 }) ==
            "{\"timestamp\":42,\"foregroundSamples\":200,\"p95UpperMs\":21.000,\"maxMs\":40.125}",
            "Sync-slice summary lost its numeric maximum on .NET Framework.");
        var cadenceJson = assembly.GetType("OLS.AddIn.OutlookIndex").GetMethod("FormatSyncCadence",BindingFlags.Static | BindingFlags.NonPublic);
        var cadenceOutcome = Enum.Parse(assembly.GetType("OLS.AddIn.SyncCadenceOutcome"),"DeferredRetainedRemovals");
        Require((string)cadenceJson.Invoke(null,new object[] { 42L,120.125,cadenceOutcome,120000,0L,0L,1,1,
                new[] { 0,0,22,0,0,1,0,0,1,0,0,165,1,0,0,0,1,0,0,1,0,3 } }) ==
            "{\"timestamp\":42,\"elapsedMs\":120.125,\"outcome\":\"DeferredRetainedRemovals\",\"nextPollMs\":120000," +
            "\"contentChanges\":0,\"watchEvents\":0,\"deferredFolders\":1,\"dirtyFolders\":1,\"stateSaves\":0," +
            "\"scanStateSaves\":0,\"requiredStateSaves\":0,\"supplementalChecks\":22,\"invalidScanOpens\":0," +
            "\"invalidInventoryOpens\":0,\"invalidIndexedRemovals\":1,\"invalidMoveOpens\":0,\"deferredCooldown\":0," +
            "\"invalidIndexedUnreadable\":1,\"invalidIndexedReadable\":0,\"invalidIndexedOther\":0," +
            "\"cachedInvalidIndexedRemovals\":165,\"retainedIndexedMail\":1,\"retainedIndexedNonMail\":0," +
            "\"removalFolderChanged\":0,\"removalWatchChanged\":0,\"invalidIndexedZeroFlags\":1," +
            "\"invalidIndexedNonzeroFlags\":0,\"invalidIndexedUnexpectedEncoding\":0," +
            "\"removalConfirmationMissing\":1,\"removalConfirmationStale\":0,\"removalConfirmationNonMail\":3}",
            "Sync cadence diagnostics must contain only numeric fields and a fixed outcome.");
        var idShape = assembly.GetType("OLS.AddIn.OutlookIndex").GetMethod("InvalidRemovalIdShape",BindingFlags.Static | BindingFlags.NonPublic);
        Require(idShape.Invoke(null,new object[] { "00000000AC" }).ToString()=="InvalidIndexedZeroFlags" &&
            idShape.Invoke(null,new object[] { "80000000ac" }).ToString()=="InvalidIndexedNonzeroFlags" &&
            idShape.Invoke(null,new object[] { "00000000?" }).ToString()=="InvalidIndexedUnexpectedEncoding",
            "EntryID diagnostics must count only a recognized MAPI header shape.");
        var flags=BindingFlags.Instance|BindingFlags.Public|BindingFlags.NonPublic;
        var ribbon=assembly.GetType("OLS.AddIn.ProbeRibbon",true);
        var instance=ribbon.GetConstructors(flags).Single().Invoke(new object[]{null});
        string xml=(string)ribbon.GetMethod("GetCustomUI").Invoke(instance,new object[]{"Microsoft.Outlook.Explorer"});
        var ribbonXml=new System.Xml.XmlDocument();
        ribbonXml.LoadXml(xml);
        if(!xml.Contains("getImage='SearchIcon'") || !xml.Contains("ContextMenuMailItem") ||
            !xml.Contains("ContextMenuMultipleItems"))return 5;
        foreach (string headerMenu in new[] { "ContextMenuTableViewColumn", "ContextMenuFilterAndArrangement" })
        {
            var header = ribbonXml.SelectSingleNode("//*[local-name()='contextMenu' and @idMso='" + headerMenu + "']");
            if (header == null ||
                header.SelectNodes("./*[local-name()='button' and @idMso='FilterView' and @insertBeforeMso='CurrentViewSettings']").Count != 1 ||
                header.SelectNodes("./*[@onAction='ClearHeaderFilter' or @onAction='RestoreHeaderFilter']").Count != 2) return 5;
        }
        var addinType = assembly.GetType("OLS.AddIn.ThisAddIn", true);
        var bounds = addinType.GetMethod("SearchPanelBounds", BindingFlags.Static | BindingFlags.NonPublic);
        var area = new System.Windows.Rect(-1920, -150, 1400, 900);
        foreach (System.Windows.Point position in new[] { area.TopLeft, new System.Windows.Point(area.Right - 60, area.Bottom - 60),
            new System.Windows.Point(area.Left + 640, area.Top + 200) })
        {
            var ball = new System.Windows.Rect(position, new System.Windows.Size(60, 60));
            var panel = (System.Windows.Rect)bounds.Invoke(null, new object[] { area, ball, 1.5 });
            if (!area.Contains(panel) || panel.IntersectsWith(ball) || panel.Width <= 0 || panel.Height <= 0) return 5;
        }
        Console.WriteLine("PASS header menu IDs and panel placement across mixed-DPI edges");
        string read=(string)ribbon.GetMethod("GetCustomUI").Invoke(instance,new object[]{"Microsoft.Outlook.Mail.Read"});
        var readXml=new System.Xml.XmlDocument();
        readXml.LoadXml(read);
        if(!read.Contains("TabReadMessage"))return 5;
        foreach(var action in new[]{"IndexSelectedMail","RevokeSelectedMail","InspectSelectedMail"})
        {
            string path="//*[@onAction='"+action+"']";
            if(ribbonXml.SelectNodes(path).Count!=2 || readXml.SelectNodes(path).Count!=1 || ribbon.GetMethod(action)==null)return 5;
        }
        if(ribbon.GetMethod("GetCustomUI").Invoke(instance,new object[]{"Microsoft.Outlook.Mail.Compose"})!=null)return 5;
        var ole=ribbon.GetMethod("SearchIcon").Invoke(instance,new object[]{null});
        using(var converted=PictureReader.Read(ole))
        using(var pixels=new System.Drawing.Bitmap(converted))
        using(var expected=new System.Drawing.Bitmap(args[0]))
        {
            if(pixels.Size!=expected.Size)return 7;
            int mismatch=0;
            for(int y=0;y<32;y++)
                for(int x=0;x<32;x++)
                    if((pixels.GetPixel(x,y).ToArgb() & 0xffffff)!=(expected.GetPixel(x,y).ToArgb() & 0xffffff))mismatch++;
            Console.WriteLine("Ribbon bitmap mismatched pixels: "+mismatch+" / 1024");
            if(mismatch!=0)return 8;
        }
        GC.KeepAlive(ole);
        using(var stream=assembly.GetManifestResourceStream("OLS.Ribbon.Icon"))
        {
            var icon=new System.Windows.Media.Imaging.IconBitmapDecoder(stream,System.Windows.Media.Imaging.BitmapCreateOptions.None,System.Windows.Media.Imaging.BitmapCacheOption.OnLoad);
            if(!icon.Frames.Select(f=>f.PixelWidth).SequenceEqual(new[]{16,24,32,48,64,128,256}))return 6;
        }
        Console.WriteLine("PASS seven embedded OLS icon sizes and Ribbon callback");
        var client=new PaneFilterCheck();
        var index=assembly.GetType("OLS.AddIn.OutlookIndex",true).GetConstructors(flags).Single(c=>c.GetParameters().Length==1).Invoke(new object[]{client});
        var firstSurface = new object();
        var secondSurface = new object();
        Run(index, "SetPolicyExposure", firstSurface, true);
        Run(index, "SetPolicyExposure", firstSurface, true);
        Run(index, "SetPolicyExposure", secondSurface, true);
        Require(Element<int>(index, "policySurfaceCount") == 2, "A duplicate visibility event changed policy exposure ownership.");
        Run(index, "SetPolicyExposure", firstSurface, false);
        Require(Element<int>(index, "policySurfaceCount") == 1, "Closing one window removed another window's policy exposure.");
        Run(index, "SetPolicyExposure", secondSurface, false);
        Require(Element<int>(index, "policySurfaceCount") == 0, "Closed surfaces kept idle policy polling active.");
        var type=assembly.GetType("OLS.AddIn.SearchPane",true);
        var located=new System.Collections.Generic.List<string>();
        var opened=new System.Collections.Generic.List<string>();
        var pane=type.GetConstructors(flags).Single().Invoke(new object[]{client,index,new Action<SearchCard>(c=>opened.Add(c.EntryId)),new Action(()=>{})});
        var input=(TextBox)type.GetField("input",flags).GetValue(pane);
        var box=(CheckBox)type.GetField("attached",flags).GetValue(pane);
        type.GetMethod("ActivatePane",flags).Invoke(pane,null);
        input.Text="上個月寄給 Amy 有附件 M402-X90";Drain();
        var q=client.latest;
        if(q==null || q.Query!="M402-X90" || q.To!="Amy" || q.HasRealAttachment!=true || !q.DateFromUtc.HasValue || !q.DateToUtc.HasValue)return 1;
        box.IsChecked=false;
        Require(client.latest.HasRealAttachment == null, "Checkbox waited for keyboard debounce.");
        Drain();
        if(client.latest.HasRealAttachment.HasValue)return 2;
        input.Text="來自 Jack";Drain();
        if(client.latest.From!="Jack" || !string.IsNullOrEmpty(client.latest.To))return 3;
        type.GetMethod("ClearFilters",flags).Invoke(pane,null);Drain();
        q=client.latest;
        if(!string.IsNullOrWhiteSpace(q.Query+q.From+q.To)||q.HasRealAttachment.HasValue||q.DateFromUtc.HasValue)return 4;
        var list=(ListBox)type.GetField("list",flags).GetValue(pane);
        var sort=(ComboBox)type.GetField("sort",flags).GetValue(pane);
        list.SelectedIndex=0;
        type.GetMethod("DeactivatePane",flags).Invoke(pane,null);
        type.GetMethod("ActivatePane",flags).Invoke(pane,null);
        if(list.Items.Count!=1 || list.SelectedIndex!=0 || client.latest.SortOrder!="newest")return 9;
        sort.SelectedIndex=1;Drain();
        if(client.latest.SortOrder!="oldest")return 10;
        client.Multiple=true;input.Text="to16 FINAL";Drain();
        list.SelectedIndex=6;
        type.GetMethod("DeactivatePane",flags).Invoke(pane,null);
        type.GetMethod("ActivatePane",flags).Invoke(pane,null);
        type.GetMethod("More",flags).Invoke(pane,null);Drain();
        if(client.InitialCountSeen!=40 || list.Items.Count!=40 || list.SelectedIndex!=6)return 11;
        var waiting=new TaskCompletionSource<SearchPage>();
        client.DelayNext=waiting;input.Text="to16";Drain();client.HideFirst=true;
        index.GetType().GetMethod("Revoke",flags).Invoke(index,new object[]{"bench",new[]{"0"}});
        waiting.SetResult(new SearchPage {Items=new[]{new SearchCard {StoreId="bench",EntryId="0",Subject="revoked",Snippet=""}}});
        Drain();
        if(list.Items.Count==0 || list.Items.Cast<SearchCard>().Any(row=>row.EntryId=="0"))return 12;
        var window=new System.Windows.Window {Content=pane,Width=470,Height=570,ShowActivated=false,
            ShowInTaskbar=false,Left=-15000,Top=-15000,WindowStartupLocation=System.Windows.WindowStartupLocation.Manual};
        try
        {
            window.Show();Drain();
            int applyCount = 0;
            int restoreRequests = 0;
            Run(pane,"BindExplorerActions",(Action<SearchCard,long>)((card,_)=>located.Add(card.EntryId)),
                (Action)(()=>{}),(Action)(()=>{}),(Action)(()=>{}),(Action)(()=>{}),(Action)(()=>{}),(Action)(()=>{}),
                (Action)(()=>applyCount++),(Action)(()=>{}),(Action)(()=>restoreRequests++));
            CheckCentralPane(pane, client, () => applyCount, () => restoreRequests);
            pane.GetType().GetMethod("ShowNavigationStatus",flags).Invoke(pane,new object[] {"已定位"});
            window.UpdateLayout();
            var resultTop = list.TranslatePoint(new System.Windows.Point(),window).Y;
            pane.GetType().GetMethod("ShowNavigationStatus",flags).Invoke(pane,new object[] {null});
            window.UpdateLayout();
            Require(Math.Abs(resultTop-list.TranslatePoint(new System.Windows.Point(),window).Y) <= 0.5,
                "Changing navigation status moved the result rows during a click.");
            CheckHeaderOverlay(assembly,new WindowInteropHelper(window).Handle);
            var scroll=list.Template.FindName("PART_ScrollViewer",list) as ScrollViewer;
            if(scroll==null)
            {
                var border=(System.Windows.Controls.Decorator)System.Windows.Media.VisualTreeHelper.GetChild(list,0);
                scroll=(ScrollViewer)border.Child;
            }
            list.SelectedIndex=3;
            scroll.ScrollToVerticalOffset(380);Drain();list.UpdateLayout();
            Func<ListBoxItem,double> y=row=>row.TranslatePoint(new System.Windows.Point(),list).Y;
            var containers = list.Items.Cast<SearchCard>().Select(c => list.ItemContainerGenerator.ContainerFromItem(c)).OfType<ListBoxItem>().ToArray();
            Require(containers.Length > 0 && containers.Length < list.Items.Count, "Offscreen results eagerly realized containers.");
            var top=containers.First(row=>row.IsVisible && row.ActualHeight>0 &&
                System.Windows.Media.VisualTreeHelper.GetParent(row)!=null && y(row)+row.ActualHeight>0 && y(row)<list.ActualHeight);
            var listPoint = top.TranslatePoint(new System.Windows.Point(top.ActualWidth - 8,
                Math.Min(top.ActualHeight - 2,Math.Max(3,4-y(top)))),list);
            Require(ReferenceEquals(top.Content,type.GetMethod("CardAt",flags).Invoke(pane,new object[] {listPoint})),
                "The whitespace at the edge of a result card did not resolve to that card.");
            string topId=((SearchCard)top.Content).EntryId;
            double original=y(top);
            string selected=((SearchCard)list.SelectedItem).EntryId;
            type.GetMethod("DeactivatePane",flags).Invoke(pane,null);
            client.prepended=4;
            type.GetMethod("ActivatePane",flags).Invoke(pane,null);Drain();
            type.GetMethod("More",flags).Invoke(pane,null);Drain();
            var recovered=(ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(list.Items.Cast<SearchCard>().Single(card=>card.EntryId==topId));
            if(Math.Abs(original-y(recovered))>2 || ((SearchCard)list.SelectedItem).EntryId!=selected)return 13;
            string neighbor=((SearchCard)list.Items[list.SelectedIndex+1]).EntryId;
            index.GetType().GetMethod("Revoke",flags).Invoke(index,new object[]{"bench",new[]{selected}});
            if(((SearchCard)list.SelectedItem).EntryId!=neighbor)return 14;
            Console.WriteLine("PASS visible-card pixel anchor, independent selection and revoked-neighbor fallback");
            Require(located.Count==0 && opened.Count==0, "Pagination, anchor restoration or revocation initiated a card click.");
            CheckCardNavigation(pane,list,located,opened);
            CheckNavigationCancellation(assembly);
            CheckNavigationRecovery(assembly);
            CheckSyncProgress(pane,index,list,scroll,input);
            client.CheckIme(pane,input,(HwndSource)System.Windows.PresentationSource.FromVisual(input));
            client.CheckAdaptiveDebounce(pane,input);
            CheckFrameDuringSync(pane,index);
        }
        finally {window.Close();Run(pane,"Dispose");Run(index,"Dispose");}
        Console.WriteLine("PASS replay selection and revocation during first response");
        Console.WriteLine("PASS focus retention and date sorting");
        Console.WriteLine("PASS staged WPF four filter mapping, manual override and clear");
        CheckFolderScope(assembly,args[1]);
        CheckSearchProgress(assembly);
        CheckBoundedPaging(assembly);
        CheckRecycledCard();
        CheckSyncErrors(assembly,args[1]);
        CheckLostClearReply(assembly);
        CheckViewportClosedLoop(assembly);
        CheckRealContentScrollLoop(assembly);
        CheckColdPreviewProbe(assembly);
        CheckCentralFilter(assembly);
        CheckCentralImportDatePruning(assembly);
        CheckViewFilterRecovery(assembly,args[1]);
        CheckCentralImportTelemetry(assembly);
        CheckNavigationTelemetry(assembly);
        var format=assembly.GetType("OLS.AddIn.InputFocusCoordinator",true)
            .GetMethod("FormatSample",BindingFlags.Static|BindingFlags.NonPublic);
        string focusLine=(string)format.Invoke(null,new object[]{42L,"key",0,7L,true,true,true,true,0,40.125});
        Require(focusLine.EndsWith("\"lastSyncSliceMs\":40.125}",StringComparison.Ordinal),
            "focus diagnostic must end with a JSON number on .NET Framework");
        Console.WriteLine("PASS .NET Framework focus diagnostic JSON");
        return 0;
    }
}
