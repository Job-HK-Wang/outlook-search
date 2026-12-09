using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Forms.Integration;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using OLS.Core;
using OLS.Protocol;
using OLS.Storage;

namespace OLS.AddIn
{
    public sealed class CardHit { public int Field,Start,Length; }
    public sealed class SearchCard : System.ComponentModel.INotifyPropertyChanged
    {
        public string StoreId,EntryId,Subject,Snippet,Reason,SenderDisplayName,SenderSmtp,FolderPath;
        public long ReceivedUtc;
        public int SnippetStart,SnippetField;
        public CardHit[] Highlights;
        public string[] AttachmentNames;
        private bool locationPending;
        public bool LocationPending
        {
            get => locationPending;
            set
            {
                if (locationPending == value) return;
                locationPending = value;
                PropertyChanged?.Invoke(this,new System.ComponentModel.PropertyChangedEventArgs(nameof(LocationPending)));
            }
        }
        public event System.ComponentModel.PropertyChangedEventHandler PropertyChanged;
    }
    public sealed class SearchPage
    {
        public SearchCard[] Items;
        public bool HasMore;
        public double? WorkerMs, SqlMs;
    }
    public sealed class SearchCardPresenter : Decorator
    {
        private readonly TextBlock date = new TextBlock { Margin=new Thickness(6,0,0,0), Foreground=SystemColors.GrayTextBrush };
        private readonly TextBlock subject = new TextBlock { TextWrapping=TextWrapping.Wrap };
        private readonly TextBlock metadata = new TextBlock { Foreground=SystemColors.GrayTextBrush, TextTrimming=TextTrimming.CharacterEllipsis };
        private readonly TextBlock snippet = new TextBlock { TextWrapping=TextWrapping.Wrap };
        private readonly TextBlock attachments = new TextBlock { TextWrapping=TextWrapping.Wrap, Visibility=Visibility.Collapsed };
        private SearchCard displayed;

        public SearchCardPresenter()
        {
            var stack = new StackPanel { Background=Brushes.Transparent, Margin=new Thickness(2,3,2,5) };
            var heading = new DockPanel();
            DockPanel.SetDock(date, Dock.Right);
            heading.Children.Add(date);
            heading.Children.Add(subject);
            stack.Children.Add(heading);
            stack.Children.Add(metadata);
            stack.Children.Add(snippet);
            stack.Children.Add(attachments);
            Child = stack;
            DataContextChanged += (_, args) => SetCard(args.NewValue as SearchCard);
        }

        private void SetCard(SearchCard card)
        {
            if (displayed != null) displayed.PropertyChanged -= CardChanged;
            displayed = card;
            if (displayed != null) displayed.PropertyChanged += CardChanged;
            date.Text = card == null ? "" : DateTimeOffset.FromUnixTimeSeconds(card.ReceivedUtc)
                .ToLocalTime().ToString("yyyy/MM/dd HH:mm", System.Globalization.CultureInfo.InvariantCulture);
            DrawLocation();
            metadata.ToolTip = card?.Reason;
            Highlight(subject, card?.Subject, card?.Highlights, 0, 0);
            Highlight(snippet, card?.Snippet, card?.Highlights, card?.SnippetField ?? 0, card?.SnippetStart ?? 0);
            bool hasAttachments = card?.AttachmentNames?.Length > 0;
            attachments.Text = hasAttachments ? "📎 " + string.Join(" · ", card.AttachmentNames) : "";
            attachments.Visibility = hasAttachments ? Visibility.Visible : Visibility.Collapsed;
        }

        private void CardChanged(object sender,System.ComponentModel.PropertyChangedEventArgs args)
        {
            if (args.PropertyName == nameof(SearchCard.LocationPending)) DrawLocation();
        }

        private void DrawLocation()
        {
            var card = displayed;
            metadata.Text = card == null ? "" : (string.IsNullOrEmpty(card.SenderDisplayName) ? card.SenderSmtp : card.SenderDisplayName)
                + " · " + card.FolderPath + (card.LocationPending ? " · 位置待確認" : "");
        }

        private static void Highlight(TextBlock block, string text, CardHit[] hits, int field, int start)
        {
            block.Inlines.Clear();
            text = text ?? "";
            int offset = 0;
            if (hits?.Length > 0)
            {
                foreach (var hit in hits.Where(h => h.Field == field).OrderBy(h => h.Start))
                {
                    int left = Math.Max(offset, hit.Start - start), right = Math.Min(text.Length, hit.Start + hit.Length - start);
                    if (right <= left) continue;
                    if (left > offset) block.Inlines.Add(new Run(text.Substring(offset, left - offset)));
                    block.Inlines.Add(new Run(text.Substring(left, right - left))
                    {
                        Background = Brushes.LemonChiffon, Foreground = Brushes.Black, FontWeight = FontWeights.Bold
                    });
                    offset = right;
                }
            }
            if (offset == 0) block.Text = text;
            else if (offset < text.Length) block.Inlines.Add(new Run(text.Substring(offset)));
        }
    }

    internal sealed class SearchPane : UserControl, IDisposable
    {
        private readonly IMailSearchClient client;
        private readonly OutlookIndex index;
        private readonly Action<SearchCard> open;
        private readonly StackPanel nativeViewActions = new StackPanel();
        private readonly TextBlock navigationStatus = new TextBlock
        {
            MinHeight = 19, TextWrapping = TextWrapping.NoWrap,
            TextTrimming = TextTrimming.CharacterEllipsis, Visibility = Visibility.Hidden
        };
        private readonly Button clearNativeFilter = new Button { Content = "清除篩選", Visibility = Visibility.Collapsed };
        private readonly Button restoreNativeFilter = new Button { Content = "還原篩選", Visibility = Visibility.Collapsed };
        private readonly Button applyCentralFilter = new Button
        {
            Content = "導入中央篩選", ToolTip = "將目前搜尋條件套用到此 Outlook 資料夾。"
        };
        private readonly Button restoreCentralFilter = new Button { Content = "還原清單", IsEnabled = false };
        private readonly TextBlock centralFilterStatus = new TextBlock
        {
            MinHeight = 19, TextWrapping = TextWrapping.NoWrap,
            TextTrimming = TextTrimming.CharacterEllipsis, Visibility = Visibility.Hidden
        };
        private Action<SearchCard, long> locate;
        private Action cancelLocation;
        private Action restoreCentralForNewSearch;
        private bool centralManualFilter, centralCriteriaChanged;
        private string centralFilterMessage, centralFilterCountFallback;
        internal FolderTarget ExplorerFolder => currentFolder;
        internal bool CentralScopeUsesCurrentFolder => scopeMode == FolderScopeMode.CurrentFolder;
        private TextComposition keywordComposition, clearedKeywordComposition;
        private DispatcherOperation pendingLocation;
        private SearchCard pressedRow;
        private string lastAcceptedClick;
        private int pressedClickCount;
        private static readonly FontFamily PaneFont = new FontFamily("Segoe UI, Microsoft JhengHei UI");
        private static readonly Brush SearchButtonBrush = CreateSearchBrush();
        private static Brush CreateSearchBrush()
        {
            var brush = new SolidColorBrush(Color.FromRgb(0,103,184));
            brush.Freeze();
            return brush;
        }
        private Point pressedAt;
        private readonly TextBox input=new TextBox {FontSize=16,Margin=new Thickness(0,4,0,4)};
        private readonly Button clearSearchInput = new Button
        {
            Content = "×", ToolTip = "清除搜尋輸入", Width = 26, Margin = new Thickness(1, 4, 2, 4),
            FontSize = 17, Padding = new Thickness(0), Visibility = Visibility.Hidden
        };
        private readonly CheckBox quoted=new CheckBox {Content="包含歷史引文"};
        private readonly StackPanel sources=new StackPanel();
        private readonly WrapPanel chips=new WrapPanel();
        private ContextMenu peopleMenu;
        private readonly TextBlock status=new TextBlock {TextWrapping=TextWrapping.Wrap};
        private readonly ListBox list=new ListBox {HorizontalContentAlignment=HorizontalAlignment.Stretch};
        private readonly Dictionary<string,HashSet<string>> chosen=new Dictionary<string,HashSet<string>>();
        private CancellationTokenSource pending;
        private CancellationTokenSource pageLoad;
        private IDisposable searchProgress, pageProgress;
        private string cursor;
        private static long sequenceClock;
        private long sequence;
        private MailSearchRequest lastRequest;
        private bool refreshNeeded=true;
        private Anchors backgroundAnchor;
        private string[] previousSources=Array.Empty<string>();
        private readonly ComboBox sort=new ComboBox {MinWidth=98,SelectedIndex=-1};
        private readonly ComboBoxItem relevance=new ComboBoxItem {Content="文字相關性",IsEnabled=false};
        private bool active,renderingSources,hasMore,literal;
        private const int MaximumReplayRows=5000;
        private const int SettledEditDelayMs=80, BurstEditDelayMs=125;
        private long generation,criteriaVersion,lastInputTick,lastEditTick;
        private int lastDebounceMs;
        private bool lastInputIme;
        private volatile bool disposed;
        private InputFocusCoordinator focus;
        private readonly ImeCompositionTracker inputComposition,subjectComposition,filenameComposition;
        private readonly CheckBox attached=new CheckBox {Content="有附件",VerticalAlignment=VerticalAlignment.Center};
        private readonly ComboBox range=new ComboBox {ItemsSource=new[]{"不限","今天","近 7 天","近 30 天","上個月","自訂"},SelectedIndex=0,MinWidth=90};
        private readonly DatePicker first=new DatePicker(), last=new DatePicker();
        private readonly StackPanel custom=new StackPanel();
        private readonly TextBlock dateError=new TextBlock {Foreground=Brushes.Firebrick};
        private readonly TextBlock syncStatus=new TextBlock {TextWrapping=TextWrapping.Wrap};
        private readonly SyncProgressStrip syncProgressPanel;
        private readonly PersonFilterBox senderBox,receiverBox,copyBox;
        private readonly TextBox subject=new TextBox(),filename=new TextBox();
        private readonly ComboBox scope=new ComboBox {MinWidth=80};
        private readonly CheckBox includeSubfolders=new CheckBox {Content="包含子資料夾",Margin=new Thickness(8,0,0,0),
            VerticalAlignment=VerticalAlignment.Center,Visibility=Visibility.Collapsed,IsChecked=false};
        private static readonly object PickFolderOption=new object();
        private FolderScopeMode scopeMode;
        private string singleStore;
        private FolderTarget currentFolder,pickedFolder;
        private Func<FolderTarget> pickFolder;
        private Action<FolderTarget> watchFolder;
        private FolderScopePreferences scopePreferences;
        private Func<string, string, FolderTarget> resolveSavedFolder;
        private readonly TextBlock scopeNotice = new TextBlock { TextWrapping = TextWrapping.Wrap, Visibility = Visibility.Collapsed };
        private bool choosingFolder,renderingScope,folderUpdating;
        private bool IsFolderScope=>scopeMode==FolderScopeMode.CurrentFolder || scopeMode==FolderScopeMode.PickedFolder;
        private FolderTarget ScopedFolder=>scopeMode==FolderScopeMode.CurrentFolder?currentFolder:
            scopeMode==FolderScopeMode.PickedFolder?pickedFolder:null;
        private string[] SearchStores
        {
            get
            {
                if(IsFolderScope && FolderScopeIssue()!=null)return Array.Empty<string>();
                string store=IsFolderScope?ScopedFolder.StoreId:singleStore;
                var stores = index.SearchableStores;
                return scopeMode==FolderScopeMode.AllSelected?stores:stores.Where(id=>id==store).ToArray();
            }
        }
        private readonly HashSet<string> manual=new HashSet<string>();
        private readonly Button selectSources=new Button {Content="選擇信箱與 PST"};
        private bool reflecting;
        internal SearchPane(IMailSearchClient client,OutlookIndex index,Action<SearchCard> open,Action probe)
        {
            this.client=client;this.index=index;this.open=open;
            IsVisibleChanged += (_, __) => index.SetPolicyExposure(this, IsVisible);
            FontFamily=PaneFont;FontSize=13;
            var root=new DockPanel {Margin=new Thickness(6)};
            var toolbar=new StackPanel();
            DockPanel.SetDock(toolbar,Dock.Top);root.Children.Add(toolbar);
            nativeViewActions.Visibility = Visibility.Collapsed;
            toolbar.Children.Add(nativeViewActions);
            var header=new DockPanel();
            var settings=new System.Windows.Controls.Primitives.ToggleButton {Content="設定",Margin=new Thickness(6,4,0,4),Padding=new Thickness(6,0,6,0)};
            var filtersToggle=new System.Windows.Controls.Primitives.ToggleButton {Content="☷",ToolTip="顯示或收合搜尋條件",IsChecked=true,FontSize=18,Width=34,Background=Brushes.Transparent,BorderThickness=new Thickness(0)};
            DockPanel.SetDock(filtersToggle,Dock.Right);header.Children.Add(filtersToggle);
            var lens=new TextBlock {Text="⌕",FontSize=23,VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(5,0,4,0)};
            DockPanel.SetDock(lens,Dock.Left);header.Children.Add(lens);
            input.BorderThickness=new Thickness(0);input.Padding=new Thickness(2);
            var searchField=new Grid();
            searchField.ColumnDefinitions.Add(new ColumnDefinition());
            searchField.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            searchField.Children.Add(input);
            var hint=new TextBlock {Text="搜尋關鍵字或型號",Foreground=SystemColors.GrayTextBrush,Margin=new Thickness(5,5,0,5),IsHitTestVisible=false};
            searchField.Children.Add(hint);
            Grid.SetColumn(clearSearchInput, 1);
            searchField.Children.Add(clearSearchInput);
            clearSearchInput.Click += (_, __) => ClearSearchInput();
            input.TextChanged += (_, __) =>
            {
                bool empty = input.Text.Length == 0;
                hint.Visibility = empty ? Visibility.Visible : Visibility.Hidden;
                clearSearchInput.Visibility = empty ? Visibility.Hidden : Visibility.Visible;
            };
            System.Windows.Automation.AutomationProperties.SetAutomationId(input,"OlsSearchInput");
            header.Children.Add(searchField);toolbar.Children.Add(new Border {Child=header,BorderBrush=SystemColors.WindowFrameBrush,BorderThickness=new Thickness(1)});
            var fields=new StackPanel {Margin=new Thickness(9,6,9,7)};
            var scroller=new ScrollViewer {Content=fields,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled};
            var surface=new Border {Child=scroller,CornerRadius=new CornerRadius(4),BorderBrush=SystemColors.ActiveBorderBrush,BorderThickness=new Thickness(1),Background=SystemColors.WindowBrush};
            toolbar.Children.Add(surface);
            SizeChanged+=(_,__)=>scroller.MaxHeight=Math.Max(120,ActualHeight*0.66);
            filtersToggle.Checked+=(_,__)=>surface.Visibility=Visibility.Visible;
            filtersToggle.Unchecked+=(_,__)=>surface.Visibility=Visibility.Collapsed;
            var sourcePanel=new StackPanel {Visibility=Visibility.Collapsed};

            settings.Checked+=(_,__)=>sourcePanel.Visibility=Visibility.Visible;
            settings.Unchecked+=(_,__)=>sourcePanel.Visibility=Visibility.Collapsed;
            sourcePanel.Children.Add(new TextBlock {Text="信箱與 PST",FontWeight=FontWeights.SemiBold});
            selectSources.Click+=(_,__)=>{filtersToggle.IsChecked=true;settings.IsChecked=true;};
            sourcePanel.Children.Add(sources);
            var sync=new Button {Content="立即同步"};sync.Click+=(_,__)=>index.Start();sourcePanel.Children.Add(sync);
            foreach(bool rebuild in new[]{false,true})
            {
                var button=new Button {Content=rebuild?"重建所選索引":"清除所選索引",IsEnabled=!index.Synthetic};
                button.Click+=async (_,__)=>{
                    if(index.Active.Length==0 || index.Stopped)return;
                    if(MessageBox.Show("確定清除所選來源的本機索引"+(rebuild?"並重新同步？":"並取消勾選？"),"OLS",MessageBoxButton.YesNo)!=MessageBoxResult.Yes)return;
                    try {InvalidateSearch();await index.Maintain(rebuild);}catch(Exception ex){index.Failure(ex);}
                };
                sourcePanel.Children.Add(button);
            }
            sourcePanel.Children.Add(quoted);sourcePanel.Children.Add(syncStatus);
            var probeButton=new Button {Content="測試收件匣最新 500 封",IsEnabled=!index.Synthetic};
            probeButton.Click+=(_,__)=>probe();sourcePanel.Children.Add(probeButton);
            DockPanel Row(string label,FrameworkElement field,Control target=null)
            {
                var row=new DockPanel {Margin=new Thickness(0,3,0,3)};
                var caption=new Label {Content=label,Target=target??field,Width=77,Padding=new Thickness(0,4,0,0)};
                DockPanel.SetDock(caption,Dock.Left);row.Children.Add(caption);row.Children.Add(field);fields.Children.Add(row);
                return row;
            }
            void Watermark(TextBox box,string label)
            {
                box.Padding=new Thickness(5,3,5,3);box.ToolTip=label;
                System.Windows.Automation.AutomationProperties.SetName(box,label);
            }
            var scopeRow=new DockPanel();
            DockPanel.SetDock(includeSubfolders,Dock.Right);scopeRow.Children.Add(includeSubfolders);scopeRow.Children.Add(scope);
            Row("內容搜尋",scopeRow,scope);
            fields.Children.Add(scopeNotice);
            Task<MailPerson[]> Resolve(string term,CancellationToken token)=>ResolvePeople(term,token);
            senderBox=new PersonFilterBox("寄件者",Resolve,index.Failure,CompositionStarted,CompositionCanceled);
            receiverBox=new PersonFilterBox("收件者",Resolve,index.Failure,CompositionStarted,CompositionCanceled);
            copyBox=new PersonFilterBox("副本",Resolve,index.Failure,CompositionStarted,CompositionCanceled);
            Row("寄件者",senderBox);Row("收件者",receiverBox);Row("副本",copyBox);
            senderBox.Edited+=(tick,kind)=>ManualChange("from",tick,kind);
            receiverBox.Edited+=(tick,kind)=>ManualChange("to",tick,kind);
            copyBox.Edited+=(tick,kind)=>ManualChange("cc",tick,kind);
            Watermark(subject,"主旨關鍵字");Row("主旨",subject);
            subjectComposition=new ImeCompositionTracker(subject,(tick,kind)=>ManualChange("subject",tick,kind),CompositionStarted,CompositionCanceled);
            Row("日期",range);
            var dates=new Grid();
            dates.ColumnDefinitions.Add(new ColumnDefinition());dates.ColumnDefinitions.Add(new ColumnDefinition());
            first.ToolTip="開始日期";last.ToolTip="結束日期";first.Margin=new Thickness(0,0,3,0);last.Margin=new Thickness(3,0,0,0);
            dates.Children.Add(first);Grid.SetColumn(last,1);dates.Children.Add(last);
            custom.Children.Add(dates);custom.Children.Add(dateError);Row("",custom);
            range.SelectionChanged+=(_,__)=>{
                if(!reflecting && range.SelectedIndex!=5)
                {
                    DateRangeFilter.TryGetBounds((ReceivedRange)range.SelectedIndex,DateTimeOffset.Now,TimeZoneInfo.Local,null,null,out var a,out var b);
                    reflecting=true;
                    try{first.SelectedDate=a.HasValue?(DateTime?)DateTimeOffset.FromUnixTimeSeconds(a.Value).LocalDateTime.Date:null;
                        last.SelectedDate=b.HasValue?(DateTime?)DateTimeOffset.FromUnixTimeSeconds(b.Value-1).LocalDateTime.Date:null;}
                    finally{reflecting=false;}
                }
                ManualChange("date");
            };
            void DateEdited(){if(!reflecting){reflecting=true;try{range.SelectedIndex=5;}finally{reflecting=false;}ManualChange("date");}}
            first.SelectedDateChanged+=(_,__)=>DateEdited();last.SelectedDateChanged+=(_,__)=>DateEdited();
            attached.Content="只顯示有附件的郵件";Row("有附件",attached);
            attached.Checked+=(_,__)=>ManualChange("has_attachment");attached.Unchecked+=(_,__)=>ManualChange("has_attachment");
            Row("附件關鍵字",filename);Watermark(filename,"附件檔名或副檔名");
            filenameComposition=new ImeCompositionTracker(filename,(tick,kind)=>ManualChange("attachment",tick,kind),CompositionStarted,CompositionCanceled);
            fields.Children.Add(chips);
            var actions=new WrapPanel {Margin=new Thickness(0,8,0,2)};
            settings.Content="更多設定";settings.Margin=new Thickness(0,0,7,2);actions.Children.Add(settings);
            var search=new Button {Content="搜尋",Padding=new Thickness(19,3,19,3),Foreground=Brushes.White,Background=SearchButtonBrush,Margin=new Thickness(0,0,7,2)};
            search.Click+=(_,__)=>{FocusInput();Schedule();};actions.Children.Add(search);
            var clear=new Button {Content="清除篩選條件",Padding=new Thickness(7,3,7,3)};
            clear.Click+=(_,__)=>ClearFilters();actions.Children.Add(clear);
            fields.Children.Add(actions);fields.Children.Add(sourcePanel);
            toolbar.Children.Add(selectSources);
            syncProgressPanel = new SyncProgressStrip(index);
            toolbar.Children.Add(syncProgressPanel);
            var resultBar=new DockPanel();
            sort.Items.Add("最新在前");sort.Items.Add("最舊在前");sort.Items.Add(relevance);sort.SelectedIndex=0;
            Id(sort,"OlsSortOrder");DockPanel.SetDock(sort,Dock.Right);resultBar.Children.Add(sort);resultBar.Children.Add(status);
            toolbar.Children.Add(resultBar);
            sort.SelectionChanged+=(_,__)=>{if(!reflecting){NoteUserActivity();Schedule();}};
            var rowStyle = new Style(typeof(ListBoxItem));
            rowStyle.Setters.Add(new Setter(Control.BackgroundProperty,Brushes.Transparent));
            list.ItemContainerStyle = rowStyle;
            list.ItemTemplate = new DataTemplate(typeof(SearchCard))
            {
                VisualTree = new FrameworkElementFactory(typeof(SearchCardPresenter))
            };
            list.AddHandler(PreviewMouseLeftButtonDownEvent, new MouseButtonEventHandler(ResultPressed), true);
            list.AddHandler(PreviewMouseLeftButtonUpEvent, new MouseButtonEventHandler(ResultReleased), true);
            list.PreviewMouseWheel+=async (_,e)=>{
                NoteUserActivity();
                if(e.Delta<0)await MoreAtBottom();
            };
            list.PreviewKeyDown+=async (_,e)=>{
                if(e.Key==System.Windows.Input.Key.PageDown)await MoreAtBottom();
            };
            VirtualizingPanel.SetScrollUnit(list,ScrollUnit.Pixel);
            scope.SelectionChanged+=(_,__)=>OnScopeSelected();
            RoutedEventHandler subfoldersChanged=(_,__)=>{
                if(!renderingScope && !reflecting && IsFolderScope)
                {
                    NoteUserActivity();
                    RememberFolderScope();
                    RefreshScope(userSearch:true);
                }
            };
            includeSubfolders.Checked+=subfoldersChanged;
            includeSubfolders.Unchecked+=subfoldersChanged;
            ScrollViewer.SetHorizontalScrollBarVisibility(list,ScrollBarVisibility.Disabled);
            VirtualizingStackPanel.SetIsVirtualizing(list,true);
            VirtualizingStackPanel.SetVirtualizationMode(list,VirtualizationMode.Recycling);
            root.Children.Add(list);Content=root;
            void Id(DependencyObject element,string id)=>System.Windows.Automation.AutomationProperties.SetAutomationId(element,id);
            Id(scope,"OlsSearchScope");Id(includeSubfolders,"OlsIncludeSubfolders");Id(subject,"OlsSubject");Id(filename,"OlsAttachmentName");Id(settings,"OlsSettings");Id(attached,"OlsHasAttachment");Id(range,"OlsReceivedRange");
            Id(first,"OlsStartDate");Id(last,"OlsEndDate");Id(clear,"OlsClearFilters");Id(list,"OlsResults");
            Id(dateError,"OlsDateError");Id(status,"OlsSearchStatus");Id(probeButton,"OlsProbe500");
            Id(applyCentralFilter, "OlsApplyViewFilter");
            Id(restoreCentralFilter, "OlsRestoreViewFilter");
            Id(clearSearchInput, "OlsClearSearchInput");
            System.Windows.Automation.AutomationProperties.SetName(clearSearchInput, "清除搜尋輸入");
            Id(centralFilterStatus, "OlsCentralFilterStatus");
            index.ManualMailChanged+=OnManualMailChanged;
            index.Revoked+=Revoke;index.FolderRowsRevoked+=RevokeFolderRows;
            index.ProtectionPolicyChanged += ProtectionPolicyChanged;
            index.LocationStatusChanged+=LocationStatusChanged;
            index.Changed+=SourcesChanged;index.CountsChanged+=DrawSources;index.Status+=ShowStatus;
            syncStatus.Text=index.CurrentStatus;
            inputComposition=new ImeCompositionTracker(input,(tick,kind)=>{
                if(reflecting || disposed)return;
                literal=false;chosen.Clear();ScheduleEdit(tick,kind);
            },CompositionStarted,CompositionCanceled);
            TextCompositionManager.AddPreviewTextInputStartHandler(input, KeywordCompositionStarted);
            TextCompositionManager.AddPreviewTextInputUpdateHandler(input, IgnoreClearedKeywordComposition);
            TextCompositionManager.AddPreviewTextInputHandler(input, KeywordCompositionCommitted);
            RoutedEventHandler quotedChanged=(_,__)=>{if(!reflecting){NoteUserActivity();Schedule(userSearch:true);}};
            quoted.Checked+=quotedChanged;quoted.Unchecked+=quotedChanged;
            list.AddHandler(ScrollViewer.ScrollChangedEvent,new ScrollChangedEventHandler(async (_,e)=>{
                if(e.VerticalChange>0 && e.VerticalOffset+e.ViewportHeight>=e.ExtentHeight-2)
                    await More();
            }));
            SourcesChanged();
        }
        private void OnPaneUi(Action action)
        {
            if(disposed)return;
            if(Dispatcher.CheckAccess()) { action(); return; }
            Dispatcher.BeginInvoke(new Action(()=>{if(!disposed)action();}));
        }
        private void ShowStatus(string msg) => OnPaneUi(()=>
        {
            syncStatus.Text=msg;
            if(index.Stopped)SetSearchStatus(msg);
        });
        internal void BindFolderScope(FolderTarget current,Func<FolderTarget> pick,Action<FolderTarget> watch)
        {
            currentFolder=current;
            pickFolder=pick;
            watchFolder=watch;
            scopeMode=FolderScopeMode.CurrentFolder;
            RestoreFolderScope();
            DrawScopeOptions();
            WatchScopedFolder();
        }

        internal void BindFolderScopePreferences(string profileDirectory, Func<string, string, FolderTarget> resolveFolder)
        {
            scopePreferences = new FolderScopePreferences(profileDirectory);
            resolveSavedFolder = resolveFolder;
        }

        private void RestoreFolderScope()
        {
            var saved = scopePreferences?.Read();
            if (saved == null) return;

            if (saved.Mode == FolderScopeMode.SingleStore && !index.Active.Contains(saved.StoreId))
            {
                ResetUnavailableScope();
                return;
            }
            if (saved.Mode == FolderScopeMode.PickedFolder)
            {
                if (index.Active.Contains(saved.StoreId))
                    pickedFolder = resolveSavedFolder?.Invoke(saved.StoreId, saved.FolderEntryId);
                if (TargetIssue(pickedFolder) != null)
                {
                    ResetUnavailableScope();
                    return;
                }
            }

            scopeMode = saved.Mode;
            singleStore = scopeMode == FolderScopeMode.SingleStore ? saved.StoreId : null;
            var previous = renderingScope;
            renderingScope = true;
            try { includeSubfolders.IsChecked = IsFolderScope && saved.IncludeSubfolders; }
            finally { renderingScope = previous; }
        }

        private void RememberFolderScope()
        {
            if (index.Stopped) return;
            string store = scopeMode == FolderScopeMode.SingleStore ? singleStore : null;
            string entry = null;
            if (scopeMode == FolderScopeMode.PickedFolder)
            {
                store = pickedFolder?.StoreId;
                entry = pickedFolder?.FolderEntryId;
            }
            scopePreferences?.Write(new FolderScopeSelection(scopeMode, store, entry, IsFolderScope && includeSubfolders.IsChecked == true));
        }

        private void ResetUnavailableScope()
        {
            scopeMode = FolderScopeMode.CurrentFolder;
            singleStore = null;
            pickedFolder = null;
            folderUpdating = false;
            var previous = renderingScope;
            renderingScope = true;
            try { includeSubfolders.IsChecked = false; }
            finally { renderingScope = previous; }
            scopeNotice.Text = "原搜尋範圍已無法使用，已切回目前資料夾。";
            scopeNotice.Visibility = Visibility.Visible;
            RememberFolderScope();
        }
        internal void OnExplorerFolderSwitched(FolderTarget current) => OnPaneUi(()=>
        {
            bool changed=!FolderTarget.SameSearch(currentFolder,current);
            currentFolder=current;
            if(scopeMode!=FolderScopeMode.CurrentFolder || !changed)return;
            folderUpdating=false;
            DrawScopeOptions();
            WatchScopedFolder();
            RefreshScope();
        });
        internal void OnWatchedFolderChanged(FolderTarget previous,FolderTarget current,bool updating) => OnPaneUi(()=>
        {
            if(previous==null || !previous.MatchesIdentity(ScopedFolder))return;
            bool changed=!FolderTarget.SameSearch(ScopedFolder,current) || folderUpdating!=updating;
            if(previous.MatchesIdentity(currentFolder))currentFolder=current;
            if(scopeMode==FolderScopeMode.PickedFolder)
            {
                if (current == null)
                {
                    ResetUnavailableScope();
                    DrawScopeOptions();
                    WatchScopedFolder();
                    RefreshScope();
                    return;
                }
                pickedFolder=current;
            }
            if(!changed)return;
            folderUpdating=updating;
            DrawScopeOptions();
            RefreshScope();
        });
        private string TargetIssue(FolderTarget target)
        {
            if(target==null)return "目前無法取得郵件資料夾";
            if(!index.Sources.Any(source=>source.Id==target.StoreId))
                return target.IsPst?"PST 已卸載，請重新選擇搜尋範圍":"信箱來源無法使用，請重新選擇搜尋範圍";
            if(!index.Active.Contains(target.StoreId))return "來源未勾選，請重新選擇搜尋範圍";
            if(target.IsExcluded)return "這個資料夾已排除於索引，請重新選擇搜尋範圍";
            if(!target.IsMailFolder || string.IsNullOrEmpty(target.FolderPath) || string.IsNullOrEmpty(target.FolderEntryId))
                return "這個位置不是郵件資料夾，請重新選擇搜尋範圍";
            return null;
        }
        private string FolderScopeIssue()
        {
            if (ScopedFolder != null && index.StoreClearPending(ScopedFolder.StoreId)) return OutlookIndex.StoreClearPendingMessage;
            return TargetIssue(ScopedFolder) ??
                (folderUpdating || index.PendingFolderRelocation(ScopedFolder)!=null?"正在更新資料夾範圍":null);
        }
        private void WatchScopedFolder()
        {
            var target=ScopedFolder;
            watchFolder?.Invoke(target!=null && index.Active.Contains(target.StoreId)?target:null);
        }
        private void DismissPeople()
        {
            senderBox.Dismiss();receiverBox.Dismiss();copyBox.Dismiss();
            if(peopleMenu!=null)peopleMenu.IsOpen=false;
            peopleMenu=null;
        }
        private async Task<MailPerson[]> ResolvePeople(string term,CancellationToken token)
        {
            if(disposed || index.Stopped || !await index.RefreshProtectionPolicyAsync() || token.IsCancellationRequested)
                return Array.Empty<MailPerson>();
            var stores=index.PeopleStores(SearchStores);
            if (stores.Length == 0 || token.IsCancellationRequested) return Array.Empty<MailPerson>();
            NoteUserActivity();
            long epoch = index.RevocationEpoch;
            var rows = await client.CallAsync<PaneArgs,MailPerson[]>("ResolvePeople",new PaneArgs {Fragment=term,StoreIds=stores},token);
            if (!await index.RefreshProtectionPolicyAsync()) return Array.Empty<MailPerson>();
            return !disposed && epoch == index.RevocationEpoch && !token.IsCancellationRequested &&
                index.ProtectionPolicyStillCurrent() ? rows : Array.Empty<MailPerson>();
        }
        private void RefreshScope(bool userSearch = false)
        {
            DismissPeople();
            Schedule(userSearch:userSearch);
        }
        private void OnScopeSelected()
        {
            if(renderingScope || reflecting || choosingFolder || disposed || index.Stopped ||
                !(scope.SelectedItem is ComboBoxItem option))return;
            NoteUserActivity();
            if(ReferenceEquals(option.Tag,PickFolderOption))
            {
                ChooseFolder();
                return;
            }

            var previous=ScopedFolder;
            string previousIssue=IsFolderScope?FolderScopeIssue():null;
            if(option.Tag is string store)
            {
                scopeMode=FolderScopeMode.SingleStore;
                singleStore=store;
            }
            else scopeMode=(FolderScopeMode)option.Tag;
            scopeNotice.Visibility = Visibility.Collapsed;

            bool sameFolder=previous!=null && FolderTarget.SameSearch(previous,ScopedFolder) &&
                previousIssue==FolderScopeIssue();
            if(!sameFolder)folderUpdating=false;
            DrawScopeOptions();
            WatchScopedFolder();
            RememberFolderScope();
            if(!sameFolder)RefreshScope(userSearch:true);
        }
        private void ChooseFolder()
        {
            if(pickFolder==null)return;
            var anchor=CaptureAnchor();
            long epoch=index.RevocationEpoch,criteria=criteriaVersion;
            FolderTarget picked;
            choosingFolder=true;
            scope.IsDropDownOpen=false;
            try {picked=pickFolder();}
            catch(Exception error){index.Failure(error);picked=null;}
            finally {choosingFolder=false;}
            if(disposed || index.Stopped)return;

            string issue=picked==null?null:TargetIssue(picked);
            if(picked==null || issue!=null)
            {
                DrawScopeOptions();
                if(epoch==index.RevocationEpoch && criteria==criteriaVersion)RestoreAnchor(anchor);
                ResumePickerSearch(epoch,criteria);
                if(issue!=null)SetSearchStatus(issue);
                return;
            }

            var previous=ScopedFolder;
            bool sameIdentity=picked.MatchesIdentity(previous);
            bool sameSearch=sameIdentity && FolderTarget.SameSearch(previous,picked);
            scopeMode=FolderScopeMode.PickedFolder;
            pickedFolder=picked;
            scopeNotice.Visibility = Visibility.Collapsed;
            if(!sameIdentity)
            {
                folderUpdating=false;
                renderingScope=true;
                try {includeSubfolders.IsChecked=false;}
                finally {renderingScope=false;}
            }
            DrawScopeOptions();
            WatchScopedFolder();
            RememberFolderScope();
            if(!sameSearch)RefreshScope(userSearch:true);
            else
            {
                ResumePickerSearch(epoch,criteria);
                if(epoch==index.RevocationEpoch && criteria==criteriaVersion)RestoreAnchor(anchor);
            }
        }
        private void ResumePickerSearch(long epoch,long criteria)
        {
            if(refreshNeeded && (pending==null || pending.IsCancellationRequested) &&
                (criteria!=criteriaVersion || epoch!=index.RevocationEpoch))Schedule();
        }
        private void ManualChange(string kind,long? tick=null,SearchEditKind edit=SearchEditKind.Selection)
        {
            if(reflecting || disposed)return;
            manual.Add(kind);
            ScheduleEdit(tick??Stopwatch.GetTimestamp(),edit);
        }
        private void ClearFilters()
        {
            NoteUserActivity();
            string residual=literal?input.Text:NaturalQueryParser.Parse(input.Text,DateTimeOffset.Now,TimeZoneInfo.Local).Text;
            reflecting=true;
            try
            {
                inputComposition.Reset();subjectComposition.Reset();filenameComposition.Reset();
                manual.Clear();chosen.Clear();senderBox.Reset();receiverBox.Reset();copyBox.Reset();subject.Clear();filename.Clear();
                attached.IsChecked=false;range.SelectedIndex=0;first.SelectedDate=last.SelectedDate=null;
                input.Text=residual;literal=true;
            }
            finally{reflecting=false;}
            Schedule(userSearch:true);
        }

        private void ClearSearchInput()
        {
            if (disposed || (input.Text.Length == 0 && !inputComposition.DefersChanges)) return;
            NoteUserActivity();
            reflecting = true;
            try
            {
                if (keywordComposition != null) clearedKeywordComposition = keywordComposition;
                keywordComposition = null;
                inputComposition.Reset();
                input.Clear();
                chosen.Clear();
                literal = false;
                lastEditTick = 0;
            }
            finally { reflecting = false; }
            if (focus != null) focus.RequestFocus(input);
            else Keyboard.Focus(input);
            Schedule(userSearch:true);
        }

        private void KeywordCompositionStarted(object sender, TextCompositionEventArgs args)
        {
            keywordComposition = args.TextComposition;
            if (ReferenceEquals(clearedKeywordComposition, keywordComposition)) clearedKeywordComposition = null;
        }

        private void IgnoreClearedKeywordComposition(object sender, TextCompositionEventArgs args)
        {
            if (ReferenceEquals(clearedKeywordComposition, args.TextComposition)) args.Handled = true;
        }

        private void KeywordCompositionCommitted(object sender, TextCompositionEventArgs args)
        {
            if (ReferenceEquals(keywordComposition, args.TextComposition)) keywordComposition = null;
            if (!ReferenceEquals(clearedKeywordComposition, args.TextComposition)) return;
            clearedKeywordComposition = null;
            args.Handled = true;
        }
        private void SourcesChanged() => OnPaneUi(SourcesChangedCore);
        private void SourcesChangedCore()
        {
            var before=previousSources;
            previousSources=index.SearchableStores;
            DrawSources();
            if(index.Stopped)
            {
                DismissPeople();
                InvalidateSearch();SetSearchStatus("存取遭拒，搜尋已停止。");return;
            }
            bool unavailableScope = (scopeMode == FolderScopeMode.SingleStore && !index.Active.Contains(singleStore)) ||
                (scopeMode == FolderScopeMode.PickedFolder && !index.Active.Contains(pickedFolder?.StoreId));
            if (unavailableScope) ResetUnavailableScope();
            DrawScopeOptions();
            if (unavailableScope)
            {
                WatchScopedFolder();
                RefreshScope();
                return;
            }
            if(IsFolderScope)
            {
                if(!previousSources.SequenceEqual(before))WatchScopedFolder();
                if(FolderScopeIssue()!=null || !before.Contains(ScopedFolder.StoreId) || refreshNeeded)RefreshScope();
                else if(index.Probing)SuspendCursor();
                return;
            }
            if(index.Probing){SuspendCursor();return;}
            bool enlarged=previousSources.Except(before).Any();
            if(lastRequest==null || enlarged || refreshNeeded){Schedule();return;}
            // Narrow the saved query as well as the visible rows before replay.
            var stores=SearchStores;
            foreach(string removed in before.Except(previousSources))
            {
                Revoke(removed,null);
                DismissPeople();
            }
            lastRequest.StoreIds=stores;
            if(stores.Length==0)
            {
                InvalidateSearch();
                SetSearchStatus(index.Active.Any(index.StoreClearPending)?OutlookIndex.StoreClearPendingMessage:"請先勾選信箱或 PST");
            }
        }
        private void DrawScopeOptions()
        {
            renderingScope=true;
            try
            {
                var enabled=index.Active;
                scope.Items.Clear();
                ComboBoxItem Add(string label,object tag)
                {
                    var item=new ComboBoxItem {Content=label,Tag=tag};
                    scope.Items.Add(item);
                    return item;
                }
                var selected=Add(enabled.Length==1?"目前已選信箱":"所有已選來源",FolderScopeMode.AllSelected);
                foreach(var source in index.Sources.Where(source=>enabled.Contains(source.Id)))
                {
                    bool selectedStore=scopeMode==FolderScopeMode.SingleStore && singleStore==source.Id;
                    if(enabled.Length<=1 && !selectedStore)continue;
                    var option=Add(source.Name+(source.Pst?" (PST)":""),source.Id);
                    if(selectedStore)selected=option;
                }
                if(pickFolder!=null)
                {
                    var current=Add("目前資料夾",FolderScopeMode.CurrentFolder);
                    current.ToolTip=currentFolder?.DisplayPath;
                    if(scopeMode==FolderScopeMode.CurrentFolder)selected=current;
                    if(pickedFolder!=null)
                    {
                        var picked=Add(pickedFolder.DisplayPath,FolderScopeMode.PickedFolder);
                        picked.ToolTip=pickedFolder.DisplayPath;
                        if(scopeMode==FolderScopeMode.PickedFolder)selected=picked;
                    }
                    Add("指定資料夾…",PickFolderOption);
                }
                scope.SelectedItem=selected;
                scope.ToolTip=ScopedFolder?.DisplayPath;
                includeSubfolders.Visibility=IsFolderScope?Visibility.Visible:Visibility.Collapsed;
                if(!IsFolderScope)includeSubfolders.IsChecked=false;
            }
            finally {renderingScope=false;}
        }
        private void DrawSources() => OnPaneUi(DrawSourcesCore);
        private void DrawSourcesCore()
        {
            selectSources.Visibility=index.Active.Length==0?Visibility.Visible:Visibility.Collapsed;renderingSources=true;sources.Children.Clear();
            foreach(var source in index.Sources)
            {
                var option=new CheckBox {IsEnabled=!index.Synthetic,Content=source.Name+(source.Pst?" (PST)":"")+"  "+source.Cache+(source.Indexed.HasValue?" · "+source.Indexed+" 封":""),IsChecked=index.Active.Contains(source.Id)};
                RoutedEventHandler change=(_,__)=>{
                    if(!renderingSources) try {index.Select(source.Id,option.IsChecked==true);} catch(Exception ex){index.Failure(ex);}
                };
                option.Checked+=change;option.Unchecked+=change;sources.Children.Add(option);
            }
            renderingSources=false;
        }
        internal void ActivatePane()
        {
            if(active || disposed || choosingFolder)return;
            active=true;
            var saved=backgroundAnchor;
            backgroundAnchor=null;
            if(refreshNeeded){Schedule();return;}
            if(saved==null)return;
            long version=generation;
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded,new Action(()=>{
                if(active && !disposed && version==generation)RestoreAnchor(saved);
            }));
        }
        internal void BindInputHost(ElementHost host,IntPtr explorer)
        {
            focus=new InputFocusCoordinator(this,host,explorer,input,senderBox.Editor,receiverBox.Editor,copyBox.Editor,subject,filename);
        }

        internal void BindFloatingInputHost(FloatingSearchWindow window, IntPtr explorer)
        {
            focus = new InputFocusCoordinator(this, window, explorer, input, senderBox.Editor, receiverBox.Editor, copyBox.Editor, subject, filename);
        }

        internal void BindExplorerActions(Action<SearchCard, long> navigate, Action cancel, Action filter, Action clear,
            Action restore, Action collapse, Action exit, Action applyCentral = null, Action restoreCentral = null,
            Action restoreForNewSearch = null)
        {
            locate = navigate;
            cancelLocation = cancel;
            restoreCentralForNewSearch = restoreForNewSearch;
            var buttons = new WrapPanel();
            var filterButton = new Button { Content = "Outlook 篩選…" };
            var collapseButton = new Button { Content = "收合" };
            filterButton.Click += (_, __) => filter();
            clearNativeFilter.Click += (_, __) => clear();
            restoreNativeFilter.Click += (_, __) => restore();
            collapseButton.Click += (_, __) => collapse();
            var exitButton = new Button { Content = "關閉退場 OLS" };
            exitButton.Click += (_, __) => exit();
            void AddButton(WrapPanel row, Button button)
            {
                button.Margin = new Thickness(0, 0, 5, 0);
                button.Padding = new Thickness(6, 1, 6, 1);
                row.Children.Add(button);
            }
            if (applyCentral != null && restoreCentral != null)
            {
                AddButton(buttons, applyCentralFilter);
                AddButton(buttons, restoreCentralFilter);
                applyCentralFilter.Click += (_, __) => applyCentral();
                restoreCentralFilter.Click += (_, __) => restoreCentral();
            }
            foreach (Button button in new[] { filterButton, clearNativeFilter, restoreNativeFilter, collapseButton, exitButton })
                AddButton(buttons, button);
            nativeViewActions.Children.Add(buttons);
            if (applyCentral != null && restoreCentral != null) nativeViewActions.Children.Add(centralFilterStatus);
            nativeViewActions.Children.Add(navigationStatus);
            navigationStatus.Visibility = Visibility.Hidden;
            nativeViewActions.Visibility = Visibility.Visible;
        }

        internal void ShowNavigationStatus(string message)
        {
            if (disposed) return;
            navigationStatus.Text = message;
            navigationStatus.ToolTip = message;
            navigationStatus.Visibility = string.IsNullOrEmpty(message) ? Visibility.Hidden : Visibility.Visible;
        }

        internal void UpdateNativeViewActions(bool clear, bool restore)
        {
            clearNativeFilter.Visibility = clear ? Visibility.Visible : Visibility.Collapsed;
            restoreNativeFilter.Visibility = restore ? Visibility.Visible : Visibility.Collapsed;
        }

        internal long CentralCriteriaVersion => criteriaVersion;

        internal void UpdateCentralFilterActions(bool canRestore, bool busy = false, bool manualFilter = false)
        {
            applyCentralFilter.IsEnabled = !busy;
            restoreCentralFilter.IsEnabled = canRestore && !busy;
            centralManualFilter = manualFilter;
            if (!manualFilter) centralCriteriaChanged = false;
            RenderCentralFilterStatus();
        }

        internal void ShowCentralFilterStatus(string message)
        {
            if (disposed) return;
            centralFilterCountFallback = null;
            centralFilterMessage = message;
            RenderCentralFilterStatus();
        }

        private int centralFilterSkipped;

        internal void ShowCentralFilterImportResult(int displayed, long matched, bool pending = false) =>
            ShowCentralFilterImportResultWithSkipped(displayed, matched, pending, 0);

        internal void ShowCentralFilterImportResultWithSkipped(int displayed, long matched, bool pending, int skipped)
        {
            if (disposed) return;
            centralFilterSkipped = skipped;
            string skippedLabel = skipped != 0 ? $"略過 {skipped:N0} 封 · " : "";
            string status = $"中央清單篩選中 · 已導入 {displayed:N0} 封 · {skippedLabel}";
            ShowCentralFilterStatus(status + (pending ? "正在統計總數…" : $"目前索引共命中 {matched:N0} 封"));
            if (pending) centralFilterCountFallback = status + $"初次查詢至少命中 {matched:N0} 封";
        }

        internal void CancelCentralFilterCountStatus()
        {
            if (centralFilterCountFallback != null) ShowCentralFilterStatus(centralFilterCountFallback);
        }

        internal bool CompleteCentralFilterCount(int displayed, long matched)
        {
            if (disposed || centralFilterCountFallback == null) return false;
            ShowCentralFilterImportResultWithSkipped(displayed, matched, false, centralFilterSkipped);
            return true;
        }

        internal IDisposable BeginCentralFilterProgress() =>
            syncProgressPanel.BeginForeground("正在準備中央篩選…", priority: true);

        internal void ShowCentralFilterApplying(IDisposable operation) =>
            syncProgressPanel.ShowForegroundNow(operation, "正在套用中央篩選…");

        internal void ConfirmCentralFilterCriteria()
        {
            centralCriteriaChanged = false;
            RenderCentralFilterStatus();
        }

        private void RenderCentralFilterStatus()
        {
            applyCentralFilter.Content = centralCriteriaChanged ? "更新中央篩選" : "導入中央篩選";
            string message = centralFilterMessage;
            if (centralCriteriaChanged)
                message = "條件已變更，請更新中央篩選。" + (string.IsNullOrEmpty(message) ? "" : " " + message);
            centralFilterStatus.Text = message;
            centralFilterStatus.ToolTip = message;
            centralFilterStatus.Visibility = string.IsNullOrEmpty(message) ? Visibility.Hidden : Visibility.Visible;
        }

        internal MailSearchRequest CurrentCentralRequest()
        {
            var request = lastRequest;
            if (!active || disposed || index.Stopped || index.Probing || choosingFolder || refreshNeeded ||
                HasPendingInput() || request == null || !index.ProtectionPolicyStillCurrent()) return null;
            string[] stores = SearchStores;
            if (stores.Length == 0 || request.StoreIds == null || !stores.SequenceEqual(request.StoreIds)) return null;

            // Paging can mutate the retained request. Export only the filters that completed for this pane.
            return CopyCentralRequest(request);
        }

        internal static MailSearchRequest CopyCentralRequest(MailSearchRequest request)
        {
            return new MailSearchRequest
            {
                Query = request.Query,
                SubjectContains = request.SubjectContains,
                From = request.From,
                To = request.To,
                Cc = request.Cc,
                Bcc = request.Bcc,
                FromAddresses = (string[])request.FromAddresses.Clone(),
                ToAddresses = (string[])request.ToAddresses.Clone(),
                CcAddresses = (string[])request.CcAddresses.Clone(),
                BccAddresses = (string[])request.BccAddresses.Clone(),
                DateFromUtc = request.DateFromUtc,
                DateToUtc = request.DateToUtc,
                StoreId = request.StoreId,
                StoreIds = (string[])request.StoreIds.Clone(),
                FolderPathExact = request.FolderPathExact,
                FolderPathPrefix = request.FolderPathPrefix,
                HasRealAttachment = request.HasRealAttachment,
                AttachmentName = request.AttachmentName,
                IncludeQuoted = request.IncludeQuoted
            };
        }

        private bool CanUseCard(SearchCard card) => active && !disposed && SearchStores.Contains(card.StoreId) && !IsExcluded(card);

        private void CancelResultLocation()
        {
            pendingLocation?.Abort();
            pendingLocation = null;
            pressedRow = null;
            cancelLocation?.Invoke();
        }

        private void ResultPressed(object sender, MouseButtonEventArgs e)
        {
            CancelResultLocation();
            if (!active) return;
            pressedRow = CardAtEvent(e);
            if (pressedRow == null) lastAcceptedClick = null;
            pressedAt = e.GetPosition(list);
            pressedClickCount = e.ClickCount;
        }

        private SearchCard CardAtEvent(MouseButtonEventArgs e)
        {
            if (e.OriginalSource is DependencyObject source &&
                ItemsControl.ContainerFromElement(list,source) is ListBoxItem row)
                return row.Content as SearchCard;
            return CardAt(e.GetPosition(list));
        }

        private SearchCard CardAt(Point point)
        {
            // Use the whole realized row, even over whitespace or inline text.
            var host = ItemsHost(list);
            var viewport = host == null ? null : VisualTreeHelper.GetParent(host) as ScrollContentPresenter;
            if (host == null || point.X < 0 || point.Y < 0 || point.X >= list.ActualWidth || point.Y >= list.ActualHeight)
                return null;
            if (viewport != null && !new Rect(viewport.TranslatePoint(new Point(), list), viewport.RenderSize).Contains(point))
                return null;
            foreach (ListBoxItem row in host.Children.OfType<ListBoxItem>())
            {
                if (row.IsVisible && new Rect(row.TranslatePoint(new Point(), list),row.RenderSize).Contains(point))
                    return row.Content as SearchCard;
            }
            return null;
        }

        private void ResultReleased(object sender, MouseButtonEventArgs e)
        {
            SearchCard card = pressedRow;
            pressedRow = null;
            Point point = e.GetPosition(list);
            if (card == null || !ReferenceEquals(card, CardAtEvent(e)) ||
                Math.Abs(point.X - pressedAt.X) >= SystemParameters.MinimumHorizontalDragDistance ||
                Math.Abs(point.Y - pressedAt.Y) >= SystemParameters.MinimumVerticalDragDistance ||
                !CanUseCard(card))
            {
                lastAcceptedClick = null;
                return;
            }
            QueueCardClick(card, pressedClickCount, Stopwatch.GetTimestamp());
        }

        private void QueueCardClick(SearchCard card, int clickCount, long click)
        {
            long criteria = criteriaVersion, revocation = index.RevocationEpoch;
            string key = Key(card);
            bool openOriginal = clickCount == 2 && lastAcceptedClick == key;
            lastAcceptedClick = null;
            pendingLocation = Dispatcher.BeginInvoke(DispatcherPriority.Input,new Action(() =>
            {
                pendingLocation = null;
                if (criteria != criteriaVersion || revocation != index.RevocationEpoch ||
                    !list.Items.Contains(card) || !CanUseCard(card)) return;
                list.SelectedItem = card;
                if (openOriginal) open(card);
                else if (locate != null)
                {
                    lastAcceptedClick = key;
                    locate(card, click);
                }
            }));
        }
        internal void FocusInput()
        {
            if(disposed)return;
            if(!index.Stopped)index.NoteInteractiveActivity();
            ActivatePane();
            if(focus!=null)focus.RequestFocus(input);
            else Keyboard.Focus(input);
        }
        private bool HasPendingInput() => inputComposition.DefersChanges || subjectComposition.DefersChanges ||
            filenameComposition.DefersChanges || senderBox.DefersChanges || receiverBox.DefersChanges || copyBox.DefersChanges;
        private void CompositionStarted()
        {
            if(disposed || !active)return;
            NoteUserActivity();
            refreshNeeded |= pending!=null;
            SuspendCursor();
        }
        private void CompositionCanceled()
        {
            if(refreshNeeded && active && !disposed && !HasPendingInput())Schedule();
        }
        internal void DeactivatePane()
        {
            if(choosingFolder && !disposed)return;
            syncProgressPanel.ClearForeground();
            CancelResultLocation();
            lastAcceptedClick = null;
            focus?.Cancel();
            if (!active) return;
            backgroundAnchor=CaptureAnchor();
            active=false;
            refreshNeeded |= pending!=null || HasPendingInput();
            inputComposition.Reset();
            subjectComposition.Reset();
            filenameComposition.Reset();
            senderBox.EndEditing();receiverBox.EndEditing();copyBox.EndEditing();
            SuspendCursor();
        }
        private void SuspendCursor()
        {
            generation++;pending?.Cancel();
            searchProgress?.Dispose();
            searchProgress=null;
            pageProgress?.Dispose();
            pageProgress=null;
            var load=pageLoad;
            pageLoad=null;
            load?.Cancel();
            string id=cursor;cursor=null;
            if(id!=null) _=Cancel(id,sequence);
        }
        private void SetSearchStatus(string text, string automationName = "")
        {
            status.Text = text;
            System.Windows.Automation.AutomationProperties.SetName(status, automationName);
        }

        private void UpdateCount()
        {
            int count = list.Items.Count;
            if (count == 0) SetSearchStatus("沒有符合條件的郵件");
            else SetSearchStatus("", "已顯示 " + count + " 封");
        }
        private void OnManualMailChanged(string[] stores) => OnPaneUi(()=>
        {
            if(!stores.Any(SearchStores.Contains))return;
            refreshNeeded=true;
            if(active && !HasPendingInput() && !choosingFolder)Schedule();
        });
        private void Revoke(string store,HashSet<string> entries) => OnPaneUi(()=>RevokeCore(store,entries));
        private void ProtectionPolicyChanged() => OnPaneUi(() =>
        {
            InvalidateSearch();
            DismissPeople();
            senderBox.Dismiss();
            receiverBox.Dismiss();
            copyBox.Dismiss();
            UpdateCount();
            SetSearchStatus("保護原則已變更，正在重新確認索引。");
        });

        private void LocationStatusChanged(string store,HashSet<string> entries,bool pending) => OnPaneUi(() =>
        {
            foreach (var card in list.Items.Cast<SearchCard>())
                if (card.StoreId == store && entries.Contains(card.EntryId)) card.LocationPending = pending;
        });
        private void RevokeCore(string store,HashSet<string> entries)
        {
            CancelResultLocation();
            lastAcceptedClick = null;
            if(entries==null && IsFolderScope && ScopedFolder?.StoreId==store && FolderScopeIssue()!=null)
            {
                RefreshScope();
                return;
            }
            RemoveRevokedRows(card=>card.StoreId==store && (entries==null || entries.Contains(card.EntryId)));
        }
        private void RevokeFolderRows(string store,string path) => OnPaneUi(()=>
        {
            CancelResultLocation();
            lastAcceptedClick = null;
            if(IsFolderScope && ScopedFolder?.StoreId==store && FolderScopeIssue()!=null)RefreshScope();
            else RemoveRevokedRows(card=>card.StoreId==store && IsExcluded(card));
        });
        private bool IsExcluded(SearchCard card) => index.HasFolderExclusions && index.IsFolderExcluded(card.StoreId,card.FolderPath);
        private void RemoveRevokedRows(Func<SearchCard,bool> revoked)
        {
            var removed=list.Items.Cast<SearchCard>().Where(revoked).ToArray();
            SuspendCursor();
            DismissPeople();
            if(removed.Length!=0)
            {
                var anchor=CaptureAnchor();
                foreach(var row in removed)list.Items.Remove(row);
                RestoreAnchor(anchor);
                UpdateCount();
            }
            if(refreshNeeded && active && !choosingFolder)
                Schedule(lastInputTick == 0 ? (long?)null : lastInputTick,lastInputIme,lastDebounceMs);
        }
        private void InvalidateSearch()
        {
            CancelResultLocation();
            lastAcceptedClick = null;
            criteriaVersion++;backgroundAnchor=null;SuspendCursor();hasMore=false;refreshNeeded=true;lastRequest=null;
            list.Items.Clear();chips.Children.Clear();SetSearchStatus("");

        }
        private async Task Cancel(string id,long owner)
        {
            try {using(var limit=new CancellationTokenSource(1000))
                    await client.CallAsync<PaneArgs,bool>("CancelSearch",new PaneArgs {SearchId=id,Sequence=owner,Envelope=true},limit.Token);}
            catch(Exception) { /* Cursor also closes on its replacement or shutdown. */ }
        }
        private void NoteUserActivity()
        {
            if(active && !disposed && !index.Stopped)index.NoteInteractiveActivity();
        }
        internal static int EditDebounceMilliseconds(long previous,long current,SearchEditKind kind)
        {
            if(kind==SearchEditKind.Selection)return 0;
            bool rapidTyping=kind==SearchEditKind.Typing && previous>0 && current>=previous &&
                current-previous<BurstEditDelayMs*Stopwatch.Frequency/1000;
            return rapidTyping?BurstEditDelayMs:SettledEditDelayMs;
        }
        private void ScheduleEdit(long tick,SearchEditKind kind)
        {
            NoteUserActivity();
            int delay=EditDebounceMilliseconds(lastEditTick,tick,kind);
            if(kind!=SearchEditKind.Selection)lastEditTick=tick;
            Schedule(tick,kind==SearchEditKind.ImeCommit,delay,userSearch:true);
        }
        private void Schedule(long? committedAt=null,bool ime=false,int debounceMs=0,bool userSearch=false)
        {
            if(disposed)return;
            long inputTick=committedAt??Stopwatch.GetTimestamp();
            lastInputTick=inputTick;
            lastInputIme=ime;
            lastDebounceMs=debounceMs;
            InvalidateSearch();
            if(index.Stopped){SetSearchStatus("存取遭拒，搜尋已停止。");return;}
            if (userSearch)
            {
                if (centralManualFilter)
                {
                    centralCriteriaChanged = true;
                    RenderCentralFilterStatus();
                }
                restoreCentralForNewSearch?.Invoke();
            }
            string issue=IsFolderScope?FolderScopeIssue():null;
            if(issue!=null){SetSearchStatus(issue);return;}
            if(!active || index.Probing || choosingFolder || HasPendingInput())return;
            if(index.Active.Length==0){SetSearchStatus("請先勾選信箱或 PST");return;}
            if (SearchStores.Length==0 && index.Active.Any(index.StoreClearPending)) { SetSearchStatus(OutlookIndex.StoreClearPendingMessage); return; }
            // Activate can arrive as a COM callback on the STA without a WPF context.
            var previous=SynchronizationContext.Current;
            try
            {
                SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(Dispatcher));
                _=Search(generation,inputTick,PaneTiming.Ticket(),ime,debounceMs);
            }
            finally {SynchronizationContext.SetSynchronizationContext(previous);}
        }
        private async Task Search(long current,long inputTick,string ticket,bool ime,int debounceMs)
        {
            using var tokenSource=new CancellationTokenSource();pending=tokenSource;
            var token=tokenSource.Token;
            try
            {
                if(debounceMs>0)
                {
                    double elapsedMs=(Stopwatch.GetTimestamp()-inputTick)*1000d/Stopwatch.Frequency;
                    int delay=(int)Math.Ceiling(debounceMs-elapsedMs);
                    if(delay>0)await Task.Delay(delay,token);
                }
                token.ThrowIfCancellationRequested();
                if(disposed || current!=generation || index.Stopped || HasPendingInput())return;
                long settled=Stopwatch.GetTimestamp();
                var request=new MailSearchRequest {Query=input.Text,StoreIds=SearchStores,IncludeQuoted=quoted.IsChecked==true,PageSize=20};
                if(IsFolderScope)
                {
                    if(request.StoreIds.Length==0)return;
                    request.StoreId=ScopedFolder.StoreId;
                    if(includeSubfolders.IsChecked==true)request.FolderPathPrefix=ScopedFolder.FolderPath;
                    else request.FolderPathExact=ScopedFolder.FolderPath;
                }
                var parsed=NaturalQueryParser.Parse(literal?"":input.Text,DateTimeOffset.Now,TimeZoneInfo.Local);
                if(!literal)request.Query=parsed.Text;
                reflecting=true;
                try
                {
                    relevance.IsEnabled=!MailSearchQuery.Parse(request.Query).IsEmpty;
                    if(!relevance.IsEnabled && sort.SelectedIndex==2)sort.SelectedIndex=0;
                    request.SortOrder=sort.SelectedIndex==2?MailSortOrder.Relevance:sort.SelectedIndex==1?MailSortOrder.Oldest:MailSortOrder.Newest;
                    if(!manual.Contains("has_attachment"))attached.IsChecked=parsed.Conditions.Any(c=>c.Kind=="has_attachment");
                    if(!manual.Contains("from"))senderBox.SetText(string.Join("、",parsed.Conditions.Where(c=>c.Kind=="from").Select(c=>c.Value)));
                    if(!manual.Contains("to"))receiverBox.SetText(string.Join("、",parsed.Conditions.Where(c=>c.Kind=="to").Select(c=>c.Value)));
                    if(!manual.Contains("cc"))copyBox.SetText(string.Join("、",parsed.Conditions.Where(c=>c.Kind=="cc").Select(c=>c.Value)));
                    if(!manual.Contains("attachment"))filename.Text=parsed.Conditions.LastOrDefault(c=>c.Kind=="attachment")?.Value??"";
                    if(!manual.Contains("date"))
                    {
                        var date=parsed.Conditions.LastOrDefault(c=>c.Kind=="date");
                        range.SelectedIndex=date==null?0:date.Value=="今天"?1:date.Value=="近7天"?2:date.Value=="近30天"?3:
                            date.Value=="上個月" || string.Equals(date.Value,"last month",StringComparison.OrdinalIgnoreCase)?4:5;
                        first.SelectedDate=date?.FromUtc==null?null:(DateTime?)DateTimeOffset.FromUnixTimeSeconds(date.FromUtc.Value).LocalDateTime.Date;
                        last.SelectedDate=date?.ToUtc==null?null:(DateTime?)DateTimeOffset.FromUnixTimeSeconds(date.ToUtc.Value-1).LocalDateTime.Date;
                    }
                }
                finally{reflecting=false;}
                if(!DateRangeFilter.TryGetBounds((ReceivedRange)range.SelectedIndex,DateTimeOffset.Now,TimeZoneInfo.Local,first.SelectedDate,last.SelectedDate,out var from,out var until))
                {
                    dateError.Text="起日不可晚於迄日";SetSearchStatus("");return;
                }
                dateError.Text="";request.DateFromUtc=from;request.DateToUtc=until;
                request.SubjectContains=subject.Text;
                request.AttachmentName=filename.Text;
                request.Cc=copyBox.Text;request.CcAddresses=copyBox.Addresses;
                request.From=senderBox.Text;request.FromAddresses=senderBox.Addresses;
                request.To=receiverBox.Text;request.ToAddresses=receiverBox.Addresses;
                request.HasRealAttachment=attached.IsChecked==true?(bool?)true:null;
                foreach(var term in parsed.Conditions)
                {
                    chosen.TryGetValue(term.Kind+" "+term.Value,out var selection);
                    var addresses=selection?.ToArray()??Array.Empty<string>();
                    string fragment=addresses.Length==0?term.Value:null;
                    switch(term.Kind)
                    {

                        case "bcc":request.Bcc=fragment;request.BccAddresses=addresses;break;

                        default:continue;
                    }
                    AddChip(term,addresses.Length==0?term.Value:string.Join(", ",addresses),criteriaVersion);
                }
                long epoch=index.RevocationEpoch;
                long connected=0, completed=0;
                using var progress = syncProgressPanel.BeginForeground("正在搜尋…");
                searchProgress = progress;
                long sent=Stopwatch.GetTimestamp();
                var page=await BeginSearch(request,token,
                    ticket==null?(Action)null:()=>connected=Stopwatch.GetTimestamp(),
                    ticket==null?(Action)null:()=>completed=Stopwatch.GetTimestamp());
                long received=Stopwatch.GetTimestamp();
                if(!await index.RefreshProtectionPolicyAsync() || !Current(current,epoch))return;
                lastRequest=request;refreshNeeded=false;
                AddPage(page.Items);if(list.Items.Count>0)list.ScrollIntoView(list.Items[0]);hasMore=page.HasMore;if(!hasMore)cursor=null;
                UpdateCount();
                // Index writes can release a paging cursor while its confirmed cards remain on screen.
                PaneTiming.Frame(this,list,criteriaVersion,()=>active && !disposed && !index.Stopped ? criteriaVersion : -1,
                    inputTick,settled,sent,connected,completed,received,page.WorkerMs,page.SqlMs,
                    debounceMs,ticket,index.Synthetic,index.Active.Length,ime,index.SyncActiveSince);
            }
            catch(InvalidOperationException ex) when(ex.Message=="stale_search"){if(current==generation){cursor=null;refreshNeeded=true;}}
            catch(OperationCanceledException) when(token.IsCancellationRequested) { }
            catch(Exception ex) {if(current==generation) index.Failure(ex);}
            finally
            {
                if (pending == tokenSource)
                {
                    pending = null;
                    searchProgress = null;
                }
            }
        }
        private void AddChip(QueryCondition term,string value,long current)
        {
            var chip=new Button {Content=(term.Kind=="cc"?"副本":term.Kind=="bcc"?"密件副本":"附件")+" · "+value,Margin=new Thickness(0,0,4,2)};
            var menu=new ContextMenu();
            void Item(string label,Action action){var m=new MenuItem {Header=label};m.Click+=(_,__)=>action();menu.Items.Add(m);}
            Item("編輯",()=>{menu.IsOpen=false;FocusInput();input.Select(term.Start,term.Length);});
            Item("移除",()=>{input.Text=input.Text.Remove(term.Start,term.Length);});
            Item("全部退回純文字",()=>{literal=true;Schedule(userSearch:true);});
            chip.Click+=async (_,__)=>{
                if(disposed || index.Stopped || current!=criteriaVersion) return;
                if(new[]{"from","to","cc","bcc"}.Contains(term.Kind))
                {
                    try
                    {
                        long epoch=index.RevocationEpoch;
                        var people=await ResolvePeople(term.Value,CancellationToken.None);
                        if(disposed || index.Stopped || current!=criteriaVersion || epoch!=index.RevocationEpoch) return;
                        while(menu.Items.Count>3)menu.Items.RemoveAt(menu.Items.Count-1);
                        foreach(var p in people) Item(p.DisplayName+" <"+p.SmtpAddress+">",()=>{string key=term.Kind+" "+term.Value;
                            if(!chosen.TryGetValue(key,out var set))chosen[key]=set=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                            if(!set.Add(p.SmtpAddress))set.Remove(p.SmtpAddress);
                            Schedule(userSearch:true);});
                    }catch(Exception ex){index.Failure(ex);return;}
                }
                peopleMenu=menu;menu.PlacementTarget=chip;menu.IsOpen=true;
            };chips.Children.Add(chip);
        }
        private bool Current(long version,long epoch)=>!disposed && !index.Stopped && active && version==generation &&
            epoch==index.RevocationEpoch && index.ProtectionPolicyStillCurrent();
        private Task<SearchPage> BeginSearch(MailSearchRequest request,CancellationToken token,Action connected=null,Action completed=null)
        {
            cursor=Guid.NewGuid().ToString("N");
            sequence=Interlocked.Increment(ref sequenceClock);
            var query=new ProbeQuery {SearchId=cursor,Sequence=sequence,Envelope=true,Request=request,Measure=completed!=null};
            return connected!=null && client is WorkerTransport worker
                ? worker.CallAsync<ProbeQuery,SearchPage>("Search",query,token,connected,completed)
                : client.CallAsync<ProbeQuery,SearchPage>("Search",query,token);
        }
        private Task<SearchPage> NextPage(CancellationToken token)=>client.CallAsync<PaneArgs,SearchPage>("ReadNextPage",
            new PaneArgs {SearchId=cursor,Sequence=sequence,Envelope=true},token);
        private static string Key(SearchCard c)=>c.StoreId+"|"+c.EntryId;
        private sealed class Anchors
        {
            public string[] Keys;
            public int Top,Selected;
            public double Offset;
        }
        private Anchors CaptureAnchor()
        {
            var state = new Anchors { Keys = list.Items.Cast<SearchCard>().Select(Key).ToArray(),
                Selected = list.SelectedIndex, Top = -1 };
            var panel = ItemsHost(list);
            if (panel != null)
            {
                foreach (ListBoxItem row in panel.Children.OfType<ListBoxItem>())
                {
                    if (!row.IsVisible) continue;
                    double y = row.TranslatePoint(new Point(),list).Y;
                    if (y + row.ActualHeight <= 0 || y >= list.ActualHeight) continue;
                    int index = list.ItemContainerGenerator.IndexFromContainer(row);
                    if (index >= 0 && (state.Top < 0 || y < state.Offset)) { state.Top = index; state.Offset = y; }
                }
            }
            return state;
        }
        private static Panel ItemsHost(DependencyObject parent)
        {
            if (parent is Panel panel && panel.IsItemsHost) return panel;
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var found = ItemsHost(VisualTreeHelper.GetChild(parent,i));
                if (found != null) return found;
            }
            return null;
        }

        private void RestoreAnchor(Anchors state)
        {
            if(state.Top<0 && state.Selected<0)return;
            var rows=list.Items.Cast<SearchCard>().ToDictionary(Key);
            SearchCard Nearby(int i)
            {
                if(i<0)return null;
                for(int n=i;n<state.Keys.Length;n++)if(rows.TryGetValue(state.Keys[n],out var r))return r;
                for(int n=i-1;n>=0;n--)if(rows.TryGetValue(state.Keys[n],out var r))return r;
                return null;
            }
            list.SelectedItem=Nearby(state.Selected);
            var top=Nearby(state.Top);
            if(!list.IsVisible)return;
            if(top==null)
            {
                if(state.Top>=0 && list.Items.Count>0)list.ScrollIntoView(list.Items[0]);
                return;
            }
            list.ScrollIntoView(top);list.UpdateLayout();
            var container = list.ItemContainerGenerator.ContainerFromItem(top) as ListBoxItem;
            for(DependencyObject parent=container;parent!=null;parent=VisualTreeHelper.GetParent(parent))
                if(parent is ScrollViewer scroll){scroll.ScrollToVerticalOffset(scroll.VerticalOffset+container.TranslatePoint(new Point(),list).Y-state.Offset);break;}
        }
        private Task MoreAtBottom()
        {
            if(!active || !hasMore || pageLoad!=null)return Task.CompletedTask;
            for(DependencyObject parent=ItemsHost(list);parent!=null;parent=VisualTreeHelper.GetParent(parent))
                if(parent is ScrollViewer scroll)
                    return scroll.ScrollableHeight-scroll.VerticalOffset<=2 ? More() : Task.CompletedTask;
            return Task.CompletedTask;
        }

        private static bool CursorLost(InvalidOperationException error) =>
            error.Message=="unknown_cursor" || error.Message=="stale_search";

        private async Task More()
        {
            if(disposed || index.Stopped || !active || !hasMore || pageLoad!=null || lastRequest==null)return;
            long version=generation,epoch=index.RevocationEpoch;
            using var load=new CancellationTokenSource();
            pageLoad=load;
            using var progress = syncProgressPanel.BeginForeground("正在載入更多結果…");
            pageProgress = progress;
            var token=load.Token;
            try
            {
                SearchPage page=null;
                if(cursor!=null)
                {
                    try{page=await NextPage(token);}
                    catch(InvalidOperationException ex) when(CursorLost(ex)){ }
                    if(!await index.RefreshProtectionPolicyAsync() || !Current(version,epoch))return;
                }
                if(page!=null)AddPage(page.Items);
                else
                {
                    var anchor=CaptureAnchor();
                    // Rebuild only a bounded prefix. A missing anchor must not drive further reads.
                    lastRequest.InitialCount=Math.Min(MaximumReplayRows,list.Items.Count+lastRequest.PageSize);
                    page=await BeginSearch(lastRequest,token);
                    if(!await index.RefreshProtectionPolicyAsync() || !Current(version,epoch))return;
                    list.Items.Clear();AddPage(page.Items);RestoreAnchor(anchor);
                }
                hasMore=page.HasMore;if(!hasMore)cursor=null;
                UpdateCount();
                // Keep the paging guard until the layout has processed our own scroll changes.
                await Dispatcher.InvokeAsync(list.UpdateLayout,DispatcherPriority.ContextIdle,token);
            }
            catch(InvalidOperationException ex) when(CursorLost(ex)){if(Current(version,epoch))cursor=null;}
            catch(OperationCanceledException) when(token.IsCancellationRequested) { }
            catch(Exception ex){if(Current(version,epoch)){cursor=null;index.Failure(ex);}}
            finally
            {
                if (pageLoad == load)
                {
                    pageLoad = null;
                    pageProgress = null;
                }
            }
        }
        private void AddPage(IEnumerable<SearchCard> rows)
        {
            foreach(var card in rows) if (!IsExcluded(card)) list.Items.Add(card);
        }

        public void Dispose()
        {
            if(disposed)return;
            disposed=true;
            index.ManualMailChanged-=OnManualMailChanged;
            index.Revoked-=Revoke;index.FolderRowsRevoked-=RevokeFolderRows;
            index.ProtectionPolicyChanged -= ProtectionPolicyChanged;
            index.LocationStatusChanged-=LocationStatusChanged;
            index.Changed-=SourcesChanged;index.CountsChanged-=DrawSources;index.Status-=ShowStatus;
            syncProgressPanel.Dispose();
            watchFolder?.Invoke(null);
            DeactivatePane();
            DismissPeople();
            index.SetPolicyExposure(this, false);
            focus?.Dispose();
            TextCompositionManager.RemovePreviewTextInputStartHandler(input, KeywordCompositionStarted);
            TextCompositionManager.RemovePreviewTextInputUpdateHandler(input, IgnoreClearedKeywordComposition);
            TextCompositionManager.RemovePreviewTextInputHandler(input, KeywordCompositionCommitted);
            inputComposition.Dispose();subjectComposition.Dispose();filenameComposition.Dispose();
            senderBox.Dispose();receiverBox.Dispose();copyBox.Dispose();
        }
    }
}
