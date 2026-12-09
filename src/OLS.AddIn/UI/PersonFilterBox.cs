using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using OLS.Storage;

namespace OLS.AddIn
{
    internal sealed class PersonFilterBox : StackPanel, IDisposable
    {
        private readonly TextBox editor = new TextBox { MinWidth=115, Padding=new Thickness(4,2,4,2) };
        private readonly WrapPanel tokens = new WrapPanel();
        private readonly ListBox matches = new ListBox {Focusable=false, MaxHeight=180};
        private readonly Popup popup;
        private readonly List<MailPerson> selected = new List<MailPerson>();
        private readonly Func<string,CancellationToken,Task<MailPerson[]>> resolve;
        private readonly Action<Exception> failed;
        private readonly ImeCompositionTracker composition;
        private CancellationTokenSource lookup;
        private bool updating, disposed;
        internal event Action<long, SearchEditKind> Edited;
        internal string Text => editor.Text;
        internal string[] Addresses => selected.Select(p=>p.SmtpAddress).ToArray();
        internal TextBox Editor => editor;
        internal bool DefersChanges => composition.DefersChanges;

        internal PersonFilterBox(string label, Func<string,CancellationToken,Task<MailPerson[]>> resolve,
            Action<Exception> failed, Action compositionStarted, Action compositionCanceled)
        {
            this.resolve=resolve; this.failed=failed;
            System.Windows.Automation.AutomationProperties.SetName(editor,label);
            System.Windows.Automation.AutomationProperties.SetAutomationId(editor,label=="寄件者"?"OlsFromInput":label=="收件者"?"OlsToInput":"OlsCcInput");
            editor.ToolTip="輸入姓名或 Email";
            Children.Add(tokens);
            var field=new Grid();
            field.Children.Add(editor);
            var hint=new TextBlock {Text="輸入姓名或 Email",Margin=new Thickness(6,2,0,2),IsHitTestVisible=false,
                Foreground=SystemColors.GrayTextBrush};
            field.Children.Add(hint);Children.Add(field);
            popup=new Popup {PlacementTarget=editor,Placement=PlacementMode.Bottom,Child=matches,StaysOpen=false};
            editor.TextChanged+=(_,__)=>{
                hint.Visibility=Text.Length==0?Visibility.Visible:Visibility.Hidden;
            };
            composition=new ImeCompositionTracker(editor,(tick,kind)=>{if(!updating && !disposed)Changed(tick,kind);},
                ()=>{Dismiss();compositionStarted();},compositionCanceled);
            editor.PreviewKeyDown+=(_,e)=>{
                if(composition.DefersChanges || !popup.IsOpen)return;
                if(e.Key==Key.Escape) Dismiss();
                else if(e.Key==Key.Down) matches.SelectedIndex=Math.Min(matches.Items.Count-1,matches.SelectedIndex+1);
                else if(e.Key==Key.Up) matches.SelectedIndex=Math.Max(0,matches.SelectedIndex-1);
                else if(e.Key==Key.Enter && matches.SelectedItem is ListBoxItem row) Choose((MailPerson)row.Tag);
                else return;
                e.Handled=true;
            };
            matches.PreviewMouseLeftButtonDown+=(_,e)=>{
                var row=ItemsControl.ContainerFromElement(matches,e.OriginalSource as DependencyObject) as ListBoxItem;
                if(row!=null){Choose((MailPerson)row.Tag);e.Handled=true;}
            };
            editor.GotKeyboardFocus+=(_,__)=>Suggest();
            editor.LostKeyboardFocus+=(_,__)=>Dismiss();
            Unloaded+=(_,__)=>Dismiss();
        }

        private static int LastSeparator(string text)=>text.LastIndexOfAny(new[]{',',';','、'});
        private void Changed(long tick,SearchEditKind kind){Edited?.Invoke(tick,kind);Suggest();}
        private async void Suggest()
        {
            Dismiss();
            string fragment=Text.Substring(LastSeparator(Text)+1).Trim();
            if(disposed || composition.DefersChanges || fragment.Length==0 || !editor.IsKeyboardFocused)return;
            using var pending=new CancellationTokenSource();
            lookup=pending;
            try
            {
                await Task.Delay(120,pending.Token);
                var people=await resolve(fragment,pending.Token);
                if(disposed || pending.IsCancellationRequested || composition.DefersChanges || !editor.IsKeyboardFocused)return;
                matches.Items.Clear();
                foreach(var person in people)
                    matches.Items.Add(new ListBoxItem {Content=person.DisplayName+" <"+person.SmtpAddress+">",Tag=person,Focusable=false});
                matches.MinWidth=editor.ActualWidth;
                popup.IsOpen=matches.Items.Count>0;
            }
            catch(OperationCanceledException) when(pending.IsCancellationRequested) { }
            catch(Exception ex){if(!disposed && !pending.IsCancellationRequested)failed(ex);}
            finally{if(lookup==pending)lookup=null;}
        }
        private void Choose(MailPerson person)
        {
            if(!selected.Any(p=>StringComparer.OrdinalIgnoreCase.Equals(p.SmtpAddress,person.SmtpAddress)))
                selected.Add(person);
            string residual=Text.Substring(0,LastSeparator(Text)+1);
            SetText(residual);Draw();Edited?.Invoke(Stopwatch.GetTimestamp(),SearchEditKind.Selection);
        }
        internal void Dismiss(){lookup?.Cancel();popup.IsOpen=false;}
        internal void SetText(string value)
        {
            if(Text==(value??""))return;
            Dismiss();updating=true;
            try{editor.Text=value??"";editor.CaretIndex=editor.Text.Length;}finally{updating=false;}
        }
        internal void EndEditing(){composition.Reset();Dismiss();}
        internal void Reset(){EndEditing();selected.Clear();SetText("");Draw();}
        public void Dispose()
        {
            disposed=true;
            Dismiss();
            composition.Dispose();
        }
        private void Draw()
        {
            tokens.Children.Clear();
            foreach(var person in selected)
            {
                var button=new Button {Content=person.DisplayName+" <"+person.SmtpAddress+">  ×",ToolTip=person.SmtpAddress,Margin=new Thickness(0,1,4,2)};
                button.Click+=(_,__)=>{selected.Remove(person);Draw();Edited?.Invoke(Stopwatch.GetTimestamp(),SearchEditKind.Selection);};tokens.Children.Add(button);
            }
        }
    }
}
