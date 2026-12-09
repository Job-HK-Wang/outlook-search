using System;
using System.Diagnostics;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using OLS.Core;

namespace OLS.AddIn
{
    internal sealed class SyncProgressStrip : Border, IDisposable
    {
        private const double ForegroundRevealMs = 300;
        private readonly OutlookIndex index;
        private readonly TextBlock summary = new TextBlock { TextTrimming = TextTrimming.CharacterEllipsis };
        private readonly TextBlock eta = new TextBlock { Foreground = SystemColors.GrayTextBrush, Margin = new Thickness(6,0,0,0) };
        private readonly ProgressBar bar = new ProgressBar { Height = 6, Minimum = 0, Maximum = 100, IsTabStop = false,
            Margin = new Thickness(0,3,0,0), Foreground = new SolidColorBrush(Color.FromRgb(0,103,184)) };
        private readonly DispatcherTimer reveal;
        private ForegroundOperation search, central;
        private bool syncRevealed;
        private bool disposed;

        private sealed class ForegroundOperation : IDisposable
        {
            private SyncProgressStrip owner;
            private readonly long started = Stopwatch.GetTimestamp();
            internal string Label;
            internal bool Immediate;

            internal ForegroundOperation(SyncProgressStrip owner, string label)
            {
                this.owner = owner;
                Label = label;
            }

            internal double RemainingMs(long now) => Immediate ? 0 : Math.Max(0,
                ForegroundRevealMs - (now - started) * 1000d / Stopwatch.Frequency);

            internal void Detach() => owner = null;

            public void Dispose()
            {
                var strip = owner;
                Detach();
                strip?.EndForeground(this);
            }
        }

        internal SyncProgressStrip(OutlookIndex index)
        {
            this.index = index;
            Visibility = Visibility.Collapsed;
            Padding = new Thickness(0,4,0,4);
            var rows = new StackPanel();
            var line = new DockPanel();
            DockPanel.SetDock(eta,Dock.Right);
            line.Children.Add(eta);
            line.Children.Add(summary);
            rows.Children.Add(line);
            rows.Children.Add(bar);
            Child = rows;
            summary.FontSize = eta.FontSize = 12;
            foreach (var element in new FrameworkElement[] {this,rows,line,summary,eta,bar})
            {
                element.Focusable = false;
                KeyboardNavigation.SetIsTabStop(element,false);
            }
            AutomationProperties.SetAutomationId(this,"OlsSyncProgressPanel");
            AutomationProperties.SetAutomationId(summary,"OlsSyncProgressText");
            AutomationProperties.SetAutomationId(eta,"OlsSyncEtaText");
            AutomationProperties.SetAutomationId(bar,"OlsSyncProgressBar");
            reveal = new DispatcherTimer(DispatcherPriority.Background,Dispatcher);
            reveal.Tick += Reveal;
            index.ProgressChanged += Update;
            Update(index.CurrentProgress);
        }


        internal IDisposable BeginForeground(string label, bool priority = false)
        {
            if (disposed || index.Stopped) return null;
            var operation = new ForegroundOperation(this, label);
            if (priority)
            {
                central?.Detach();
                central = operation;
            }
            else
            {
                search?.Detach();
                search = operation;
            }
            Update(index.CurrentProgress);
            return operation;
        }

        internal void ShowForegroundNow(IDisposable operation, string label)
        {
            if (!(operation is ForegroundOperation current) ||
                (!ReferenceEquals(current, search) && !ReferenceEquals(current, central))) return;
            current.Label = label;
            current.Immediate = true;
            Update(index.CurrentProgress);
        }

        internal void ClearForeground()
        {
            search?.Detach();
            central?.Detach();
            search = central = null;
            Update(index.CurrentProgress);
        }

        private void EndForeground(ForegroundOperation operation)
        {
            if (ReferenceEquals(search, operation)) search = null;
            else if (ReferenceEquals(central, operation)) central = null;
            else return;
            Update(index.CurrentProgress);
        }

        private void Reveal(object sender, EventArgs args) => Update(index.CurrentProgress);

        private void Update(SyncProgressSnapshot snapshot)
        {
            if (disposed) return;
            reveal.Stop();
            if (index.Stopped)
            {
                search?.Detach();
                central?.Detach();
                search = central = null;
                syncRevealed = false;
                HideProgress();
                return;
            }

            bool eligibleSync = snapshot.IsActive && index.ShowSyncPhaseInPane(snapshot.Phase);
            double syncWait = !eligibleSync ? double.PositiveInfinity :
                snapshot.DeferDisplay && !syncRevealed ? index.RevealDelayMs : 0;
            syncRevealed = eligibleSync && syncWait == 0;

            long now = Stopwatch.GetTimestamp();
            double centralWait = central?.RemainingMs(now) ?? double.PositiveInfinity;
            double searchWait = search?.RemainingMs(now) ?? double.PositiveInfinity;
            if (centralWait == 0 || searchWait == 0)
            {
                ShowProgress(centralWait == 0 ? central.Label : search.Label, "", true, 0, null);
                if (centralWait > 0) ScheduleReveal(centralWait);
                return;
            }

            if (syncRevealed)
                ShowProgress(snapshot.FormatSummary(), snapshot.FormatEta(), snapshot.IsIndeterminate,
                    snapshot.Percent, snapshot.CurrentFolder);
            else HideProgress();

            ScheduleReveal(Math.Min(Math.Min(centralWait, searchWait), syncRevealed ? double.PositiveInfinity : syncWait));
        }

        private void ScheduleReveal(double wait)
        {
            if (double.IsPositiveInfinity(wait)) return;
            reveal.Interval = TimeSpan.FromMilliseconds(Math.Max(1, Math.Ceiling(wait)));
            reveal.Start();
        }

        private void ShowProgress(string label, string remaining, bool indeterminate, double percent, string folder)
        {
            summary.Text = label;
            eta.Text = remaining;
            bar.IsIndeterminate = indeterminate;
            bar.Value = percent;
            ToolTip = folder;
            Visibility = Visibility.Visible;
        }

        private void HideProgress()
        {
            Visibility = Visibility.Collapsed;
            summary.Text = "";
            eta.Text = "";
            bar.IsIndeterminate = false;
            ToolTip = null;
        }

        public void Dispose()
        {
            disposed = true;
            ClearForeground();
            HideProgress();
            index.ProgressChanged -= Update;
            reveal.Stop();
            reveal.Tick -= Reveal;
        }
    }
}
