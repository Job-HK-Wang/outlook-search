using System;
using OLS.Core;

internal static class SyncProgressCheck
{
    internal static void Run()
    {
        long ticks = 0;
        var progress = new SyncProgressEstimator(() => ticks, 1000);
        void Check(bool condition)
        {
            if (!condition) throw new InvalidOperationException("Sync progress failed at " + ticks + " " + progress.Snapshot().FormatSummary());
        }
        progress.BeginStage(SyncPhase.Scanning, "首次索引中", 200, true);
        ticks = 1000;
        progress.RecordCompleted(25);
        ticks = 2900;
        progress.RecordCompleted(25);
        Check(progress.Snapshot().EstimatedRemaining == null);
        ticks = 3000;
        Check(progress.Snapshot().EstimatedRemaining.HasValue);
        ticks = 4900;
        progress.RecordCompleted(10);
        double ewma = (.75 * 25 + .25 * 25 / 1.9) * .75 + .25 * 5;
        double expected = 140 / (.7 * ewma + .3 * 60 / 4.9);
        Check(Math.Abs(progress.Snapshot().EstimatedRemaining!.Value.TotalSeconds - expected) < .002);
        ticks += 15000;
        Check(progress.Snapshot().IsStalled && progress.Snapshot().FormatEta() == "等待 Outlook 或索引寫入…");
        progress.RecordActivity();
        Check(!progress.Snapshot().IsStalled && progress.Snapshot().Completed == 60);
        progress.RecordCompleted(140);
        Check(progress.Snapshot().Percent == 99 && progress.Snapshot().EstimatedRemaining == null);
        progress.RecordCompleted(1);
        Check(progress.Snapshot().IsIndeterminate && progress.Snapshot().DenominatorInvalidated &&
            progress.Snapshot().FormatSummary().Contains("盤點量已變動 · 已處理 201 項"));
        progress.BeginStage(SyncPhase.RepairingMissing, "補漏舊信中", 3900);
        ticks += 5000;
        progress.RecordCompleted(49);
        Check(progress.Snapshot().Completed == 49 && !progress.Snapshot().EstimatedRemaining.HasValue);
        ticks += 100;
        progress.RecordCompleted(1);
        Check(progress.Snapshot().EstimatedRemaining.HasValue && progress.Snapshot().FormatEta().Contains(" 分 "));
        progress.BeginStage(SyncPhase.Scanning, "掃描中");
        progress.RecordCompleted(51);
        Check(progress.Snapshot().IsIndeterminate && !progress.Snapshot().DenominatorInvalidated &&
            progress.Snapshot().FormatSummary().Contains("已處理 51 項"));
        progress.BeginStage(SyncPhase.Scanning, "檢查郵件更新", 100, folderUnit:true, deferDisplay:true);
        ticks += 4000;
        progress.RecordCompleted(50);
        Check(progress.Snapshot().FormatSummary()=="已檢查 50 / 100 個資料夾" && progress.Snapshot().FormatEta()=="");
        foreach (var pair in new[] { (55,"剩餘不到 10 秒"), (70,"剩餘約 20 秒"), (180,"剩餘約 2 分 10 秒"), (3710,"剩餘約 1 小時 1 分") })
        {
            progress.BeginStage(SyncPhase.Scanning,"同步",pair.Item1);
            ticks += 50000;
            progress.RecordCompleted(50);
            Check(progress.Snapshot().FormatEta()==pair.Item2);
        }
        progress.BeginStage(SyncPhase.Scanning,"首次索引中",0,true);
        Check(progress.Snapshot().FormatSummary().Contains("沒有待處理項目") && progress.Snapshot().FormatEta()=="");
        progress.RecordCompleted(1);
        Check(progress.Snapshot().DenominatorInvalidated);
        progress.BeginStage(SyncPhase.Idle,"");
        Check(!progress.Snapshot().IsActive && progress.Snapshot().Completed==0);
    }
}
