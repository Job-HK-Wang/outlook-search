using System;
using System.Reflection;
using OLS.AddIn;

internal static class SyncGovernorCheck
{
    internal static void Run(Assembly assembly)
    {
        const BindingFlags members = BindingFlags.Instance | BindingFlags.NonPublic;
        Type type = assembly.GetType("OLS.AddIn.SyncResourceGovernor", true);
        long now = 0;
        bool foreground = false, pressure = false;
        object governor = type.GetConstructors(members)[0].Invoke(new object[]
        {
            new Func<bool>(() => foreground),
            new Func<bool>(() => pressure),
            new Func<long>(() => now)
        });
        var current = type.GetMethod("Current", members);
        var interaction = type.GetMethod("NoteInteraction", members);
        var syncActivity = type.GetMethod("NoteSyncActivity", members);
        var observe = type.GetMethod("ObserveSlice", members);

        void Expect(bool synchronizing, string mode, int slice, int batch, int delay)
        {
            object budget = current.Invoke(governor, new object[] { synchronizing });
            object Value(string name) => budget.GetType().GetField(name, members).GetValue(budget);
            if (Value("Mode").ToString() != mode || (int)Value("SliceMilliseconds") != slice ||
                (int)Value("BatchSize") != batch || (int)Value("BatchDelayMilliseconds") != delay)
                throw new InvalidOperationException("Incorrect synchronization budget for " + mode);
        }

        Expect(true, "Balanced", 40, 50, 0);
        observe.Invoke(governor, new object[] { 57d, 40 });
        Expect(true, "Balanced", 40, 50, 0);
        observe.Invoke(governor, new object[] { 71d, 40 });
        Expect(true, "Balanced", 35, 25, 0);
        now = 5000;
        Expect(true, "Balanced", 40, 50, 0);

        foreground = true;
        now += 250;
        Expect(true, "Throttled", 20, 20, 150);
        interaction.Invoke(governor, null);
        Expect(true, "Interactive", 10, 15, 400);
        now += 4999;
        Expect(true, "Interactive", 10, 15, 400);
        now++;
        Expect(true, "Throttled", 20, 20, 150);

        foreground = false;
        pressure = true;
        now += 2500;
        Expect(true, "Throttled", 15, 15, 300);
        pressure = false;
        now = 95249;
        Expect(false, "Balanced", 40, 50, 0);
        now++;
        Expect(false, "Parked", 40, 50, 0);
        Expect(true, "Balanced", 40, 50, 0);
        syncActivity.Invoke(governor, null);
        Expect(false, "Balanced", 40, 50, 0);

        now += 90000;
        Expect(false, "Parked", 40, 50, 0);
        foreground = true;
        interaction.Invoke(governor, null);
        Expect(false, "Interactive", 10, 15, 400);
        foreground = false;
        now += 250;
        Expect(false, "Balanced", 40, 50, 0);

        var completePass = type.GetMethod("CompletePass", members);
        var nextPoll = type.GetProperty("NextPollMilliseconds", members);
        void ExpectPoll(int milliseconds)
        {
            if ((int)nextPoll.GetValue(governor) != milliseconds)
                throw new InvalidOperationException("Incorrect interval after a completed synchronization pass.");
        }
        ExpectPoll(60000);
        completePass.Invoke(governor, new object[] { true });
        ExpectPoll(120000);
        interaction.Invoke(governor, null);
        ExpectPoll(120000);
        completePass.Invoke(governor, new object[] { true });
        completePass.Invoke(governor, new object[] { true });
        ExpectPoll(180000);
        completePass.Invoke(governor, new object[] { false });
        ExpectPoll(60000);
        completePass.Invoke(governor, new object[] { true });
        syncActivity.Invoke(governor, null);
        ExpectPoll(60000);

        CheckWatermarks(assembly,members);

        Type histogramType = assembly.GetType("OLS.AddIn.SyncSliceHistogram", true);
        object histogram = Activator.CreateInstance(histogramType, true);
        var sample = histogramType.GetMethod("Observe", members);
        var percentile = histogramType.GetProperty("P95UpperMilliseconds", members);
        for (int i = 0; i < 19; i++) sample.Invoke(histogram, new object[] { 24.1d });
        sample.Invoke(histogram, new object[] { 1004.5d });
        if ((double)percentile.GetValue(histogram) != 25)
            throw new InvalidOperationException("The histogram rounded the percentile down or included the lone outlier.");
        sample.Invoke(histogram, new object[] { 1012d });
        sample.Invoke(histogram, new object[] { 1003d });
        if ((double)percentile.GetValue(histogram) != 1012)
            throw new InvalidOperationException("The histogram lost the bound when the percentile landed in the overflow bucket.");
    }

    private static void CheckWatermarks(Assembly assembly,BindingFlags members)
    {
        Type type = assembly.GetType("OLS.AddIn.SyncWatermarks", true);
        object watermarks = Activator.CreateInstance(type,true);
        var folder = new PaneArgs { StoreId="fixture",FolderEntryId="inbox",FolderPath="/inbox",WatermarkUtc=180 };
        object Call(string method,params object[] args) => type.GetMethod(method,members).Invoke(watermarks,args);
        void Expect(long? durable,long? target)
        {
            long? effective = (long?)Call("Effective",folder,durable);
            if (effective != target) throw new InvalidOperationException("Unverified scan advanced the effective folder watermark.");
        }
        Expect(120,120);
        Call("DelayPersistence",folder,120L);
        Expect(120,120);
        Call("CompletePass",true);
        Expect(120,180);
        folder.WatermarkUtc=240;
        Call("DelayPersistence",folder,120L);
        Call("CompletePass",false);
        Expect(120,180);
        Call("DelayPersistence",folder,120L);
        Call("Persisted",folder);
        Call("CompletePass",true);
        Expect(130,130);
        Call("DelayPersistence",folder,130L);
        Call("CompletePass",true);
        Expect(null,null);
        Expect(130,130);
        Call("DelayPersistence",folder,130L);
        Call("CompletePass",true);
        folder.FolderPath="/moved/inbox";
        Expect(130,130);
        Call("DelayPersistence",folder,130L);
        Call("CompletePass",true);
        Call("ForgetStore","fixture");
        Expect(130,130);
    }
}
