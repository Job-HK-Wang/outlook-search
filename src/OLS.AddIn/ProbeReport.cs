using System;
using System.IO;
using System.Runtime.Serialization.Json;

namespace OLS.AddIn
{
    internal sealed class ProbeSecurityAbortException : Exception
    {
        internal ProbeSecurityAbortException(int code) { HResult = code; }
    }

    public sealed class ProbeReport
    {
        public int scanned, nonMail, allowed, pending, restricted, unreadable, located;
        public long elapsedMs, startupHandlerMs;
        public string outcome, errorCode, errorOperation;

        internal string Finish()
        {
            if (outcome == null)
                outcome = allowed == 0 ? "no_allowed_mail" :
                    located != allowed || elapsedMs > 120000 ? "threshold_failed" :
                    scanned == 500 && allowed == 500 ? "passed_500" : "passed_mixed";
            string directory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OutlookLocalSearch","ProbeReports");
            Directory.CreateDirectory(directory);
            using (var stream = new FileStream(Path.Combine(directory,Guid.NewGuid().ToString("N")+".json"),
                FileMode.CreateNew,FileAccess.Write,FileShare.None))
                new DataContractJsonSerializer(typeof(ProbeReport)).WriteObject(stream,this);
            string status;
            switch (outcome)
            {
                case "passed_500": status = "通過（500/500）"; break;
                case "passed_mixed": status = $"通過（混合樣本 {located}/{allowed}）"; break;
                case "no_allowed_mail": status = "未驗收：零封允許索引"; break;
                case "security_abort": status = "使用者拒絕或原則攔截存取，探測已中止"; break;
                case "failed": status = "探測中止 " + errorCode; break;
                case "cancelled": status = "探測已取消"; break;
                default: status = "未達門檻"; break;
            }
            if (scanned < 500 && (outcome.StartsWith("passed_") || outcome == "no_allowed_mail" || outcome == "threshold_failed"))
                status += $"。收件匣不足 500 項（實掃 {scanned} 項）";
            return $"{status}\n掃描 {scanned}，非郵件 {nonMail}，允許 {allowed}，待確認 {pending}，受限 {restricted}，無法讀取 {unreadable}，原信定位 {located}，耗時 {elapsedMs} ms。";
        }
    }
}
