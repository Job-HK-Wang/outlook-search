using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OLS.Core
{
    public sealed class QueryCondition
    {
        public string Kind { get; }
        public string Value { get; }
        public int Start { get; }
        public int Length { get; }
        public long? FromUtc { get; }
        public long? ToUtc { get; }

        internal QueryCondition(string kind,string value,Match match,long? from = null,long? to = null)
        {
            Kind = kind;
            Value = value;
            Start = match.Index;
            Length = match.Length;
            FromUtc = from;
            ToUtc = to;
        }
    }

    public static class NaturalQueryParser
    {
        private const string Roles = @"(?<role>密件副本|副本給?|寄件者|來自|收件者|寄給|\b(?:from|to|cc|bcc)\b)\s*[:：]?\s*";
        private static readonly Regex Tokens = new Regex(
            @"""[^""]*(?:""|$)|「[^」]*(?:」|$)|(?<date>今天|昨天|本週|上週|上個月|近[0-9]{1,4}天|[0-9]{4}年[0-9]{1,2}月|\blast\s+month\b)|" +
            Roles + @"(?<person>[\p{L}0-9_.+@-]+)|(?:(?:附件|附檔)(?:名)?\s*[:：]\s*(?<file>[^\s，、,]+)|(?<has>有附件|有附檔)|有\s*(?<ext>pdf|xlsx?|docx?|pptx?|zip)\b|(?<![\w./-])\.(?<ext>[a-z0-9]{1,8})\b)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        public static (string Original,string Text,IReadOnlyList<QueryCondition> Conditions) Parse(
            string input,DateTimeOffset now,TimeZoneInfo zone)
        {
            var conditions = new List<QueryCondition>();
            var text = new StringBuilder();
            int end = 0;
            foreach (Match m in Tokens.Matches(input))
            {
                QueryCondition condition;
                if (m.Groups["date"].Success)
                {
                    if (!DateRange(m.Value,TimeZoneInfo.ConvertTime(now,zone).Date,out var from,out var until)) continue;
                    long Epoch(DateTime day) => new DateTimeOffset(TimeZoneInfo.ConvertTimeToUtc(day,zone)).ToUnixTimeSeconds();
                    condition = new QueryCondition("date",m.Value,m,Epoch(from),Epoch(until));
                }
                else if (m.Groups["role"].Success)
                {
                    string role = m.Groups["role"].Value.ToLowerInvariant();
                    switch (role)
                    {
                        case "密件副本": role = "bcc"; break;
                        case "副本": case "副本給": role = "cc"; break;
                        case "寄件者": case "來自": role = "from"; break;
                        case "收件者": case "寄給": role = "to"; break;
                    }
                    condition = new QueryCondition(role,m.Groups["person"].Value,m);
                }
                else if (m.Groups["has"].Success) condition = new QueryCondition("has_attachment","true",m);
                else if (m.Groups["ext"].Success || m.Groups["file"].Success)
                    condition = new QueryCondition("attachment",m.Groups["ext"].Success ? "." + m.Groups["ext"].Value.ToLowerInvariant() : m.Groups["file"].Value,m);
                else continue;
                text.Append(input,end,m.Index-end).Append(' ');
                end = m.Index+m.Length;
                conditions.Add(condition);
            }
            text.Append(input,end,input.Length-end);
            string residual = text.ToString().Trim(' ','\t','，','、',',');
            if (conditions.Count > 0)
            {
                residual = Regex.Replace(residual,@"^(?:幫我查|找)\s*|\s*的信$","").Trim();
                if (Regex.IsMatch(residual,@"^[\s，、,]*$")) residual = "";
            }
            return (input,residual,conditions);
        }

        private static bool DateRange(string token,DateTime day,out DateTime from,out DateTime until)
        {
            from = day;
            until = day.AddDays(1);
            if (token == "今天") return true;
            if (token == "昨天") { from = day.AddDays(-1); until = day; }
            else if (token == "本週" || token == "上週")
            {
                from = day.AddDays(-(((int)day.DayOfWeek+6)%7) - (token == "上週" ? 7 : 0));
                until = from.AddDays(7);
            }
            else if (token[0] == '近')
            {
                int days = int.Parse(token.Substring(1,token.Length-2),CultureInfo.InvariantCulture);
                if (days == 0) return false;
                from = until.AddDays(-days);
            }
            else if (char.IsDigit(token[0]))
            {
                if (!DateTime.TryParseExact(token,"yyyy年M月",CultureInfo.InvariantCulture,DateTimeStyles.None,out from)
                    || from.Year == 9999 && from.Month == 12) return false;
                until = from.AddMonths(1);
            }
            else { until = new DateTime(day.Year,day.Month,1); from = until.AddMonths(-1); }
            return true;
        }
    }
}
