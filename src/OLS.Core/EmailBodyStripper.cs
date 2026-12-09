using System;
using System.Collections.Generic;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace OLS.Core
{
    public static class EmailBodyStripper
    {
        public const int Version = 2;

        private static readonly Regex Tags = new Regex(@"<!--[\s\S]*?-->|</?(?<tag>[a-z][\w:-]*)\b(?:[^>""']|""[^""]*""|'[^']*')*>",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(150));
        private static readonly Regex ReplyHeader = new Regex(@"^(?:-{2,}\s*(?:Original Message|原始郵件|原始信件)\s*-{2,}|On .+ wrote:)$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex Sender = new Regex(@"^(?:From|寄件者)\s*[:：]",RegexOptions.IgnoreCase);
        private static readonly Regex Sent = new Regex(@"^(?:Sent|Date|傳送時間|寄件日期|寄件時間)\s*[:：]",RegexOptions.IgnoreCase);

        public static (string BodyTop,string BodyQuoted) Strip(string? plainText,string? html = null)
        {
            if (!string.IsNullOrWhiteSpace(html))
            {
                try
                {
                    var parts = Html(html!);
                    if (parts.BodyTop.Length + parts.BodyQuoted.Length > 0) return parts;
                }
                catch (RegexMatchTimeoutException) { /* Use the plain representation. */ }
            }
            return Plain(plainText ?? "");
        }

        private static (string BodyTop,string BodyQuoted) Html(string html)
        {
            var top = new StringBuilder();
            var quoted = new StringBuilder();
            var stack = new List<(string Tag,bool Quote,bool Hidden)>();
            int offset = 0;
            bool quote = false, hidden = false;
            foreach (Match match in Tags.Matches(html))
            {
                var target = quote ? quoted : top;
                if (!hidden && match.Index > offset)
                    target.Append(WebUtility.HtmlDecode(html.Substring(offset,match.Index-offset)));
                offset = match.Index + match.Length;
                string tag = match.Groups["tag"].Value.ToLowerInvariant();
                if (tag.Length == 0) continue;
                if (!hidden) AppendHtmlBoundary(target, tag);
                if (match.Value[1] == '/')
                {
                    for (int i=stack.Count-1;i>=0;i--)
                    {
                        var parent = stack[i];
                        if (parent.Tag != tag) continue;
                        quote = parent.Quote;
                        hidden = parent.Hidden;
                        stack.RemoveRange(i,stack.Count-i);
                        break;
                    }
                }
                else if (!match.Value.EndsWith("/>",StringComparison.Ordinal) &&
                    "|br|hr|img|link|meta|input|area|base|col|embed|param|source|track|wbr|".IndexOf("|"+tag+"|",StringComparison.Ordinal)<0)
                {
                    if (stack.Count >= 256) return (string.Empty,string.Empty);
                    stack.Add((tag,quote,hidden));
                    hidden |= tag == "head" || tag == "style" || tag == "script";
                    quote |= tag == "blockquote";
                }
            }
            if (!hidden) (quote ? quoted : top).Append(WebUtility.HtmlDecode(html.Substring(offset)));
            var split = Plain(top.ToString());
            return (split.BodyTop,(split.BodyQuoted+"\n"+quoted).Trim());
        }

        private static void AppendHtmlBoundary(StringBuilder target, string tag)
        {
            if (tag == "br")
            {
                target.AppendLine();
                return;
            }
            if (target.Length == 0) return;
            char last = target[target.Length - 1];
            switch (tag)
            {
                case "td": case "th":
                    if (!char.IsWhiteSpace(last)) target.Append(' ');
                    break;
                case "p": case "div": case "li": case "tr": case "blockquote":
                case "h1": case "h2": case "h3": case "h4": case "h5": case "h6":
                case "hr": case "dt": case "dd": case "caption": case "pre":
                case "section": case "article": case "header": case "footer":
                    if (last != '\n' && last != '\r') target.AppendLine();
                    break;
            }
        }

        private static (string BodyTop,string BodyQuoted) Plain(string text)
        {
            var top = new StringBuilder();
            var quoted = new StringBuilder();
            string[] lines = text.Replace("\r\n","\n").Replace('\r','\n').Split('\n');
            bool history = false;
            for (int i=0;i<lines.Length;i++)
            {
                string line = lines[i].Trim();
                if (ReplyHeader.IsMatch(line)) history = true;
                if (Sender.IsMatch(line))
                {
                    int next = i+1;
                    while (next < lines.Length && lines[next].Trim().Length == 0) next++;
                    if (next < lines.Length && Sent.IsMatch(lines[next].Trim())) history = true;
                }
                bool prefixed = line.StartsWith(">",StringComparison.Ordinal);
                // In >-prefixed exchanges unprefixed lines can be the author's inline reply.
                if (prefixed) history = false;
                if (!history && lines[i] == "-- ")
                {
                    while (i+1 < lines.Length && !ReplyHeader.IsMatch(lines[i+1].Trim()) && !Sender.IsMatch(lines[i+1].Trim())) i++;
                    continue;
                }
                (history || prefixed ? quoted : top).AppendLine(lines[i]);
            }
            return (top.ToString().Trim(),quoted.ToString().Trim());
        }
    }
}
