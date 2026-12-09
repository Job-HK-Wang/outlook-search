using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace OLS.Core
{
    public readonly struct MailSearchToken
    {
        internal MailSearchToken(string term, int start, int length)
        {
            Term = term;
            Start = start;
            Length = length;
        }

        public string Term { get; }
        public int Start { get; }
        public int Length { get; }
    }

    public sealed class MailTextTokens
    {
        internal MailTextTokens(List<MailSearchToken> text, List<MailSearchToken> codeKeys, List<MailSearchToken> cjkUnigrams)
        {
            Text = text.AsReadOnly();
            CodeKeys = codeKeys.AsReadOnly();
            CjkUnigrams = cjkUnigrams.AsReadOnly();
        }

        public IReadOnlyList<MailSearchToken> Text { get; }
        public IReadOnlyList<MailSearchToken> CodeKeys { get; }
        public IReadOnlyList<MailSearchToken> CjkUnigrams { get; }
    }

    public sealed class MailSearchIndexFields
    {
        // The ASCII tokenizer preserves the pre-segmented non-ASCII tokens and only folds ASCII case.
        public const string CreateFtsTableSql =
            "CREATE VIRTUAL TABLE mail_fts USING fts5(subject_tokens, body_tokens, code_keys, cjk_unigrams, " +
            "detail=full, tokenize='ascii');";

        public MailSearchIndexFields(string? subject, string? body)
        {
            Subject = MailTextTokenizer.Tokenize(subject);
            Body = MailTextTokenizer.Tokenize(body);
        }

        public MailTextTokens Subject { get; }
        public MailTextTokens Body { get; }
        public string SubjectTokens => Join(Subject.Text);
        public string BodyTokens => Join(Body.Text);
        public string CodeKeys => Join(Subject.CodeKeys.Concat(Body.CodeKeys));
        public string CjkUnigrams => Join(Subject.CjkUnigrams.Concat(Body.CjkUnigrams));

        private static string Join(IEnumerable<MailSearchToken> tokens) => string.Join(" ", tokens.Select(token => token.Term));
    }

    public static class MailTextTokenizer
    {
        public const int Version = 1;

        public static string Fold(string value) => UnicodeSearchData.Fold(value);

        public static MailTextTokens Tokenize(string? value)
        {
            var input = new SearchText(value ?? string.Empty);
            var tokens = new List<MailSearchToken>(input.Parts.Count);
            var cjk = new List<MailSearchToken>();
            if (input.Parts.Count == 0)
                return new MailTextTokens(tokens, new List<MailSearchToken>(), cjk);

            foreach (var part in input.Parts)
            {
                if (!part.IsCjk)
                {
                    tokens.Add(new MailSearchToken(input.ValueOf(part), part.Start, part.Length));
                    continue;
                }

                for (int start = part.Start; start < part.End;)
                {
                    int width = SearchText.ReadScalar(input.Folded, start, out _);
                    cjk.Add(new MailSearchToken(input.Folded.Substring(start, width), start, width));
                    int next = start + width;
                    int length = next < part.End ? width + SearchText.ReadScalar(input.Folded, next, out _) : width;
                    tokens.Add(new MailSearchToken(input.Folded.Substring(start, length), start, length));
                    start = next;
                }
            }

            return new MailTextTokens(tokens, input.ReadCodeKeys().ToList(), cjk);
        }
    }

    internal sealed class SearchText
    {
        internal SearchText(string value)
        {
            Folded = UnicodeSearchData.Fold(value);
            Parts = ReadParts(Folded);
        }

        internal string Folded { get; }
        internal List<Part> Parts { get; }

        internal string ValueOf(Part part) => Folded.Substring(part.Start, part.Length);

        internal IEnumerable<MailSearchToken> ReadCodeKeys()
        {
            for (int i = 0; i < Parts.Count;)
            {
                int end = CodeChainEnd(i, out bool hasDigit);
                if (end - i > 1 && hasDigit)
                {
                    var key = new StringBuilder();
                    for (int part = i; part < end; part++)
                        key.Append(Folded, Parts[part].Start, Parts[part].Length);
                    int start = Parts[i].Start;
                    yield return new MailSearchToken(key.ToString(), start, Parts[end - 1].End - start);
                }
                i = end;
            }
        }

        internal int CodeChainEnd(int start, out bool hasDigit)
        {
            int end = start + 1;
            if (!IsAsciiAlnum(Folded, Parts[start], out hasDigit)) return end;
            while (end < Parts.Count && Parts[end].Start == Parts[end - 1].End + 1 &&
                IsCodeSeparator(Folded[Parts[end - 1].End]) && IsAsciiAlnum(Folded, Parts[end], out bool nextDigit))
            {
                hasDigit |= nextDigit;
                end++;
            }
            return end;
        }

        internal static bool IsAsciiAlnum(string value, Part part, out bool hasDigit)
        {
            hasDigit = false;
            for (int i = part.Start; i < part.End; i++)
            {
                char c = value[i];
                if (c >= '0' && c <= '9') hasDigit = true;
                else if (c < 'a' || c > 'z') return false;
            }
            return true;
        }

        internal static bool IsCodeSeparator(char value) => value == '-' || value == '_' || value == '/' || value == '.';

        private static List<Part> ReadParts(string value)
        {
            var parts = new List<Part>();
            for (int i = 0; i < value.Length;)
            {
                int start = i;
                i += ReadScalar(value, i, out var scalar);
                bool cjk = UnicodeSearchData.IsCjk(scalar);
                if (!cjk && !UnicodeSearchData.IsWord(scalar)) continue;
                while (i < value.Length)
                {
                    int width = ReadScalar(value, i, out scalar);
                    bool nextCjk = UnicodeSearchData.IsCjk(scalar);
                    if (nextCjk != cjk || !nextCjk && !UnicodeSearchData.IsWord(scalar)) break;
                    i += width;
                }
                parts.Add(new Part(start, i - start, cjk));
            }
            return parts;
        }

        internal static int ReadScalar(string value, int start, out int scalar)
        {
            scalar = value[start];
            if (scalar < 0xd800 || scalar > 0xdbff || start + 1 >= value.Length) return 1;
            int low = value[start + 1];
            if (low < 0xdc00 || low > 0xdfff) return 1;
            scalar = 0x10000 + ((scalar - 0xd800) << 10) + (low - 0xdc00);
            return 2;
        }

        internal readonly struct Part
        {
            internal Part(int start, int length, bool isCjk)
            {
                Start = start;
                Length = length;
                IsCjk = isCjk;
            }

            internal int Start { get; }
            internal int Length { get; }
            internal int End => Start + Length;
            internal bool IsCjk { get; }
        }
    }

    internal static class UnicodeSearchData
    {
        private static readonly Dictionary<int, int> CaseFolds = new Dictionary<int, int>();
        private static readonly Dictionary<int, int> Simplified = new Dictionary<int, int>();
        private static readonly Range[] Word;
        private static readonly Range[] Cjk;
        private static readonly Range[] Space;

        static UnicodeSearchData()
        {
            using var resource = typeof(UnicodeSearchData).Assembly
                .GetManifestResourceStream("OLS.Core.SearchData.Unicode-17.0.0.txt")
                ?? throw new InvalidOperationException("Missing tokenizer Unicode data.");
            using var reader = new StreamReader(resource);
            var word = new List<Range>();
            var cjk = new List<Range>();
            var space = new List<Range>();
            string? line;
            while ((line = reader.ReadLine()) != null)
            {
                if (line.Length == 0 || line[0] == '#') continue;
                string[] columns = line.Split(' ');
                int first = Convert.ToInt32(columns[1], 16);
                int second = Convert.ToInt32(columns[2], 16);
                switch (columns[0])
                {
                    case "w": word.Add(new Range(first, second)); break;
                    case "c": cjk.Add(new Range(first, second)); break;
                    case "s": space.Add(new Range(first, second)); break;
                    case "f": CaseFolds.Add(first, second); break;
                    case "t": Simplified.Add(first, second); break;
                    default: throw new InvalidOperationException("Invalid tokenizer Unicode data.");
                }
            }
            Word = word.ToArray();
            Cjk = cjk.ToArray();
            Space = space.ToArray();
        }

        internal static bool IsCjk(int scalar) => scalar >= 0x1100 && Contains(Cjk, scalar);

        internal static bool IsWord(int scalar)
        {
            if (scalar < 128) return scalar >= 'a' && scalar <= 'z' || scalar >= '0' && scalar <= '9';
            return Contains(Word, scalar);
        }

        internal static bool IsSpace(int scalar) => Contains(Space, scalar);

        internal static string Fold(string value)
        {
            char[]? buffer = null;
            for (int i = 0; i < value.Length;)
            {
                int width = SearchText.ReadScalar(value, i, out int scalar);
                int folded = scalar;
                // Fold the fullwidth ASCII forms and ideographic space without moving UTF-16 offsets.
                if (folded >= 0xff01 && folded <= 0xff5e) folded -= 0xfee0;
                else if (folded == 0x3000) folded = ' ';
                if (folded >= 'A' && folded <= 'Z') folded += 'a' - 'A';
                else if (folded >= 128 && CaseFolds.TryGetValue(folded, out int lower)) folded = lower;
                if (folded >= 0x2e80 && Simplified.TryGetValue(folded, out int simplified)) folded = simplified;
                if (folded != scalar)
                {
                    buffer ??= value.ToCharArray();
                    if (width == 1) buffer[i] = (char)folded;
                    else
                    {
                        folded -= 0x10000;
                        buffer[i] = (char)(0xd800 + (folded >> 10));
                        buffer[i + 1] = (char)(0xdc00 + (folded & 0x3ff));
                    }
                }
                i += width;
            }
            return buffer == null ? value : new string(buffer);
        }

        private static bool Contains(Range[] ranges, int scalar)
        {
            int first = 0;
            int last = ranges.Length - 1;
            while (first <= last)
            {
                int middle = first + (last - first) / 2;
                var range = ranges[middle];
                if (scalar < range.First) last = middle - 1;
                else if (scalar > range.Last) first = middle + 1;
                else return true;
            }
            return false;
        }

        private readonly struct Range
        {
            internal Range(int first, int last)
            {
                First = first;
                Last = last;
            }

            internal int First { get; }
            internal int Last { get; }
        }
    }
}
