using System;
using System.Collections.Generic;
using System.Linq;

namespace OLS.Core
{
    public enum MailSearchField { Subject, Body }

    public readonly struct MailSearchHit
    {
        internal MailSearchHit(MailSearchField field, int start, int length)
        {
            Field = field;
            Start = start;
            Length = length;
        }

        public MailSearchField Field { get; }
        public int Start { get; }
        public int Length { get; }
    }

    /// <summary>Translates user text into a parameter value for mail_fts MATCH and verifies the candidate text.</summary>
    public sealed class MailSearchQuery
    {
        private const string TextColumns = "{subject_tokens body_tokens}";
        private readonly Clause[] _clauses;

        private MailSearchQuery(Clause[] clauses)
        {
            _clauses = clauses;
            MatchExpression = string.Join(" AND ", clauses.Select(clause => clause.MatchExpression));
        }

        public string MatchExpression { get; }
        public bool IsEmpty => _clauses.Length == 0;

        public static MailSearchQuery Parse(string? value)
        {
            if (value != null && value.Length > 1024)
                throw new ArgumentException("Search text exceeds 1024 UTF-16 code units.", nameof(value));

            return new MailSearchQuery(ReadClauses(UnicodeSearchData.Fold(value ?? string.Empty)).ToArray());
        }

        /// <summary>Returns a necessary FTS candidate for a literal subject substring, when available.</summary>
        public static string? SubjectSubstringCandidate(string foldedSubject)
        {
            int previousCjk = -1;
            for (int start = 0; start < foldedSubject.Length;)
            {
                int end = start + SearchText.ReadScalar(foldedSubject, start, out int scalar);
                bool cjk = UnicodeSearchData.IsCjk(scalar);
                if (cjk && previousCjk >= 0)
                {
                    // Every occurrence of the literal substring in a subject includes this indexed pair.
                    return "subject_tokens : " + Quote(foldedSubject.Substring(previousCjk, end - previousCjk));
                }
                previousCjk = cjk ? start : -1;
                start = end;
            }
            return null;
        }

        private static string Quote(string value) => "\"" + value.Replace("\"", "\"\"") + "\"";

        /// <summary>Returns original UTF-16 ranges, or an empty list if any query clause is missing.</summary>
        public IReadOnlyList<MailSearchHit> Confirm(string? subject, string? body)
        {
            if (IsEmpty) return Array.Empty<MailSearchHit>();
            var subjectText = new SearchText(subject ?? string.Empty);
            var bodyText = new SearchText(body ?? string.Empty);
            var hits = new List<MailSearchHit>();
            foreach (var clause in _clauses)
            {
                int before = hits.Count;
                clause.AppendMatches(subjectText, MailSearchField.Subject, hits);
                clause.AppendMatches(bodyText, MailSearchField.Body, hits);
                if (before == hits.Count) return Array.Empty<MailSearchHit>();
            }
            return hits.OrderBy(hit => hit.Field).ThenBy(hit => hit.Start).ThenBy(hit => hit.Length)
                .GroupBy(hit => (hit.Field, hit.Start, hit.Length)).Select(group => group.First()).ToArray();
        }

        private static IEnumerable<Clause> ReadClauses(string text)
        {
            for (int start = 0; start < text.Length;)
            {
                int open = text.IndexOf('"', start);
                int end = open >= 0 ? open : text.Length;
                foreach (var clause in ReadUnquotedClauses(text.Substring(start, end - start))) yield return clause;
                if (open < 0) yield break;

                int close = text.IndexOf('"', open + 1);
                if (close < 0)
                {
                    foreach (var clause in ReadUnquotedClauses(text.Substring(open + 1))) yield return clause;
                    yield break;
                }

                var phrase = new SearchText(text.Substring(open + 1, close - open - 1));
                if (phrase.Parts.Count > 0)
                    yield return new Clause(phrase, 0, phrase.Parts.Count, isQuoted: true);
                start = close + 1;
            }
        }

        private static IEnumerable<Clause> ReadUnquotedClauses(string text)
        {
            var words = new SearchText(text);
            for (int start = 0; start < words.Parts.Count;)
            {
                int end = words.CodeChainEnd(start, out _);
                yield return new Clause(words, start, end - start, isQuoted: false);
                start = end;
            }
        }

        private sealed class Clause
        {
            private readonly string[] _terms;
            private readonly bool[] _cjk;
            private readonly string[] _gaps;
            private readonly bool _modelGaps;
            private readonly bool _allowSpaceForLetterChain;
            private readonly string? _compactCode;

            internal Clause(SearchText source, int start, int count, bool isQuoted)
            {
                _terms = new string[count];
                _cjk = new bool[count];
                _gaps = new string[count - 1];
                bool ascii = true;
                bool hasDigit = false;
                bool modelGaps = true;
                bool hasSeparator = false;
                for (int i = 0; i < count; i++)
                {
                    var part = source.Parts[start + i];
                    _terms[i] = source.ValueOf(part);
                    _cjk[i] = part.IsCjk;
                    ascii &= SearchText.IsAsciiAlnum(source.Folded, part, out bool digit);
                    hasDigit |= digit;
                    if (i == 0) continue;
                    int previousEnd = source.Parts[start + i - 1].End;
                    string gap = source.Folded.Substring(previousEnd, part.Start - previousEnd);
                    _gaps[i - 1] = gap;
                    bool separator = gap.Length == 1 && SearchText.IsCodeSeparator(gap[0]);
                    hasSeparator |= separator;
                    modelGaps &= separator || IsWhitespace(gap, 0, gap.Length);
                }
                bool strictSeparator = isQuoted && hasSeparator;
                _modelGaps = !strictSeparator && ascii && hasDigit && modelGaps;
                _allowSpaceForLetterChain = !isQuoted && ascii && !hasDigit && hasSeparator;
                if (_modelGaps && (count == 1 || hasSeparator)) _compactCode = string.Concat(_terms);
                MatchExpression = BuildMatchExpression();
            }

            internal string MatchExpression { get; }

            private string BuildMatchExpression()
            {
                string expression;
                if (!_cjk.Any(cjk => cjk))
                    expression = TextColumns + " : " + Quote(string.Join(" ", _terms));
                else
                {
                    // CJK terms at the edges of a mixed phrase may end or start inside a longer run.
                    // Match each term as a candidate and check adjacency in the source text.
                    var clauses = _terms.Select((term, index) => _cjk[index] ? CjkMatch(term) : TextColumns + " : " + Quote(term));
                    expression = string.Join(" AND ", clauses);
                    if (_terms.Length > 1) expression = "(" + expression + ")";
                }

                if (_compactCode == null) return expression;
                string key = Quote(_compactCode);
                if (_terms.Length > 1) expression += " OR " + TextColumns + " : " + key;
                return "(" + expression + " OR code_keys : " + key + ")";
            }

            private static string CjkMatch(string term)
            {
                if (SearchText.ReadScalar(term, 0, out _) == term.Length)
                    return "cjk_unigrams : " + Quote(term);

                var bigrams = new List<string>();
                for (int i = 0; i < term.Length;)
                {
                    int next = i + SearchText.ReadScalar(term, i, out _);
                    if (next == term.Length) break;
                    int end = next + SearchText.ReadScalar(term, next, out _);
                    bigrams.Add(term.Substring(i, end - i));
                    i = next;
                }
                return TextColumns + " : " + Quote(string.Join(" ", bigrams));
            }

            internal void AppendMatches(SearchText source, MailSearchField field, List<MailSearchHit> hits)
            {
                if (_terms.Length == 1 && _cjk[0])
                {
                    AppendCjkMatches(source, field, hits);
                    return;
                }

                for (int i = 0; i < source.Parts.Count; i++)
                {
                    var part = source.Parts[i];
                    if (_terms.Length > 1 && _compactCode != null && !part.IsCjk &&
                        EqualsAt(source.Folded, part.Start, part.Length, _compactCode))
                    {
                        hits.Add(new MailSearchHit(field, part.Start, part.Length));
                    }
                    else if (i + _terms.Length <= source.Parts.Count && TryMatchPhrase(source, i, out int start, out int end))
                    {
                        hits.Add(new MailSearchHit(field, start, end - start));
                    }
                }

                if (_terms.Length == 1 && _compactCode != null)
                {
                    foreach (var key in source.ReadCodeKeys())
                    {
                        if (string.Equals(key.Term, _compactCode, StringComparison.Ordinal))
                            hits.Add(new MailSearchHit(field, key.Start, key.Length));
                    }
                }
            }

            private void AppendCjkMatches(SearchText source, MailSearchField field, List<MailSearchHit> hits)
            {
                string term = _terms[0];
                foreach (var part in source.Parts)
                {
                    if (!part.IsCjk) continue;
                    int start = part.Start;
                    while (part.End - start >= term.Length)
                    {
                        int match = source.Folded.IndexOf(term, start, part.End - start, StringComparison.Ordinal);
                        if (match < 0) break;
                        hits.Add(new MailSearchHit(field, match, term.Length));
                        start = match + SearchText.ReadScalar(source.Folded, match, out _);
                    }
                }
            }

            private bool TryMatchPhrase(SearchText source, int index, out int start, out int end)
            {
                start = 0;
                end = 0;
                for (int i = 0; i < _terms.Length; i++)
                {
                    var part = source.Parts[index + i];
                    string term = _terms[i];
                    if (part.IsCjk != _cjk[i] || part.Length < term.Length) return false;

                    // A leading CJK phrase segment can be a suffix of the source run. A trailing one can be a prefix.
                    int termStart = part.Start;
                    if (part.Length != term.Length)
                    {
                        if (!part.IsCjk || _terms.Length == 1) return false;
                        if (i == 0) termStart = part.End - term.Length;
                        else if (i != _terms.Length - 1) return false;
                    }
                    if (!EqualsAt(source.Folded, termStart, term.Length, term)) return false;
                    if (i == 0) start = termStart;
                    else if (!GapsMatch(source.Folded, end, termStart - end, _gaps[i - 1])) return false;
                    end = termStart + term.Length;
                }
                return true;
            }

            private bool GapsMatch(string text, int start, int length, string expected)
            {
                if (EqualsAt(text, start, length, expected)) return true;
                bool sourceWhitespace = IsWhitespace(text, start, length);
                if (_modelGaps)
                    return sourceWhitespace || length == 1 && SearchText.IsCodeSeparator(text[start]);
                return sourceWhitespace && (_allowSpaceForLetterChain || IsWhitespace(expected, 0, expected.Length));
            }

            private static bool EqualsAt(string value, int start, int length, string expected) =>
                length == expected.Length && string.CompareOrdinal(value, start, expected, 0, length) == 0;

            private static bool IsWhitespace(string text, int start, int length)
            {
                if (length == 0) return false;
                for (int i = start; i < start + length;)
                {
                    i += SearchText.ReadScalar(text, i, out int scalar);
                    if (!UnicodeSearchData.IsSpace(scalar)) return false;
                }
                return true;
            }
        }
    }
}
