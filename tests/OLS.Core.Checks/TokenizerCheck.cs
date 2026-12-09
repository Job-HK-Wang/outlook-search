using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using OLS.Core;

internal static class TokenizerCheck
{
    private const int ExpectedVersion = 1;
    private const int SampleCount = 2000;
    private static readonly EncoderFixture[] Fixtures =
    {
        new EncoderFixture("中文安規驗收", "中文@0:2 文安@1:2 安规@2:2 规验@3:2 验收@4:2 收@5:1",
            cjk: "中@0:1 文@1:1 安@2:1 规@3:1 验@4:1 收@5:1"),
        new EncoderFixture("認證 / 认证", "认证@0:2 证@1:1 认证@5:2 证@6:1", cjk: "认@0:1 证@1:1 认@5:1 证@6:1"),
        new EncoderFixture("記憶體", "记忆@0:2 忆体@1:2 体@2:1", cjk: "记@0:1 忆@1:1 体@2:1"),
        new EncoderFixture("林", "林@0:1", cjk: "林@0:1"),
        new EncoderFixture("示例員", "示例@0:2 例员@1:2 员@2:1", cjk: "示@0:1 例@1:1 员@2:1"),
        new EncoderFixture("\U00020000林試", "\U00020000林@0:3 林试@2:2 试@3:1", cjk: "\U00020000@0:2 林@2:1 试@3:1"),
        new EncoderFixture("\U0001F600認證", "认证@2:2 证@3:1", cjk: "认@2:1 证@3:1"),
        new EncoderFixture("UL_62368-1", "ul@0:2 62368@3:5 1@9:1", "ul623681@0:10"),
        new EncoderFixture("M402/X90", "m402@0:4 x90@5:3", "m402x90@0:8"),
        new EncoderFixture("OLSDEMOX-M402-X90-REV2", "olsdemox@0:8 m402@9:4 x90@14:3 rev2@18:4", "olsdemoxm402x90rev2@0:22"),
        new EncoderFixture("MOD.2/3_X", "mod@0:3 2@4:1 3@6:1 x@8:1", "mod23x@0:9"),
        new EncoderFixture("Ｍ４０２／Ｘ９０", "m402@0:4 x90@5:3", "m402x90@0:8"),
        new EncoderFixture("A1..B2", "a1@0:2 b2@4:2"),
        new EncoderFixture("メール確認", "メー@0:2 ール@1:2 ル确@2:2 确认@3:2 认@4:1",
            cjk: "メ@0:1 ー@1:1 ル@2:1 确@3:1 认@4:1"),
        new EncoderFixture("I İ ı i", "i@0:1 İ@2:1 ı@4:1 i@6:1"),
        new EncoderFixture("Straẞe Σς", "straße@0:6 σσ@7:2"),
        new EncoderFixture("\U00010400e\u0301", "\U00010428e\u0301@0:4"),
        new EncoderFixture("A\ud800B", "a@0:1 b@2:1"),
        new EncoderFixture("安\t規", "安@0:1 规@2:1", cjk: "安@0:1 规@2:1"),
        new EncoderFixture("한글 시험", "한글@0:2 글@1:1 시험@3:2 험@4:1", cjk: "한@0:1 글@1:1 시@3:1 험@4:1")
    };

    private static readonly string[] Boundaries = { " ", "\t", "\r\n", "\u00a0", "\u3000", "：", "#", "(", "\U0001f4e8", "—" };

    internal static void Run(string cultureName)
    {
        Require(ContentHash.Compute("安規", "M402-X90") == "9bcdd90d839b6dafe68b25fbeeda0a199b0bcede93d680b32edd8e25dff4a1cb", "UTF-8 hash");
        Require(ContentHash.Compute("A\ud800B", "M402-X90") == "85f827c2c607fcf9e41baf0590ac32962d869d8b9316889d1fffd1ce4c6a2fd4", "isolated high surrogate");
        Require(ContentHash.Compute("A\udfffB", "M402-X90") == ContentHash.Compute("A\ufffdB", "M402-X90"), "isolated low surrogate");
        Require(ContentHash.Compute("A\ud800\ud800B", "") == ContentHash.Compute("A\ufffd\ufffdB", ""), "each isolated surrogate");
        Require(ContentHash.Compute("A\U0001f600B", "M402-X90") == "99460b30f711ac7f4fa12e97a892e41ee709fdd34293a758b3ce6cb7f28cf827", "supplementary code point");
        Require(ContentHash.Compute(null, "") == "a93b9a952468025b40abeda4f1557c80882323d32c25091d137fad0e371ce5a3", "empty fields");
        Require(ContentHash.Compute("ab", "c") != ContentHash.Compute("a", "bc"), "field boundaries");
        CultureInfo previous = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(cultureName);
        try
        {
            using var expectedStream = new MemoryStream();
            using var actualStream = new MemoryStream();
            using var expected = new BinaryWriter(expectedStream, new UTF8Encoding(false, true));
            using var actual = new BinaryWriter(actualStream, new UTF8Encoding(false, true));
            expected.Write(ExpectedVersion);
            actual.Write(MailTextTokenizer.Version);
            int count = 0;

            for (int i = 0; i < Fixtures.Length; i++)
            for (int prefix = 0; prefix < Boundaries.Length; prefix++)
            for (int suffix = 0; suffix < Boundaries.Length; suffix++)
            {
                var subject = new Input(Fixtures[i], prefix, suffix);
                var body = new Input(Fixtures[(i + 7) % Fixtures.Length], suffix, prefix);
                var fields = new MailSearchIndexFields(subject.Value, body.Value);
                WriteFields(expected, subject, body);
                WriteFields(actual, fields);
                count++;
            }

            expected.Flush();
            actual.Flush();
            string expectedHash = Hash(expectedStream);
            string actualHash = Hash(actualStream);
            Require(count == SampleCount && expectedHash == actualHash,
                $"Tokenizer corpus mismatch. Expected {expectedHash}, received {actualHash}.");
            CheckConfirmation();
            Console.WriteLine($"TOKENIZER_PASS|{MailTextTokenizer.Version}|{count}|{actualHash}|{Environment.Is64BitProcess}|{cultureName}");
        }
        finally { CultureInfo.CurrentCulture = previous; }
    }

    private static void CheckConfirmation()
    {
        Require(MailSearchQuery.Parse("💬 / -").IsEmpty, "A punctuation-only query was converted to MATCH.");
        var simplified = MailSearchQuery.Parse("记忆体").Confirm("😀記憶體檢查", null);
        Require(simplified.Count == 1 && simplified[0].Start == 2 && simplified[0].Length == 3,
            "Traditional-Chinese highlight moved away from its original UTF-16 range.");
        var single = MailSearchQuery.Parse("示").Confirm("示例員 小示同事 小示", null);
        Require(single.Select(hit => hit.Start).SequenceEqual(new[] { 0, 5, 10 }), "A Han unigram at a non-final position was missed.");
        var code = MailSearchQuery.Parse("\"m402 x90\"");
        Require(code.Confirm(null, "OLSDEMOX-M402-X90-REV2").Single().Start == 9,
            "The original model range was missing.");
        Require(code.Confirm("M402", "X90").Count == 0, "A quoted phrase crossed fields.");
        Require(code.Confirm("M402 ? X90", null).Count == 0, "A phrase accepted the wrong punctuation.");
        Require(MailSearchQuery.Parse("M402-X90").Confirm("M40-2X90", null).Count == 0,
            "The merged model key bypassed source verification.");
        var quotedModel = MailSearchQuery.Parse("\"M402-X90\"");
        var modelHit = quotedModel.Confirm(null, "OLSDEMOX-M402-X90-REV2").Single();
        Require(modelHit.Field == MailSearchField.Body && modelHit.Start == 9 && modelHit.Length == 8,
            "The quoted model highlight did not cover the hyphenated subchain.");
        foreach (var variant in new[] { "M402/X90", "M402_X90", "M402.X90", "M402 X90", "M402X90" })
            Require(quotedModel.Confirm(variant, null).Count == 0, "A quoted model accepted a different separator.");
        var hardware = MailSearchQuery.Parse("USB-C");
        foreach (var source in new[] { "USB-C cable", "USB C cable" })
        {
            var hit = hardware.Confirm(null, source).Single();
            Require(hit.Field == MailSearchField.Body && hit.Start == 0 && hit.Length == 5,
                "The hardware phrase was not highlighted as one range.");
        }
        Require(hardware.Confirm("USB", "C").Count == 0, "The hardware phrase matched across fields.");
    }

    private static string Hash(MemoryStream stream)
    {
        using var sha = SHA256.Create();
        stream.Position = 0;
        return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", "");
    }

    private static void WriteFields(BinaryWriter writer, MailSearchIndexFields fields)
    {
        WriteTokens(writer, fields.Subject.Text.Select(Convert));
        WriteTokens(writer, fields.Subject.CodeKeys.Select(Convert));
        WriteTokens(writer, fields.Subject.CjkUnigrams.Select(Convert));
        WriteTokens(writer, fields.Body.Text.Select(Convert));
        WriteTokens(writer, fields.Body.CodeKeys.Select(Convert));
        WriteTokens(writer, fields.Body.CjkUnigrams.Select(Convert));
        writer.Write(fields.SubjectTokens);
        writer.Write(fields.BodyTokens);
        writer.Write(fields.CodeKeys);
        writer.Write(fields.CjkUnigrams);
    }

    private static void WriteFields(BinaryWriter writer, Input subject, Input body)
    {
        WriteTokens(writer, subject.Text);
        WriteTokens(writer, subject.CodeKeys);
        WriteTokens(writer, subject.Cjk);
        WriteTokens(writer, body.Text);
        WriteTokens(writer, body.CodeKeys);
        WriteTokens(writer, body.Cjk);
        writer.Write(Join(subject.Text));
        writer.Write(Join(body.Text));
        writer.Write(Join(subject.CodeKeys.Concat(body.CodeKeys)));
        writer.Write(Join(subject.Cjk.Concat(body.Cjk)));
    }

    private static string Join(IEnumerable<(string Term, int Start, int Length)> tokens) =>
        string.Join(" ", tokens.Select(token => token.Term));

    private static (string Term, int Start, int Length) Convert(MailSearchToken token) =>
        (token.Term, token.Start, token.Length);

    private static void WriteTokens(BinaryWriter writer, IEnumerable<(string Term, int Start, int Length)> tokens)
    {
        var list = tokens.ToArray();
        writer.Write(list.Length);
        foreach (var token in list)
        {
            writer.Write(token.Term);
            writer.Write(token.Start);
            writer.Write(token.Length);
        }
    }

    private static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    private sealed class Input
    {
        internal Input(EncoderFixture fixture, int prefix, int suffix)
        {
            string a = prefix.ToString("D2", CultureInfo.InvariantCulture);
            string b = suffix.ToString("D2", CultureInfo.InvariantCulture);
            string before = "ID" + a + Boundaries[prefix];
            string after = Boundaries[suffix] + "REF" + b;
            Value = before + fixture.Raw + after;
            Text = new[] { ("id" + a, 0, 4) }.Concat(ReadTokens(fixture.Text, before.Length))
                .Concat(new[] { ("ref" + b, Value.Length - 5, 5) }).ToArray();
            CodeKeys = ReadTokens(fixture.Code, before.Length).ToArray();
            Cjk = ReadTokens(fixture.Cjk, before.Length).ToArray();
        }

        internal string Value { get; }
        internal (string Term, int Start, int Length)[] Text { get; }
        internal (string Term, int Start, int Length)[] CodeKeys { get; }
        internal (string Term, int Start, int Length)[] Cjk { get; }

        private static IEnumerable<(string Term, int Start, int Length)> ReadTokens(string list, int offset)
        {
            foreach (string token in list.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string[] columns = token.Split('@', ':');
                yield return (columns[0], offset + int.Parse(columns[1], CultureInfo.InvariantCulture),
                    int.Parse(columns[2], CultureInfo.InvariantCulture));
            }
        }
    }

    private sealed class EncoderFixture
    {
        internal EncoderFixture(string raw, string text, string code = "", string cjk = "")
        {
            Raw = raw;
            Text = text;
            Code = code;
            Cjk = cjk;
        }

        internal string Raw { get; }
        internal string Text { get; }
        internal string Code { get; }
        internal string Cjk { get; }
    }
}
