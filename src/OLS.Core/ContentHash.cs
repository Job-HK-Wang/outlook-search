using System;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace OLS.Core
{
    public static class ContentHash
    {
        private static readonly UTF8Encoding Utf8 = new UTF8Encoding(false, true);

        public static string Compute(string? subject, string? bodyTop)
        {
            using var sha = SHA256.Create();
            byte[] title = Utf8.GetBytes(Repair(subject));
            byte[] body = Utf8.GetBytes(Repair(bodyTop));
            byte[] first = LengthPrefix(title.Length);
            byte[] second = LengthPrefix(body.Length);
            sha.TransformBlock(first, 0, first.Length, first, 0);
            sha.TransformBlock(title, 0, title.Length, title, 0);
            byte[] lf = { 10 };
            sha.TransformBlock(lf, 0, 1, lf, 0);
            sha.TransformBlock(second, 0, second.Length, second, 0);
            sha.TransformBlock(body, 0, body.Length, body, 0);
            sha.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
            return BitConverter.ToString(sha.Hash!).Replace("-", "").ToLowerInvariant();
        }

        private static byte[] LengthPrefix(int length) =>
            Encoding.ASCII.GetBytes(length.ToString(CultureInfo.InvariantCulture) + ":");

        public static string Repair(string? value)
        {
            string input = value ?? string.Empty;
            char[]? repaired = null;
            for (int i = 0; i < input.Length; i++)
            {
                if (!char.IsSurrogate(input[i])) continue;
                if (char.IsSurrogatePair(input, i)) { i++; continue; }
                repaired ??= input.ToCharArray();
                repaired[i] = '\ufffd';
            }
            return repaired == null ? input : new string(repaired);
        }
    }
}
