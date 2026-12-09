using System;
using System.Globalization;
using System.Linq;

namespace OLS.AddIn
{
    internal static class DaslFilterBuilder
    {
        internal const string InternetMessageId = "http://schemas.microsoft.com/mapi/proptag/0x1035001F";
        private const string Subject = "urn:schemas:httpmail:subject";
        private const string Received = "urn:schemas:httpmail:datereceived";

        // These are candidate restrictions. The caller must confirm canonical EntryIDs.
        internal static string BuildSingleMailFilter(string internetMessageId, DateTime? receivedUtc,
            string subject, CultureInfo culture)
        {
            if (!string.IsNullOrWhiteSpace(internetMessageId))
                return internetMessageId.Any(char.IsControl) ? null : Equal(InternetMessageId, internetMessageId);

            if (!receivedUtc.HasValue || receivedUtc.Value.Kind != DateTimeKind.Utc ||
                receivedUtc.Value.Year < 1900 || receivedUtc.Value.Year >= 9999 ||
                string.IsNullOrWhiteSpace(subject) || subject.Any(char.IsControl)) return null;

            DateTime received = receivedUtc.Value;
            DateTime minute = received.AddTicks(-(received.Ticks % TimeSpan.TicksPerMinute));
            return Equal(Subject, subject) + " AND " +
                ReceivedComparison(">=", minute.AddMinutes(-1), culture) + " AND " +
                ReceivedComparison("<", minute.AddMinutes(2), culture);
        }

        internal static string BuildReceivedWindow(DateTime firstUtc, DateTime lastUtc, CultureInfo culture)
        {
            if (firstUtc.Kind != DateTimeKind.Utc || lastUtc.Kind != DateTimeKind.Utc ||
                firstUtc.Year < 1900 || lastUtc.Year >= 9999 || firstUtc > lastUtc) return null;

            long firstRemainder = firstUtc.Ticks % TimeSpan.TicksPerMinute;
            long lastRemainder = lastUtc.Ticks % TimeSpan.TicksPerMinute;
            var start = firstUtc.AddTicks(-firstRemainder).AddMinutes(-2);
            var end = lastUtc.AddTicks(-lastRemainder).AddMinutes(lastRemainder == 0 ? 2 : 3);
            if (start.Year < 1900 || end.Year >= 9999) return null;
            return ReceivedComparison(">=", start, culture) + " AND " + ReceivedComparison("<", end, culture);
        }

        private static string Equal(string field, string value) =>
            "\"" + field + "\" = '" + value.Replace("'", "''") + "'";

        private static string ReceivedComparison(string comparison, DateTime utc, CultureInfo culture) =>
            "\"" + Received + "\" " + comparison + " '" + NativeFolderView.FormatDaslUtcMinute(utc, culture) + "'";
    }
}
