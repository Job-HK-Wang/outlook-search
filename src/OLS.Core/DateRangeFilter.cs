using System;

namespace OLS.Core
{
    public enum ReceivedRange { Any, Today, Last7Days, Last30Days, LastMonth, Custom }

    public static class DateRangeFilter
    {
        public static bool TryGetBounds(ReceivedRange range, DateTimeOffset now, TimeZoneInfo zone,
            DateTime? first, DateTime? last, out long? start, out long? until)
        {
            start = until = null;
            var today = TimeZoneInfo.ConvertTime(now, zone).Date;
            switch (range)
            {
                case ReceivedRange.Any: return true;
                case ReceivedRange.Today: first = last = today; break;
                case ReceivedRange.Last7Days: first = today.AddDays(-6); last = today; break;
                case ReceivedRange.Last30Days: first = today.AddDays(-29); last = today; break;
                case ReceivedRange.LastMonth:
                    var month = new DateTime(today.Year, today.Month, 1);
                    first = month.AddMonths(-1); last = month.AddDays(-1); break;
            }
            if (first?.Date > last?.Date) return false;
            if (first.HasValue) start = Midnight(first.Value, zone);
            if (last.HasValue && last.Value.Date < DateTime.MaxValue.Date)
                until = Midnight(last.Value.Date.AddDays(1), zone);
            return true;
        }

        private static long Midnight(DateTime day, TimeZoneInfo zone)
        {
            var local = DateTime.SpecifyKind(day.Date, DateTimeKind.Unspecified);
            while (zone.IsInvalidTime(local)) local = local.AddMinutes(1);
            if (zone.IsAmbiguousTime(local))
            {
                var offsets = zone.GetAmbiguousTimeOffsets(local);
                return new DateTimeOffset(local, offsets[0] > offsets[1] ? offsets[0] : offsets[1]).ToUnixTimeSeconds();
            }
            return new DateTimeOffset(TimeZoneInfo.ConvertTimeToUtc(local, zone)).ToUnixTimeSeconds();
        }
    }
}
