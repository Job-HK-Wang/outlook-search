using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Automation;

namespace OLS.AddIn
{
    internal enum ViewportDirection { Unknown = 0, Up = -1, Down = 1, InBand = 2 }
    internal enum ViewportAnchorSource { None, Rows, Groups }
    internal enum ViewportAnchorScanStop { None, Complete, SampleLimit, Cancelled, ProviderUnavailable }

    internal readonly struct ViewportAnchorEvidence
    {
        internal readonly ViewportDirection Direction;
        internal readonly ViewportAnchorSource Source;
        internal readonly int Rows, Groups;
        internal readonly int? DeltaDays;
        internal readonly ViewportAnchorScanStop ScanStop;
        internal readonly int VisitedNodes, VisibleRows;

        internal ViewportAnchorEvidence(ViewportDirection direction, ViewportAnchorSource source, int rows, int groups,
            int? deltaDays) : this(direction, source, rows, groups, deltaDays, ViewportAnchorScanStop.None, 0, 0) { }

        internal ViewportAnchorEvidence(ViewportDirection direction, ViewportAnchorSource source, int rows, int groups,
            int? deltaDays, ViewportAnchorScanStop scanStop, int visitedNodes, int visibleRows)
        {
            Direction = direction;
            Source = source;
            Rows = rows;
            Groups = groups;
            DeltaDays = deltaDays;
            ScanStop = scanStop;
            VisitedNodes = visitedNodes;
            VisibleRows = visibleRows;
        }
    }

    internal static class ViewportDateAnchor
    {
        private const int RankOlder = 0;
        private const int RankLastMonth = 1;
        private const int RankEarlierThisMonth = 2;
        private const int RankThreeWeeksAgo = 3;
        private const int RankTwoWeeksAgo = 4;
        private const int RankLastWeek = 5;
        private const int RankThisWeekBase = 6;
        private const int RankYesterday = 13;
        private const int RankToday = 14;
        private const int RankFuture = 15;

        private static readonly CultureInfo ZhTwCulture = CultureInfo.GetCultureInfo("zh-TW");
        private static readonly CultureInfo EnUsCulture = CultureInfo.GetCultureInfo("en-US");

        private static readonly Regex TrailingItemCountRegex = new Regex(
            @"(?:[,，]\s*\d+\s*(?:items?|封郵件|封信件|封|個項目|項)\s*$|\s*[（(]\s*\d+(?:\s*(?:items?|封郵件|封信件|封|個項目|項))?\s*[)）]\s*$)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex WeekdayDayMonthRegex = new Regex(
            @"^(?:(?<wd>星期[日一二三四五六]|週[日一二三四五六]|禮拜[日一二三四五六]|Sun(?:day)?|Mon(?:day)?|Tue(?:sday)?|Wed(?:nesday)?|Thu(?:rsday)?|Fri(?:day)?|Sat(?:urday)?)[,\s]+(?<m>\d{1,2})/(?<d>\d{1,2})(?:\s+(?<t>.+))?|(?<m>\d{1,2})/(?<d>\d{1,2})\s*[（(]?(?<wd>星期[日一二三四五六]|週[日一二三四五六]|禮拜[日一二三四五六]|Sun|Mon|Tue|Wed|Thu|Fri|Sat)[)）]?(?:\s+(?<t>.+))?)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex StripInlineWeekdayRegex = new Regex(
            @"(?:\s*[（(]?(?:星期[日一二三四五六]|週[日一二三四五六]|禮拜[日一二三四五六]|Sun(?:day)?|Mon(?:day)?|Tue(?:sday)?|Wed(?:nesday)?|Thu(?:rsday)?|Fri(?:day)?|Sat(?:urday)?)[)）]?\s*)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex TimeOnlyRegex = new Regex(
            @"^(?:(?<tt>上午|下午)\s*(?<h>\d{1,2}):(?<m>\d{2})(?::(?<s>\d{2}))?|(?<h>\d{1,2}):(?<m>\d{2})(?::(?<s>\d{2}))?\s*(?<tt>AM|PM)?)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly string[] FullDateTimeFormats =
        {
            "yyyy/M/d tt h:mm:ss", "yyyy/M/d tt h:mm", "yyyy/M/d HH:mm:ss", "yyyy/M/d H:mm",
            "yyyy/MM/dd tt h:mm:ss", "yyyy/MM/dd tt h:mm", "yyyy/MM/dd HH:mm:ss", "yyyy/MM/dd H:mm",
            "yyyy-M-d tt h:mm:ss", "yyyy-M-d tt h:mm", "yyyy-M-d HH:mm:ss", "yyyy-M-d H:mm",
            "M/d/yyyy h:mm:ss tt", "M/d/yyyy h:mm tt", "M/d/yyyy H:mm:ss", "M/d/yyyy H:mm",
            "M/d/yy h:mm tt", "M/d/yy H:mm", "yy/M/d tt h:mm", "yy/M/d H:mm"
        };
        private static readonly string[] CompactDateTimeFormats =
            FullDateTimeFormats.Where(format => format.Contains("yyyy")).ToArray();

        private static readonly string[] FullDateOnlyFormats =
        {
            "yyyy/M/d", "yyyy/MM/dd", "yyyy-M-d", "yyyy-MM-dd",
            "M/d/yyyy", "MM/dd/yyyy", "M-d-yyyy"
        };

        private static readonly string[] TimeFormats =
        {
            "tt h:mm:ss", "tt h:mm", "h:mm:ss tt", "h:mm tt", "HH:mm:ss", "H:mm:ss", "HH:mm", "H:mm"
        };

        internal readonly struct DateInterval
        {
            internal readonly DateTime MinLocal;
            internal readonly DateTime MaxLocal;
            internal DateInterval(DateTime minLocal, DateTime maxLocal)
            {
                MinLocal = minLocal;
                MaxLocal = maxLocal;
            }
        }

        private sealed class DateGroup
        {
            internal readonly double Top;
            internal readonly bool Known;
            internal readonly int MinRank, MaxRank;
            internal readonly DateTime? SingleDay;

            internal DateGroup(double top, string name, DateTime today, DayOfWeek weekStart)
            {
                Top = top;
                Known = TryParseDateGroupRank(name, today, out MinRank, out MaxRank, out SingleDay, weekStart);
            }
        }

        internal static ViewportDirection Inspect(AutomationElement list, Rect viewport, DateTime targetLocal,
            bool descending, Func<bool> current) => InspectWithEvidence(list, viewport, targetLocal, descending, current).Direction;

        internal static ViewportAnchorEvidence InspectWithEvidence(AutomationElement list, Rect viewport,
            DateTime targetLocal, bool descending, Func<bool> current) =>
            InspectWithEvidence(list, viewport, targetLocal, descending, false, null, current);

        internal readonly struct ViewportNode
        {
            internal readonly Rect Bounds;
            internal readonly bool IsGroup, IsRow, Offscreen;

            internal ViewportNode(Rect bounds, bool isGroup, bool isRow, bool offscreen)
            {
                Bounds = bounds;
                IsGroup = isGroup;
                IsRow = isRow;
                Offscreen = offscreen;
            }

            internal bool IsVisible(Rect viewport)
            {
                Rect visible = Rect.Intersect(viewport, Bounds);
                return !Offscreen && !visible.IsEmpty && visible.Width >= 2 && visible.Height >= 2;
            }
        }

        internal readonly struct ViewportDateCell
        {
            internal readonly DateInterval? Date;
            internal readonly Rect CompactSlot;

            internal ViewportDateCell(DateInterval? date) : this(date, Rect.Empty) { }

            internal ViewportDateCell(DateInterval? date, Rect compactSlot)
            {
                Date = date;
                CompactSlot = compactSlot;
            }

            internal bool IsCompact => Date.HasValue && !CompactSlot.IsEmpty;
        }

        private const int MaxNodes = 96, MaxRows = 32, MaxCells = 72;

        internal static ViewportAnchorEvidence InspectWithEvidence(AutomationElement list, Rect viewport,
            DateTime targetLocal, bool descending, bool sent, Func<Point,bool> unobscuredGridPoint, Func<bool> current) =>
            InspectWithEvidence(list, viewport, targetLocal, descending, sent, unobscuredGridPoint, current, null);

        internal static ViewportAnchorEvidence InspectWithEvidence(AutomationElement list, Rect viewport,
            DateTime targetLocal, bool descending, bool sent, Func<Point,bool> unobscuredGridPoint, Func<bool> current,
            DateColumn? cachedColumn)
        {
            if (!current()) return new ViewportAnchorEvidence(ViewportDirection.Unknown, ViewportAnchorSource.None,
                0, 0, null, ViewportAnchorScanStop.Cancelled, 0, 0);
            if (list == null || viewport.IsEmpty) return new ViewportAnchorEvidence(ViewportDirection.Unknown,
                ViewportAnchorSource.None, 0, 0, null, ViewportAnchorScanStop.ProviderUnavailable, 0, 0);

            DateTime today = DateTime.Today;
            var walker = TreeWalker.RawViewWalker;
            try
            {
                var column = cachedColumn ?? FindDateColumn(list, walker, sent, current);
                int cellsLeft = MaxCells;
                var evidence = InspectViewportCore(list, viewport, targetLocal, today, descending, walker.GetFirstChild,
                    walker.GetNextSibling, Describe, group => GroupNameForSort(group.Current.Name, sent),
                    (row, day) => ReadDateCell(walker, list, row, viewport, column, today, day, sent, current, ref cellsLeft),
                    null, current, 0);
                if (cellsLeft == 0 && evidence.ScanStop == ViewportAnchorScanStop.Complete)
                    evidence = new ViewportAnchorEvidence(evidence.Direction, evidence.Source, evidence.Rows,
                        evidence.Groups, evidence.DeltaDays, ViewportAnchorScanStop.SampleLimit,
                        evidence.VisitedNodes, evidence.VisibleRows);
                if (evidence.Direction == ViewportDirection.Unknown && current() &&
                    evidence.ScanStop != ViewportAnchorScanStop.Cancelled && unobscuredGridPoint != null &&
                    (evidence.VisibleRows < 2 || evidence.ScanStop == ViewportAnchorScanStop.SampleLimit))
                {
                    var seeds = FindVisibleSeeds(list, viewport, walker, unobscuredGridPoint, current, out int seedVisits);
                    if (seeds.Count > 0 && current())
                    {
                        cellsLeft = MaxCells;
                        var retried = InspectViewportCore(list, viewport, targetLocal, today, descending,
                            walker.GetFirstChild, walker.GetNextSibling, Describe,
                            group => GroupNameForSort(group.Current.Name, sent),
                            (row, day) => ReadDateCell(walker, list, row, viewport, column, today, day, sent, current, ref cellsLeft),
                            seeds, current, evidence.VisitedNodes + seedVisits);
                        if (cellsLeft == 0 && retried.ScanStop == ViewportAnchorScanStop.Complete)
                            retried = new ViewportAnchorEvidence(retried.Direction, retried.Source, retried.Rows,
                                retried.Groups, retried.DeltaDays, ViewportAnchorScanStop.SampleLimit,
                                retried.VisitedNodes, retried.VisibleRows);
                        evidence = retried;
                    }
                }
                return evidence;
            }
            catch (Exception ex) when (IsUnavailable(ex))
            {
                return new ViewportAnchorEvidence(ViewportDirection.Unknown, ViewportAnchorSource.None, 0, 0, null,
                    current() ? ViewportAnchorScanStop.ProviderUnavailable : ViewportAnchorScanStop.Cancelled, 0, 0);
            }
        }

        private static bool IsUnavailable(Exception ex) => !MailExtractor.Denied(ex.HResult) &&
            (ex is ElementNotAvailableException || ex is InvalidOperationException || ex is COMException);

        private static ViewportNode Describe(AutomationElement node)
        {
            var properties = node.Current;
            var controlType = properties.ControlType;
            bool group = controlType == ControlType.Group || properties.ClassName == "GroupHeader";
            bool row = controlType == ControlType.DataItem || controlType == ControlType.ListItem;
            return group || row
                ? new ViewportNode(properties.BoundingRectangle, group, row, properties.IsOffscreen) : default;
        }

        private static IReadOnlyList<(AutomationElement Row, AutomationElement Group)> FindVisibleSeeds(AutomationElement list,
            Rect viewport, TreeWalker walker, Func<Point,bool> unobscuredGridPoint, Func<bool> current, out int visited)
        {
            visited = 0;
            var seeds = new List<(AutomationElement Row, AutomationElement Group)>();
            if (unobscuredGridPoint == null || viewport.Height < 4 || viewport.Width < 8) return seeds;
            double edge = Math.Min(2, viewport.Height / 8);
            foreach (double y in new[] { viewport.Top + edge, viewport.Top + viewport.Height / 3,
                viewport.Bottom - viewport.Height / 3, viewport.Bottom - edge })
            {
                if (!current()) break;
                var points = new[] { 0.5, 0.2, 0.8 }.Select(x => new Point(viewport.Left + viewport.Width * x, y));
                Point? candidate = points.Where(unobscuredGridPoint).Select(point => (Point?)point).FirstOrDefault();
                if (!candidate.HasValue || !current()) continue;
                Point point = candidate.Value;
                try
                {
                    AutomationElement row = null, group = null;
                    var element = AutomationElement.FromPoint(point);
                    for (int depth = 0; element != null && depth < 8 && current(); depth++)
                    {
                        visited++;
                        if (Automation.Compare(list, element))
                        {
                            if (row != null && !seeds.Any(seed => Automation.Compare(seed.Row, row)))
                                seeds.Add((row, group));
                            break;
                        }
                        var node = Describe(element);
                        if (group == null && node.IsGroup) group = element;
                        if (node.IsRow && node.IsVisible(viewport) && node.Bounds.Contains(point)) row = element;
                        if (!current()) break;
                        element = walker.GetParent(element);
                    }
                }
                catch (Exception ex) when (IsUnavailable(ex)) { }
            }
            return seeds;
        }

        internal static ViewportAnchorEvidence InspectViewport<TNode>(TNode list, Rect viewport, DateTime targetLocal,
            DateTime today, bool descending, Func<TNode,TNode> firstChild, Func<TNode,TNode> nextSibling,
            Func<TNode,ViewportNode> nodeInfo, Func<TNode,string> groupName, Func<TNode,DateTime?,ViewportDateCell> dateCell,
            IReadOnlyList<(TNode Row,TNode Group)> seeds, Func<bool> current) where TNode : class =>
            InspectViewportCore(list, viewport, targetLocal, today, descending, firstChild, nextSibling,
                nodeInfo, groupName, dateCell, seeds, current, 0);

        private static ViewportAnchorEvidence InspectViewportCore<TNode>(TNode list, Rect viewport, DateTime targetLocal,
            DateTime today, bool descending, Func<TNode,TNode> firstChild, Func<TNode,TNode> nextSibling,
            Func<TNode,ViewportNode> nodeInfo, Func<TNode,string> groupName, Func<TNode,DateTime?,ViewportDateCell> dateCell,
            IReadOnlyList<(TNode Row,TNode Group)> seeds, Func<bool> current, int visited) where TNode : class
        {
            DayOfWeek weekStart = CultureInfo.CurrentCulture.DateTimeFormat.FirstDayOfWeek;
            var sampledRows = new Dictionary<TNode,(Rect Bounds,TNode Owner)>();
            var rows = new List<(double Top, DateInterval? Date, DateGroup Group)>();
            var groups = new List<DateGroup>();
            var observedGroups = new Dictionary<TNode, DateGroup>();
            var stop = ViewportAnchorScanStop.Complete;

            DateGroup ObserveGroup(TNode element, double top)
            {
                if (element == null) return null;
                if (observedGroups.TryGetValue(element, out var existing)) return existing;
                var group = new DateGroup(top, groupName(element), today, weekStart);
                observedGroups.Add(element, group);
                groups.Add(group);
                return group;
            }

            void RememberRow(TNode row, Rect bounds, TNode owner)
            {
                if (owner == null && sampledRows.ContainsKey(row)) return;
                sampledRows[row] = (bounds, owner);
            }

            void Walk(TNode container, TNode inheritedGroup, int depth)
            {
                if (!current() || stop == ViewportAnchorScanStop.SampleLimit) return;
                TNode groupOwner = inheritedGroup;
                // Verify row geometry before stopping at the first below-viewport leaf.
                double previousTop = double.NegativeInfinity;
                bool ordered = true;
                int visibleSiblings = 0;
                var node = firstChild(container);
                while (node != null && current())
                {
                    if (visited == MaxNodes)
                    {
                        stop = ViewportAnchorScanStop.SampleLimit;
                        return;
                    }
                    visited++;
                    var info = nodeInfo(node);
                    if (!current()) return;
                    bool visible = info.IsVisible(viewport);
                    if (info.IsGroup)
                    {
                        groupOwner = node;
                        if (visible) ObserveGroup(node, info.Bounds.Top);
                        // A GroupHeader's rectangle may omit its visible descendants.
                        if (depth < 3) Walk(node, groupOwner, depth + 1);
                        else stop = ViewportAnchorScanStop.SampleLimit;
                    }
                    else if (info.IsRow && !info.Bounds.IsEmpty && info.Bounds.Height > 0)
                    {
                        ordered &= info.Bounds.Top >= previousTop;
                        previousTop = info.Bounds.Top;
                        if (info.Bounds.Top >= viewport.Bottom && ordered && visibleSiblings >= 2) return;
                        if (visible)
                        {
                            visibleSiblings++;
                            if (sampledRows.Count == MaxRows && !sampledRows.ContainsKey(node))
                            {
                                stop = ViewportAnchorScanStop.SampleLimit;
                                return;
                            }
                            RememberRow(node, info.Bounds, groupOwner);
                        }
                    }
                    if (!current() || stop == ViewportAnchorScanStop.SampleLimit) return;
                    node = nextSibling(node);
                }
            }

            try
            {
                if (seeds != null)
                {
                    foreach (var seed in seeds)
                    {
                        if (!current() || sampledRows.Count == MaxRows) break;
                        var info = nodeInfo(seed.Row);
                        if (current() && info.IsRow && info.IsVisible(viewport))
                            RememberRow(seed.Row, info.Bounds, seed.Group);
                    }
                }
                Walk(list, null, 0);
                var samples = sampledRows.OrderBy(sample => sample.Value.Bounds.Top).ToArray();
                // Prioritize the viewport edges if the remaining cell budget is small.
                var entries = new List<(Rect Bounds, ViewportDateCell Cell, DateGroup Group)>();
                for (int i = 0; i < samples.Length && current(); i++)
                {
                    int index = i % 2 == 0 ? i / 2 : samples.Length - 1 - i / 2;
                    var sample = samples[index].Value;
                    var group = ObserveGroup(sample.Owner, sample.Bounds.Top);
                    var cell = dateCell(samples[index].Key, group?.SingleDay);
                    entries.Add((sample.Bounds, cell, group));
                }
                var compact = entries.Where(e => e.Cell.IsCompact).Select(e => e.Cell.CompactSlot).ToArray();
                bool consistentCompact = compact.Length >= 2 && compact.All(slot =>
                    Math.Abs(slot.Right - compact[0].Right) <= 0.04 &&
                    Math.Abs(slot.Top - compact[0].Top) <= 0.15);
                foreach (var entry in entries)
                {
                    var date = !entry.Cell.IsCompact || consistentCompact ? entry.Cell.Date : null;
                    rows.Add((entry.Bounds.Top, date, entry.Group));
                }
                if (!current()) stop = ViewportAnchorScanStop.Cancelled;
                bool topCovered = stop == ViewportAnchorScanStop.Complete ||
                    (samples.Length > 0 && samples[0].Value.Bounds.Top <= viewport.Top + 2);
                bool bottomCovered = stop == ViewportAnchorScanStop.Complete ||
                    (samples.Length > 0 && samples[samples.Length - 1].Value.Bounds.Bottom >= viewport.Bottom - 2);
                var result = stop == ViewportAnchorScanStop.Cancelled ? default :
                    EvaluateEvidence(rows, groups, targetLocal, today, descending, weekStart, topCovered, bottomCovered);
                return new ViewportAnchorEvidence(result.Direction, result.Source, result.Rows, result.Groups,
                    result.DeltaDays, stop, visited, samples.Length);
            }
            catch (Exception ex) when (IsUnavailable(ex))
            {
                return new ViewportAnchorEvidence(ViewportDirection.Unknown, ViewportAnchorSource.None, 0, 0, null,
                    current() ? ViewportAnchorScanStop.ProviderUnavailable : ViewportAnchorScanStop.Cancelled,
                    visited, sampledRows.Count);
            }
        }

        private enum DateField { None, Generic, Received, Sent }

        private static DateField DateColumnName(string name)
        {
            name = name?.Trim();
            if (EqualsAny(name, "收到時間", "收件時間", "接收時間", "收到日期", "接收日期", "收到", "已收到", "接收",
                "Received", "Received Time", "Date Received")) return DateField.Received;
            if (EqualsAny(name, "寄出時間", "寄件時間", "傳送時間", "寄出日期", "傳送日期", "傳送", "已傳送",
                "Sent", "Sent Time", "Date Sent")) return DateField.Sent;
            return EqualsAny(name, "日期", "日期及時間", "Date", "Date and Time") ? DateField.Generic : DateField.None;
        }

        private static DateField DateAutomationId(string id)
        {
            if (EqualsAny(id, "ReceivedTime", "DateTimeReceived", "ColumnReceivedTime")) return DateField.Received;
            if (EqualsAny(id, "SentOn", "SentTime", "DateTimeSent", "ColumnSentOn")) return DateField.Sent;
            return DateField.None;
        }

        private static bool IsDateColumnName(string name) => DateColumnName(name) != DateField.None;

        private static DateField SortField(bool sent) => sent ? DateField.Sent : DateField.Received;

        internal static bool IsDateCellForSort(string automationId, string header, bool sent)
        {
            DateField field = SortField(sent), id = DateAutomationId(automationId), label = DateColumnName(header);
            return (id == field || label == field || label == DateField.Generic) &&
                (id == DateField.None || id == field) &&
                (string.IsNullOrWhiteSpace(header) || label == DateField.Generic || label == field);
        }

        internal static bool IsVerifiedTableDateCell(string automationId, string headerName,
            string expectedHeaderName, bool sent, bool sameGridRow) =>
            sameGridRow && !string.IsNullOrWhiteSpace(headerName) &&
            string.Equals(headerName.Trim(), expectedHeaderName?.Trim(), StringComparison.OrdinalIgnoreCase) &&
            !IsNonDateCell(automationId) && IsDateCellForSort(automationId, headerName, sent);

        private static bool IsDatePrefixChainValid(string[] parts, DateField? expectedSortField)
        {
            for (int i = 0; i < parts.Length - 1; i++)
            {
                string segment = parts[i].Trim();
                if (segment.Length == 0 || EqualsAny(segment,
                    "群組依據", "展開", "收合", "摺疊", "Group By", "Expanded", "Collapsed"))
                    continue;
                DateField field = DateColumnName(segment);
                if (field == DateField.None) return false;
                if (expectedSortField.HasValue && field != DateField.Generic && field != expectedSortField.Value)
                    return false;
            }
            return true;
        }

        internal static string GroupNameForSort(string name, bool sent)
        {
            if (string.IsNullOrWhiteSpace(name)) return name;
            string[] parts = name.Split(new[] { ':', '：' }, StringSplitOptions.None);
            if (parts.Length <= 1) return name;
            return IsDatePrefixChainValid(parts, SortField(sent)) ? name : null;
        }

        internal readonly struct DateColumn
        {
            internal readonly string TableLabel;
            internal readonly Rect Bounds;
            internal readonly bool HasHeadings;

            internal DateColumn(string tableLabel, Rect bounds, bool hasHeadings)
            {
                TableLabel = tableLabel;
                Bounds = bounds;
                HasHeadings = hasHeadings;
            }
        }

        internal static DateColumn FindDateColumn(AutomationElement list, bool sent, Func<bool> current)
        {
            if (list == null || !current()) return new DateColumn(null, Rect.Empty, false);
            try { return FindDateColumn(list, TreeWalker.RawViewWalker, sent, current); }
            catch (Exception ex) when (IsUnavailable(ex)) { return new DateColumn(null, Rect.Empty, false); }
        }

        private static DateColumn FindDateColumn(AutomationElement list, TreeWalker walker, bool sent, Func<bool> current)
        {
            AutomationElement[] headers = null;
            if (current() && list.TryGetCurrentPattern(TablePattern.Pattern, out object raw))
                headers = ((TablePattern)raw).Current.GetColumnHeaders();
            bool hasLogicalColumns = headers != null && headers.Length > 0;
            if (!hasLogicalColumns && current())
            {
                // Some Outlook providers expose HeaderItems without the Table pattern.
                int scanned = 0;
                for (var node = walker.GetFirstChild(list); node != null && scanned < 12 && current(); node = walker.GetNextSibling(node))
                {
                    scanned++;
                    if (node.Current.ControlType != ControlType.Header) continue;
                    var items = new List<AutomationElement>();
                    for (var item = walker.GetFirstChild(node); item != null && current(); item = walker.GetNextSibling(item))
                    {
                        if (++scanned > 48) return new DateColumn(null, Rect.Empty, true);
                        if (item.Current.ControlType == ControlType.HeaderItem) items.Add(item);
                    }
                    headers = items.ToArray();
                    break;
                }
            }
            if (headers == null || headers.Length == 0) return new DateColumn(null, Rect.Empty, false);
            if (headers.Length > 48) return new DateColumn(null, Rect.Empty, true);
            int match = -1;
            for (int i = 0; i < headers.Length && current(); i++)
            {
                if (!IsDateCellForSort(null, headers[i].Current.Name, sent)) continue;
                if (match >= 0) return new DateColumn(null, Rect.Empty, true);
                match = i;
            }
            if (match < 0 || !current()) return new DateColumn(null, Rect.Empty, true);
            var heading = headers[match].Current;
            return new DateColumn(hasLogicalColumns ? heading.Name : null, heading.BoundingRectangle, true);
        }

        private static bool IsNonDateCell(string automationId) =>
            EqualsAny(automationId, "Subject", "ColumnSubject", "Sender", "SenderName", "From", "ColumnFrom",
                "Recipient", "Recipients", "To", "ColumnTo", "Preview", "MessagePreview", "Body", "Snippet");

        internal static bool IsCompactDateSlot(Rect cellBounds, Rect rowBounds)
        {
            if (cellBounds.IsEmpty || rowBounds.IsEmpty || rowBounds.Width < 80 || rowBounds.Height < 28 ||
                !rowBounds.Contains(cellBounds)) return false;
            return cellBounds.Left >= rowBounds.Left + 0.55 * rowBounds.Width &&
                cellBounds.Right >= rowBounds.Left + 0.82 * rowBounds.Width &&
                cellBounds.Top <= rowBounds.Top + 0.35 * rowBounds.Height &&
                cellBounds.Bottom <= rowBounds.Top + 0.67 * rowBounds.Height &&
                cellBounds.Height > 0 && cellBounds.Width > 0;
        }

        internal static bool TryParseCompactDate(string text, out DateInterval interval)
        {
            interval = default;
            if (string.IsNullOrWhiteSpace(text) || text.Length > 48 ||
                !TryParseExactInKnownCultures(text.Trim(), CompactDateTimeFormats, out DateTime timestamp)) return false;
            DateTime minute = timestamp.AddTicks(-(timestamp.Ticks % TimeSpan.TicksPerMinute));
            interval = new DateInterval(minute, minute.AddTicks(TimeSpan.TicksPerMinute - 1));
            return true;
        }

        private static bool InDateColumn(Rect cell, Rect column) =>
            !cell.IsEmpty && !column.IsEmpty && cell.Width > 0 &&
            Math.Min(cell.Right, column.Right) - Math.Max(cell.Left, column.Left) >= cell.Width * 0.9;

        private static int? ReadGridRow(AutomationElement element, AutomationElement list, Func<bool> current)
        {
            if (!current() || !element.TryGetCurrentPattern(GridItemPattern.Pattern, out object raw)) return null;
            var info = ((GridItemPattern)raw).Current;
            int row = info.Row;
            return row >= 0 && current() && Automation.Compare(info.ContainingGrid, list) ? (int?)row : null;
        }

        private static ViewportDateCell ReadDateCell(TreeWalker walker, AutomationElement list, AutomationElement row,
            Rect viewport, DateColumn column, DateTime today, DateTime? groupDay, bool sent, Func<bool> current, ref int cellsLeft)
        {
            if (!current() || cellsLeft == 0) return default;
            Rect rowBounds = row.Current.BoundingRectangle;
            if (Rect.Intersect(viewport, rowBounds).IsEmpty || row.Current.IsOffscreen || !current()) return default;
            int? parentRow = column.TableLabel == null ? null : ReadGridRow(row, list, current);
            var peerText = new List<Rect>();
            DateInterval? observed = null, compact = null;
            Rect compactBounds = Rect.Empty;
            bool ambiguous = false, competingField = false, seenMetadata = false;
            var cell = current() ? walker.GetFirstChild(row) : null;
            for (int i = 0; cell != null && i < 12 && cellsLeft > 0 && current(); i++)
            {
                cellsLeft--;
                var properties = cell.Current;
                var type = properties.ControlType;
                if ((type == ControlType.Text || type == ControlType.Custom || type == ControlType.DataItem ||
                    type == ControlType.Edit) && !properties.IsOffscreen)
                {
                    Rect bounds = properties.BoundingRectangle;
                    bool inViewport = !Rect.Intersect(viewport, bounds).IsEmpty;
                    if ((inViewport || parentRow.HasValue) && current())
                    {
                        string id = properties.AutomationId;
                        DateField claimed = DateAutomationId(id);
                        if (claimed != DateField.None && claimed != SortField(sent)) competingField = true;
                        bool expected = IsDateCellForSort(id, null, sent);
                        if (!IsNonDateCell(id) && (claimed == DateField.None || expected))
                        {
                            string headerName = null;
                            if (current() && cell.TryGetCurrentPattern(TableItemPattern.Pattern, out object tableRaw))
                            {
                                var names = ((TableItemPattern)tableRaw).Current.GetColumnHeaderItems();
                                if (names != null && names.Length == 1 && current()) headerName = names[0].Current.Name;
                            }
                            if (IsDateColumnName(headerName) && !IsDateCellForSort(id, headerName, sent))
                                competingField = true;
                            // SuperGrid may expose a date with no rectangle and different header and cell
                            // ordinals. Establish ownership through the unique table label and grid row.
                            bool sameGridRow = IsDateColumnName(headerName) && parentRow.HasValue &&
                                parentRow == ReadGridRow(cell, list, current);
                            bool tableDate = IsVerifiedTableDateCell(id, headerName, column.TableLabel, sent, sameGridRow);
                            bool inDateColumn = InDateColumn(bounds, column.Bounds);
                            bool visualDate = inViewport && (headerName == null
                                ? expected || inDateColumn
                                : IsDateCellForSort(id, headerName, sent) &&
                                  (column.TableLabel == null || !parentRow.HasValue && inDateColumn));
                            if ((tableDate || visualDate) && current())
                            {
                                if (seenMetadata || !TryParseRowDate(properties.Name, today, groupDay, out DateInterval parsed))
                                    return default;
                                seenMetadata = true;
                                observed = parsed;
                            }
                            else if (inViewport && !column.HasHeadings && headerName == null && type == ControlType.Text &&
                                IsCompactDateSlot(bounds, rowBounds) && current() &&
                                TryParseCompactDate(properties.Name, out DateInterval parsed))
                            {
                                ambiguous |= compact.HasValue;
                                compact = parsed;
                                compactBounds = bounds;
                            }
                        }
                        if (inViewport && type == ControlType.Text) peerText.Add(bounds);
                    }
                }
                if (!current()) return default;
                cell = walker.GetNextSibling(cell);
            }
            if (cell != null || !current()) return default;
            if (observed.HasValue) return new ViewportDateCell(observed);
            if (!compact.HasValue || ambiguous || competingField) return default;
            bool sameLinePeer = peerText.Any(peer => peer.Left < rowBounds.Left + rowBounds.Width * 0.4 &&
                peer.Right + 2 <= compactBounds.Left && peer.Top < compactBounds.Bottom &&
                peer.Bottom > compactBounds.Top);
            if (!sameLinePeer) return default;
            var slot = new Rect((compactBounds.Left - rowBounds.Left) / rowBounds.Width,
                (compactBounds.Top - rowBounds.Top) / rowBounds.Height,
                compactBounds.Width / rowBounds.Width, compactBounds.Height / rowBounds.Height);
            return new ViewportDateCell(compact, slot);
        }

        internal static ViewportDirection EvaluateViewport<TNode>(IReadOnlyList<TNode> nodes,
            Func<TNode, double> getTop, Func<TNode, bool> isGroupHeader, Func<TNode, string> getName,
            Func<TNode, IEnumerable<string>> getCellTexts, DateTime targetLocal, DateTime referenceToday,
            bool descending, DayOfWeek? firstDayOfWeek = null) =>
            EvaluateViewportWithEvidence(nodes, getTop, isGroupHeader, getName, getCellTexts, targetLocal,
                referenceToday, descending, firstDayOfWeek).Direction;

        internal static ViewportAnchorEvidence EvaluateViewportWithEvidence<TNode>(IReadOnlyList<TNode> nodes,
            Func<TNode, double> getTop, Func<TNode, bool> isGroupHeader, Func<TNode, string> getName,
            Func<TNode, IEnumerable<string>> getCellTexts, DateTime targetLocal, DateTime referenceToday,
            bool descending, DayOfWeek? firstDayOfWeek = null)
        {
            if (nodes == null || nodes.Count == 0) return default;
            DayOfWeek weekStart = firstDayOfWeek ?? CultureInfo.CurrentCulture.DateTimeFormat.FirstDayOfWeek;
            var ordered = new List<TNode>(nodes);
            ordered.Sort((a, b) => getTop(a).CompareTo(getTop(b)));
            var rows = new List<(double Top, DateInterval? Date, DateGroup Group)>();
            var groups = new List<DateGroup>();
            DateGroup activeGroup = null;

            foreach (var node in ordered)
            {
                double top = getTop(node);
                if (double.IsNaN(top) || double.IsInfinity(top)) return default;
                if (isGroupHeader(node))
                {
                    activeGroup = new DateGroup(top, getName(node), referenceToday, weekStart);
                    groups.Add(activeGroup);
                    continue;
                }
                DateInterval? date = null;
                var cells = getCellTexts?.Invoke(node);
                if (cells != null)
                {
                    foreach (string cell in cells)
                    {
                        if (!TryParseRowDate(cell, referenceToday, activeGroup?.SingleDay, out DateInterval parsed))
                            continue;
                        if (date.HasValue) return default;
                        date = parsed;
                    }
                }
                rows.Add((top, date, activeGroup));
            }
            return EvaluateEvidence(rows, groups, targetLocal, referenceToday, descending, weekStart);
        }

        private static ViewportAnchorEvidence EvaluateEvidence(
            List<(double Top, DateInterval? Date, DateGroup Group)> rows, List<DateGroup> groups,
            DateTime target, DateTime today, bool descending, DayOfWeek weekStart,
            bool topCovered = true, bool bottomCovered = true)
        {
            rows.Sort((a, b) => a.Top.CompareTo(b.Top));
            groups.Sort((a, b) => a.Top.CompareTo(b.Top));
            int knownRows = 0, knownGroups = 0;
            foreach (var row in rows) if (row.Date.HasValue) knownRows++;
            foreach (var group in groups) if (group.Known) knownGroups++;
            var unknown = new ViewportAnchorEvidence(ViewportDirection.Unknown, ViewportAnchorSource.None,
                knownRows, knownGroups, null);
            DateInterval? previousRow = null;
            DateTime oldest = DateTime.MaxValue, newest = DateTime.MinValue;
            bool uncovered = false;
            foreach (var row in rows)
            {
                if (row.Group == null) uncovered = true;
                if (!row.Date.HasValue) continue;
                var value = row.Date.Value;
                if (previousRow.HasValue)
                {
                    var previous = previousRow.Value;
                    if (descending ? previous.MaxLocal < value.MinLocal : previous.MinLocal > value.MaxLocal)
                        return unknown;
                }
                if (row.Group != null && row.Group.Known)
                {
                    int rank = DateBucketRank(value.MinLocal, today, weekStart);
                    if (rank < row.Group.MinRank || rank > row.Group.MaxRank) return unknown;
                }
                if (value.MinLocal < oldest) oldest = value.MinLocal;
                if (value.MaxLocal > newest) newest = value.MaxLocal;
                previousRow = value;
            }

            ViewportDirection newerDirection = descending ? ViewportDirection.Up : ViewportDirection.Down;
            ViewportDirection olderDirection = descending ? ViewportDirection.Down : ViewportDirection.Up;
            if (knownRows >= 2)
            {
                bool firstKnown = topCovered && rows[0].Date.HasValue;
                bool lastKnown = bottomCovered && rows[rows.Count - 1].Date.HasValue;
                if (target > newest && (descending ? firstKnown : lastKnown))
                    return new ViewportAnchorEvidence(newerDirection, ViewportAnchorSource.Rows,
                        knownRows, knownGroups, (target.Date - newest.Date).Days);
                if (target < oldest && (descending ? lastKnown : firstKnown))
                    return new ViewportAnchorEvidence(olderDirection, ViewportAnchorSource.Rows,
                        knownRows, knownGroups, (target.Date - oldest.Date).Days);
                if (oldest <= target && target <= newest)
                    return new ViewportAnchorEvidence(ViewportDirection.InBand, ViewportAnchorSource.Rows,
                        knownRows, knownGroups, 0);
            }

            if (knownGroups != groups.Count) return unknown;
            for (int i = 1; i < groups.Count; i++)
            {
                DateGroup previous = groups[i - 1], next = groups[i];
                if (descending ? previous.MaxRank < next.MinRank : previous.MinRank > next.MaxRank)
                    return unknown;
            }
            if (knownGroups == 0 || uncovered) return unknown;
            int minVisible = RankFuture, maxVisible = RankOlder;
            foreach (var group in groups)
            {
                minVisible = Math.Min(minVisible, group.MinRank);
                maxVisible = Math.Max(maxVisible, group.MaxRank);
            }
            int targetRank = DateBucketRank(target, today, weekStart);
            if (targetRank > maxVisible || targetRank < minVisible)
            {
                bool newer = targetRank > maxVisible;
                if ((newer == descending ? !topCovered : !bottomCovered) ||
                    (rows.Count > 0 && (newer == descending ? rows[0].Group : rows[rows.Count - 1].Group) == null))
                    return unknown;
                int edge = newer ? maxVisible : minVisible;
                int? delta = DateBucketDeltaDays(target, today, weekStart, edge, newer);
                return new ViewportAnchorEvidence(newer ? newerDirection : olderDirection, ViewportAnchorSource.Groups,
                    knownRows, knownGroups, delta);
            }
            if (minVisible < targetRank && targetRank < maxVisible)
                return new ViewportAnchorEvidence(ViewportDirection.InBand, ViewportAnchorSource.Groups,
                    knownRows, knownGroups, 0);
            return unknown;
        }

        private static int? DateBucketDeltaDays(DateTime target, DateTime today, DayOfWeek weekStart, int edge, bool newer)
        {
            // All finite edges are in the last two calendar months or tomorrow.
            for (int i = 0; i <= 63; i++)
            {
                DateTime day = today.Date.AddDays(newer ? 1 - i : i - 62);
                if (DateBucketRank(day, today, weekStart) == edge) return (target.Date - day).Days;
            }
            return null;
        }

        internal static int DateBucketRank(DateTime targetLocal, DateTime referenceToday,
            DayOfWeek? firstDayOfWeek = null)
        {
            DayOfWeek weekStart = firstDayOfWeek ?? CultureInfo.CurrentCulture.DateTimeFormat.FirstDayOfWeek;
            DateTime d = targetLocal.Date;
            DateTime t = referenceToday.Date;
            if (d > t) return RankFuture;
            if (d == t) return RankToday;
            if (d == t.AddDays(-1)) return RankYesterday;

            int diffStart = ((int)t.DayOfWeek - (int)weekStart + 7) % 7;
            DateTime startOfThisWeek = t.AddDays(-diffStart);
            if (d >= startOfThisWeek) return RankThisWeekBase + (int)(d - startOfThisWeek).TotalDays;
            if (d >= startOfThisWeek.AddDays(-7)) return RankLastWeek;
            if (d >= startOfThisWeek.AddDays(-14)) return RankTwoWeeksAgo;
            if (d >= startOfThisWeek.AddDays(-21)) return RankThreeWeeksAgo;

            if (d.Year == t.Year && d.Month == t.Month) return RankEarlierThisMonth;
            DateTime startOfLastMonth = new DateTime(t.Year, t.Month, 1).AddMonths(-1);
            if (d >= startOfLastMonth) return RankLastMonth;
            return RankOlder;
        }

        internal static bool TryParseDateGroupRank(string headerName, DateTime referenceToday,
            out int minRank, out int maxRank, out DateTime? singleDay, DayOfWeek? firstDayOfWeek = null)
        {
            minRank = 0;
            maxRank = 0;
            singleDay = null;
            if (string.IsNullOrWhiteSpace(headerName)) return false;

            string cleaned = TrailingItemCountRegex.Replace(headerName.Trim(), string.Empty).Trim();
            string[] parts = cleaned.Split(new[] { ':', '：' }, StringSplitOptions.None);
            if (parts.Length > 1)
            {
                if (!IsDatePrefixChainValid(parts, null)) return false;
                cleaned = parts[parts.Length - 1].Trim();
            }
            cleaned = cleaned.Trim(' ', '\t', '-', '–', '—');
            if (cleaned.Length == 0) return false;

            DayOfWeek weekStart = firstDayOfWeek ?? CultureInfo.CurrentCulture.DateTimeFormat.FirstDayOfWeek;
            DateTime t = referenceToday.Date;
            int diffStart = ((int)t.DayOfWeek - (int)weekStart + 7) % 7;
            DateTime startOfThisWeek = t.AddDays(-diffStart);

            if (EqualsAny(cleaned, "未來", "以後", "下週", "下星期", "Future", "Next Week"))
            {
                minRank = maxRank = RankFuture;
                return true;
            }
            if (EqualsAny(cleaned, "今天", "今日", "Today"))
            {
                minRank = maxRank = RankToday;
                singleDay = t;
                return true;
            }
            if (EqualsAny(cleaned, "昨天", "昨日", "Yesterday"))
            {
                minRank = maxRank = RankYesterday;
                singleDay = t.AddDays(-1);
                return true;
            }
            if (EqualsAny(cleaned, "本週稍早", "這星期稍早", "這週稍早", "本星期稍早", "Earlier this week"))
            {
                minRank = RankThisWeekBase;
                maxRank = Math.Max(RankThisWeekBase, RankThisWeekBase + Math.Max(0, diffStart - 2));
                return true;
            }
            if (EqualsAny(cleaned, "上週", "上星期", "上一週", "上一星期", "Last Week"))
            {
                minRank = maxRank = RankLastWeek;
                return true;
            }
            if (EqualsAny(cleaned, "兩週前", "二週前", "兩星期前", "二星期前", "Two Weeks Ago"))
            {
                minRank = maxRank = RankTwoWeeksAgo;
                return true;
            }
            if (EqualsAny(cleaned, "三週前", "三星期前", "Three Weeks Ago"))
            {
                minRank = maxRank = RankThreeWeeksAgo;
                return true;
            }
            if (EqualsAny(cleaned, "本月稍早", "這個月稍早", "Earlier this Month"))
            {
                minRank = maxRank = RankEarlierThisMonth;
                return true;
            }
            if (EqualsAny(cleaned, "上個月", "上月", "Last Month"))
            {
                minRank = maxRank = RankLastMonth;
                return true;
            }
            if (EqualsAny(cleaned, "更早", "更舊", "較早", "較舊", "Older"))
            {
                minRank = maxRank = RankOlder;
                return true;
            }

            if (TryParseWeekday(cleaned, out DayOfWeek day))
            {
                for (int offset = 2; offset <= diffStart; offset++)
                {
                    DateTime candidate = t.AddDays(-offset);
                    if (candidate >= startOfThisWeek && candidate.DayOfWeek == day)
                    {
                        int rank = RankThisWeekBase + (int)(candidate - startOfThisWeek).TotalDays;
                        minRank = maxRank = rank;
                        singleDay = candidate;
                        return true;
                    }
                }
            }

            return false;
        }

        internal static bool TryParseRowDate(string text, DateTime referenceToday, DateTime? groupSingleDay,
            out DateInterval interval)
        {
            interval = default;
            if (string.IsNullOrWhiteSpace(text)) return false;
            string trimmed = Regex.Replace(text.Trim(), @"\s+", " ");
            if (trimmed.Length > 48) return false;

            // Reject free-form text / subject-like strings unless strictly matching supported shapes.
            if (TryParseFullDateTime(trimmed, out DateTime fullDt))
            {
                DateTime minuteStart = new DateTime(fullDt.Year, fullDt.Month, fullDt.Day, fullDt.Hour, fullDt.Minute, 0);
                interval = new DateInterval(minuteStart, minuteStart.AddMinutes(1).AddTicks(-1));
                return true;
            }

            string noWeekday = StripInlineWeekdayRegex.Replace(trimmed, " ").Trim();
            noWeekday = Regex.Replace(noWeekday, @"\s+", " ");
            if (noWeekday != trimmed && TryParseFullDateTime(noWeekday, out fullDt))
            {
                DateTime minuteStart = new DateTime(fullDt.Year, fullDt.Month, fullDt.Day, fullDt.Hour, fullDt.Minute, 0);
                interval = new DateInterval(minuteStart, minuteStart.AddMinutes(1).AddTicks(-1));
                return true;
            }

            if (TryParseExactInKnownCultures(noWeekday, FullDateOnlyFormats, out DateTime dateOnly))
            {
                DateTime start = dateOnly.Date;
                interval = new DateInterval(start, start.AddDays(1).AddTicks(-1));
                return true;
            }

            var wdMatch = WeekdayDayMonthRegex.Match(trimmed);
            if (wdMatch.Success &&
                TryParseWeekday(wdMatch.Groups["wd"].Value, out DayOfWeek weekday) &&
                int.TryParse(wdMatch.Groups["m"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int month) &&
                int.TryParse(wdMatch.Groups["d"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int day) &&
                month >= 1 && month <= 12 && day >= 1 && day <= 31)
            {
                DateTime resolvedDate = ResolveYearRollover(referenceToday.Date, month, day);
                if (resolvedDate != DateTime.MinValue && resolvedDate.DayOfWeek == weekday)
                {
                    string timePart = wdMatch.Groups["t"].Value?.Trim();
                    if (!string.IsNullOrEmpty(timePart))
                    {
                        if (!TryParseTimeComponent(timePart, out TimeSpan tod)) return false;
                        DateTime minuteStart = resolvedDate.Add(tod);
                        minuteStart = new DateTime(minuteStart.Year, minuteStart.Month, minuteStart.Day,
                            minuteStart.Hour, minuteStart.Minute, 0);
                        interval = new DateInterval(minuteStart, minuteStart.AddMinutes(1).AddTicks(-1));
                        return true;
                    }
                    interval = new DateInterval(resolvedDate, resolvedDate.AddDays(1).AddTicks(-1));
                    return true;
                }
            }

            if (groupSingleDay.HasValue && TimeOnlyRegex.IsMatch(trimmed) && TryParseTimeComponent(trimmed, out TimeSpan onlyTod))
            {
                DateTime dt = groupSingleDay.Value.Date.Add(onlyTod);
                DateTime minuteStart = new DateTime(dt.Year, dt.Month, dt.Day, dt.Hour, dt.Minute, 0);
                interval = new DateInterval(minuteStart, minuteStart.AddMinutes(1).AddTicks(-1));
                return true;
            }

            return false;
        }

        private static bool TryParseFullDateTime(string text, out DateTime parsed) =>
            TryParseExactInKnownCultures(text, FullDateTimeFormats, out parsed);

        private static bool TryParseExactInKnownCultures(string text, string[] formats, out DateTime parsed)
        {
            if (DateTime.TryParseExact(text, formats, ZhTwCulture, DateTimeStyles.AllowWhiteSpaces, out parsed)) return true;
            if (DateTime.TryParseExact(text, formats, EnUsCulture, DateTimeStyles.AllowWhiteSpaces, out parsed)) return true;
            if (DateTime.TryParseExact(text, formats, CultureInfo.CurrentCulture, DateTimeStyles.AllowWhiteSpaces, out parsed)) return true;
            return false;
        }

        private static bool TryParseTimeComponent(string text, out TimeSpan tod)
        {
            tod = default;
            if (!TryParseExactInKnownCultures(text, TimeFormats, out DateTime dt)) return false;
            tod = dt.TimeOfDay;
            return true;
        }

        private static DateTime ResolveYearRollover(DateTime today, int month, int day)
        {
            int year = today.Year;
            if (month == 2 && day == 29 && !DateTime.IsLeapYear(year)) year--;
            if (day > DateTime.DaysInMonth(year, month)) return DateTime.MinValue;
            DateTime candidate = new DateTime(year, month, day);
            if (candidate > today.AddDays(1))
            {
                int prevYear = year - 1;
                if (month == 2 && day == 29 && !DateTime.IsLeapYear(prevYear)) return DateTime.MinValue;
                candidate = new DateTime(prevYear, month, day);
            }
            return candidate;
        }

        private static bool TryParseWeekday(string text, out DayOfWeek day)
        {
            switch (text.Trim().ToLowerInvariant())
            {
                case "星期日": case "週日": case "禮拜日": case "sunday": case "sun": day = DayOfWeek.Sunday; return true;
                case "星期一": case "週一": case "禮拜一": case "monday": case "mon": day = DayOfWeek.Monday; return true;
                case "星期二": case "週二": case "禮拜二": case "tuesday": case "tue": day = DayOfWeek.Tuesday; return true;
                case "星期三": case "週三": case "禮拜三": case "wednesday": case "wed": day = DayOfWeek.Wednesday; return true;
                case "星期四": case "週四": case "禮拜四": case "thursday": case "thu": day = DayOfWeek.Thursday; return true;
                case "星期五": case "週五": case "禮拜五": case "friday": case "fri": day = DayOfWeek.Friday; return true;
                case "星期六": case "週六": case "禮拜六": case "saturday": case "sat": day = DayOfWeek.Saturday; return true;
                default: day = default; return false;
            }
        }

        private static bool EqualsAny(string text, params string[] candidates)
        {
            foreach (string candidate in candidates)
            {
                if (string.Equals(text, candidate, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }
    }
}
