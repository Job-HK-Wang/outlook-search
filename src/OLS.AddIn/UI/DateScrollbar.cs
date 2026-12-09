using System;
using System.Windows;
using System.Windows.Automation;

namespace OLS.AddIn
{
    internal sealed class DateScrollbar
    {
        private readonly RangeValuePattern pattern;

        private DateScrollbar(RangeValuePattern pattern) => this.pattern = pattern;

        internal static DateScrollbar Find(IntPtr grid, AutomationElement list, double scale, Func<bool> current)
        {
            if (!current() || new IntPtr(list.Current.NativeWindowHandle) != grid) return null;
            Rect gridBounds = list.Current.BoundingRectangle;
            var walker = TreeWalker.RawViewWalker;
            RangeValuePattern match = FindVerticalRangePattern<AutomationElement, RangeValuePattern>(
                list,
                gridBounds,
                scale,
                current,
                node => walker.GetFirstChild(node),
                node => walker.GetNextSibling(node),
                node => walker.GetParent(node),
                node =>
                {
                    var properties = node.Current;
                    bool isScrollbar = properties.ControlType == ControlType.ScrollBar ||
                        properties.ClassName.IndexOf("scrollbar", StringComparison.OrdinalIgnoreCase) >= 0;
                    return (isScrollbar, properties.IsOffscreen, properties.BoundingRectangle);
                },
                element => element.TryGetCurrentPattern(RangeValuePattern.Pattern, out object raw) &&
                    raw is RangeValuePattern candidate && Read(candidate).IsUsable ? candidate : null,
                (a, b) => Automation.Compare(a, b));
            return match != null && current() ? new DateScrollbar(match) : null;
        }

        internal static TPattern FindVerticalRangePattern<TNode, TPattern>(
            TNode list,
            Rect gridBounds,
            double scale,
            Func<bool> current,
            Func<TNode, TNode> firstChild,
            Func<TNode, TNode> nextSibling,
            Func<TNode, TNode> parent,
            Func<TNode, (bool Scrollbar, bool Offscreen, Rect Bounds)> inspect,
            Func<TNode, TPattern> readRange,
            Func<TNode, TNode, bool> sameNode)
            where TNode : class
            where TPattern : class
        {
            if (list == null || !current()) return null;
            TPattern match = null;
            int inspected = 0;

            bool FindRange(TNode element, int depth)
            {
                if (!current() || inspected++ >= 12) return false;
                TPattern candidate = readRange(element);
                if (candidate != null)
                {
                    if (match != null) return false;
                    match = candidate;
                }
                if (depth == 3) return true;
                for (TNode child = firstChild(element); child != null && current(); child = nextSibling(child))
                    if (!FindRange(child, depth + 1) || !current()) return false;
                return current();
            }

            bool InspectCandidate(TNode candidateNode)
            {
                var info = inspect(candidateNode);
                if (!current()) return false;
                if (!info.Scrollbar || info.Offscreen || !IsVerticalEdge(gridBounds, info.Bounds, scale)) return true;
                inspected = 0;
                return FindRange(candidateNode, 0);
            }

            TNode node = firstChild(list);
            for (int i = 0; node != null && i < 128 && current(); i++, node = nextSibling(node))
                if (!InspectCandidate(node)) return null;
            if (!current()) return null;
            if (match != null) return match;

            TNode host = parent(list);
            if (host == null || !current()) return null;
            TNode sibling = firstChild(host);
            for (int i = 0; sibling != null && i < 32 && current(); i++, sibling = nextSibling(sibling))
                if (!sameNode(sibling, list) && !InspectCandidate(sibling)) return null;
            return current() ? match : null;
        }

        internal static bool IsVerticalEdge(Rect grid, Rect bar, double scale)
        {
            if (grid.IsEmpty || bar.IsEmpty || grid.Height <= 0 || bar.Width <= 0 || bar.Height <= 2 * bar.Width)
                return false;
            double overlap = Math.Min(bar.Bottom, grid.Bottom) - Math.Max(bar.Top, grid.Top);
            double edge = Math.Min(Math.Abs(bar.Left - grid.Right), Math.Abs(bar.Right - grid.Right));
            edge = Math.Min(edge, Math.Min(Math.Abs(bar.Right - grid.Left), Math.Abs(bar.Left - grid.Left)));
            return overlap >= 0.6 * grid.Height && bar.Width <= 45 * scale && edge <= 45 * scale;
        }

        private static Position Read(RangeValuePattern value)
        {
            var info = value.Current;
            return new Position(info.Value, info.Minimum, info.Maximum, info.SmallChange, info.LargeChange, info.IsReadOnly);
        }

        internal Position Read() => Read(pattern);

        internal bool Move(Position before, double target, Func<bool> current)
        {
            if (!current() || !before.SameValue(Read()) || target < before.Minimum || target > before.Maximum ||
                !current()) return false;
            pattern.SetValue(target);
            return true;
        }

        internal readonly struct Position
        {
            internal readonly double Value, Minimum, Maximum;
            private readonly double smallChange, largeChange;
            private readonly bool readOnly;

            internal Position(double value, double minimum, double maximum, double small, double large, bool readOnly)
            {
                Value = value;
                Minimum = minimum;
                Maximum = maximum;
                smallChange = small;
                largeChange = large;
                this.readOnly = readOnly;
            }

            private double Span => Maximum - Minimum;
            internal bool IsUsable => !readOnly && Value >= Minimum && Value <= Maximum && IsPositiveFinite(Span);
            private static bool IsPositiveFinite(double value) => value > 0 && !double.IsInfinity(value);

            internal bool SameRange(Position other) => other.IsUsable && Minimum == other.Minimum && Maximum == other.Maximum;
            internal bool SameValue(Position other) => SameRange(other) && Value == other.Value;
            internal bool MovedToward(Position next, int direction) => SameRange(next) && direction * (next.Value - Value) > 0;

            private bool TryInterval(double lowerPercent, double upperPercent, out double lower, out double upper)
            {
                lower = upper = 0;
                if (!IsUsable || !(lowerPercent >= 0 && upperPercent >= lowerPercent && upperPercent <= 100))
                    return false;
                lower = lowerPercent == 0 ? Minimum : Minimum + Span * (lowerPercent / 100);
                upper = upperPercent == 100 ? Maximum : Minimum + Span * (upperPercent / 100);
                return true;
            }

            internal double DistanceToInterval(double lowerPercent, double upperPercent) =>
                TryInterval(lowerPercent, upperPercent, out double lower, out double upper)
                    ? Math.Max(0, Math.Max(lower - Value, Value - upper)) : double.NaN;

            internal double? Target(double lowerPercent, double upperPercent, bool correcting)
            {
                if (!TryInterval(lowerPercent, upperPercent, out double lower, out double upper)) return null;
                double center = lower + (upper - lower) / 2;
                double distance = center - Value;
                if (distance == 0) return null;
                int direction = Math.Sign(distance);
                bool hasSmallChange = IsPositiveFinite(smallChange);
                double small = hasSmallChange ? smallChange : 1;
                double distanceToInterval = Math.Max(lower - Value, Value - upper);
                if (distanceToInterval <= 0)
                {
                    if (!hasSmallChange) return null;
                    double next = Value + direction * small;
                    // A whole increment can improve a fractional error without
                    // leaving the estimated band. Ignore floating-point ties.
                    return next >= lower && next <= upper && Math.Abs(center - next) + small * 1e-6 < Math.Abs(distance)
                        ? next : (double?)null;
                }

                double page = IsPositiveFinite(largeChange) ? largeChange : 3 * small;
                double steps;
                if (!correcting && hasSmallChange && IsPositiveFinite(largeChange) && largeChange >= small &&
                    distanceToInterval / page > 2)
                {
                    // The estimated rank only gives a band. Approach its near
                    // edge in native scrollbar units and confirm each move.
                    steps = Math.Floor(Math.Min(4096, Math.Min(Span * 0.25, distanceToInterval * 0.8) / small));
                    if (steps < 1) return null;
                }
                else
                {
                    double maxSteps = Math.Min(correcting ? 3 : 8, Math.Floor(page / small));
                    if (maxSteps < 1) return null;
                    steps = Math.Min(maxSteps, Math.Floor(Math.Abs(distance) / small));
                    if (steps < 1)
                    {
                        if (correcting) return null;
                        steps = 1;
                    }
                }

                double target = Math.Max(Minimum, Math.Min(Maximum, Value + direction * steps * small));
                return target == Value ? (double?)null : target;
            }

            internal double? PageStep(int direction) => PageStep(direction, 1);

            internal double? PageStep(int direction, int pages)
            {
                if (!IsUsable || direction == 0) return null;
                int dir = Math.Sign(direction);
                int count = Math.Max(1, Math.Min(4, pages));
                double small = IsPositiveFinite(smallChange) ? smallChange : 1;
                double page = IsPositiveFinite(largeChange) ? largeChange : 3 * small;
                double steps = Math.Max(1, Math.Floor(page / small)) * count;
                double target = Math.Max(Minimum, Math.Min(Maximum, Value + dir * steps * small));
                return target == Value ? (double?)null : target;
            }
        }
    }
}
