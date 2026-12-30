using System.Globalization;

namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // Text line height, label gaps and the least label distances, all in units of the label font size.
    // Measured in chart exports of Word and PowerPoint with 10 point labels on axes of 24 to 3000 steps.
    private const double LabelLineHeight = 1.221D;
    private const double LabelGap = 0.45D;
    private const double LeastLabelDistance = 1.465D;
    private const double LeastTwoMonthDistance = 1.9D;
    private const double LeastSlantedLabelDistance = 2.07D;

    /// <summary>
    /// The slots of a date axis, one for every day, month or year between its limits. Dates beyond the limits lie outside of them.
    /// Serial dates that go in or come out count from the first day of the chart's own date system.
    /// </summary>
    internal sealed class DateSlots {
        private const double FirstSerial = -657434D, LastSerial = 2958465D;
        private readonly DateTime _first;
        private readonly OfficeChartDateUnit _unit;
        private readonly OfficeChartDateAxis _axis;
        private readonly double _offset;

        private DateSlots(OfficeChartDateAxis axis, OfficeChartDateUnit unit, DateTime first, DateTime?[] dates, int count, double offset) {
            _offset = offset; _axis = axis; _unit = unit; _first = first; Count = count;
            // Trendlines are fitted to the start of each month or year, where its points are drawn.
            Serials = Array.ConvertAll(dates, date => date.HasValue ? ToSerial(StartOf(date.Value, unit)) : double.NaN);
            int[] slots = Array.ConvertAll(dates, date => date.HasValue ? GetSlot(first, date.Value, unit) : -1);
            Slots = slots;
            Order = Enumerable.Range(0, slots.Length).Where(index => dates[index].HasValue).OrderBy(index => slots[index]).ToArray();
            Clips = Order.Any(index => slots[index] < 0 || slots[index] >= count);
        }

        /// <summary>The slot of every category; one without a date lies before the axis and is not drawn.</summary>
        internal int[] Slots { get; }

        internal int Count { get; }

        /// <summary>The time between two slots, chosen from the dates when the axis names none.</summary>
        internal OfficeChartDateUnit BaseUnit => _unit;

        /// <summary>The slot of the first calendar day, where Office crosses an axis whose dates start before it; zero on other axes.</summary>
        internal int CalendarSlot => _first.ToOADate() < 0D ? Math.Min(Count, GetSlot(_first, DateTime.FromOADate(0D), _unit)) : 0;

        /// <summary>The serial date that starts the slot of every category; not a number without a date.</summary>
        internal double[] Serials { get; }

        /// <summary>Whether categories lie beyond the axis limits.</summary>
        internal bool Clips { get; }

        internal bool IsVisible(int category) => Slots[category] >= 0 && Slots[category] < Count;

        /// <summary>The serial dates at both ends of the axis.</summary>
        internal (double Start, double End) Extent => (ToSerial(_first), ToSerial(AddUnits(_first, Count, _unit)));

        /// <summary>The categories that have a date, in the order in which lines and areas join them.</summary>
        internal int[] Order { get; }

        /// <summary>Places categories that are serial dates, leaving out empty ones; null when another one is not a date.</summary>
        internal static DateSlots? Create(OfficeChartDateAxis axis, IReadOnlyList<string> categories, bool date1904, double backward = 0D, double forward = 0D) {
            double offset = date1904 ? OfficeIMO.Spreadsheet.SpreadsheetNumberFormatDisplay.Date1904Offset : 0D;
            var places = new DateTime?[categories.Count];
            for (int index = 0; index < places.Length; index++) {
                if (string.IsNullOrWhiteSpace(categories[index])) continue;
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(categories[index], NumberStyles.Float, CultureInfo.InvariantCulture, out double serial) ||
                    !(serial + offset >= FirstSerial) || serial + offset >= 2958466D) return null;
                places[index] = DateTime.FromOADate(Math.Floor(serial + offset));
            }
            DateTime[] dates = places.Where(date => date.HasValue).Select(date => date!.Value).ToArray();
            if (dates.Length == 0) return null;
            OfficeChartDateUnit unit = axis.BaseUnit ?? GetBaseUnit(dates);
            // Forecasts lengthen the axis, but not beyond a stored limit.
            DateTime first = ToDate(axis.Minimum + offset) ?? AddUnits(dates.Min(), -backward, unit);
            DateTime last = ToDate(axis.Maximum + offset) ?? AddUnits(dates.Max(), forward, unit);
            first = StartOf(first, unit);
            return new DateSlots(axis, unit, first, places, Math.Max(0, GetSlot(first, last, unit)) + 1, offset);
        }

        private double ToSerial(DateTime date) => date.ToOADate() - _offset;

        private static DateTime StartOf(DateTime date, OfficeChartDateUnit unit) =>
            unit == OfficeChartDateUnit.Days ? date : new DateTime(date.Year, unit == OfficeChartDateUnit.Months ? date.Month : 1, 1);

        private static DateTime? ToDate(double? serial) => serial is double value && IsFiniteChartValue(value)
            ? DateTime.FromOADate(Math.Floor(Math.Max(FirstSerial, Math.Min(LastSerial, value)))) : null;

        private static DateTime AddUnits(DateTime date, double units, OfficeChartDateUnit unit) {
            if (!(Math.Abs(units) >= 1D)) return date;
            if (unit == OfficeChartDateUnit.Days)
                return DateTime.FromOADate(Math.Max(Math.Min(0D, date.ToOADate()), Math.Min(LastSerial, date.ToOADate() + Math.Truncate(units))));
            double steps = Math.Truncate(Math.Max(-1E6D, Math.Min(1E6D, units))) * (unit == OfficeChartDateUnit.Years ? 12D : 1D);
            int month = (int)Math.Max(Math.Min(1900D * 12D, date.Year * 12D + date.Month - 1D), Math.Min(9999D * 12D + 11D, date.Year * 12D + date.Month - 1D + steps));
            return new DateTime(month / 12, month % 12 + 1, Math.Min(date.Day, DateTime.DaysInMonth(month / 12, month % 12 + 1)));
        }

        /// <summary>Moves a serial date by steps of the axis, as the length of a forecast counts them.</summary>
        internal double Move(double serial, double units) => _unit == OfficeChartDateUnit.Days
            ? serial + units : ToSerial(AddUnits(DateTime.FromOADate(serial + _offset), units, _unit));

        /// <summary>The slot of a serial date with the part of the month or year that has passed; not a number outside the calendar.</summary>
        internal double GetPosition(double serial) {
            if (_unit == OfficeChartDateUnit.Days) return serial - ToSerial(_first);
            serial += _offset;
            if (!(serial >= FirstSerial && serial < LastSerial + 1D)) return double.NaN;
            DateTime date = DateTime.FromOADate(serial);
            double passed = _unit == OfficeChartDateUnit.Months
                ? (date.Day - 1D) / DateTime.DaysInMonth(date.Year, date.Month)
                : (date.DayOfYear - 1D) / (DateTime.IsLeapYear(date.Year) ? 366D : 365D);
            return GetSlot(_first, date, _unit) + passed;
        }

        // Dates at least 28 days apart are drawn by month, dates at least 365 days apart by year.
        private static OfficeChartDateUnit GetBaseUnit(DateTime[] dates) {
            DateTime[] sorted = dates.Distinct().OrderBy(date => date).ToArray();
            if (sorted.Length < 2) return OfficeChartDateUnit.Days;
            double gap = Enumerable.Range(1, sorted.Length - 1).Min(index => (sorted[index] - sorted[index - 1]).TotalDays);
            return gap >= 365D ? OfficeChartDateUnit.Years : gap >= 28D ? OfficeChartDateUnit.Months : OfficeChartDateUnit.Days;
        }

        private static int GetSlot(DateTime first, DateTime date, OfficeChartDateUnit unit) => unit switch {
            OfficeChartDateUnit.Days => (int)(date - first).TotalDays,
            OfficeChartDateUnit.Months => (date.Year - first.Year) * 12 + date.Month - first.Month,
            _ => date.Year - first.Year
        };

        internal double GetSlot(double serial) => serial + _offset >= FirstSerial && serial + _offset < 2958466D
            ? Math.Max(0, Math.Min(Count - 1, GetSlot(_first, DateTime.FromOADate(Math.Floor(serial + _offset)), _unit))) : 0D;

        /// <summary>The slots that start a label step, up to and including the end of the axis.</summary>
        internal List<int> GetMajorSlots(double slotWidth, double fontSize) {
            if (_axis.MajorUnit is double step && step >= 1D) {
                // Steps far below a point would only paint the axis solid.
                if (GetSlots((int)Math.Min(step, 1_000_000D), _axis.MajorTimeUnit ?? _unit, 10_000) is { } stored) return stored;
            }
            (int automatic, OfficeChartDateUnit unit) = GetAutomaticStep(slotWidth, fontSize);
            return GetSlots(automatic, unit, int.MaxValue)!;
        }

        private (int Step, OfficeChartDateUnit Unit) GetAutomaticStep(double slotWidth, double fontSize) {
            double least = LeastLabelDistance * fontSize;
            if (_unit == OfficeChartDateUnit.Days) {
                if (slotWidth >= least) return (1, OfficeChartDateUnit.Days);
                if (slotWidth * 2D >= least) return (2, OfficeChartDateUnit.Days);
                // Weeks need more room on wider axes: 24 of 400 points are enough, 25 of 544 are not.
                if (slotWidth * 7D >= LabelLineHeight * fontSize + slotWidth * Count / 40D) return (7, OfficeChartDateUnit.Days);
                if (slotWidth * 30.4D >= least) return (1, OfficeChartDateUnit.Months);
                if (slotWidth * 60.8D >= LeastTwoMonthDistance * fontSize) return (2, OfficeChartDateUnit.Months);
                return ((int)Math.Max(1D, Math.Ceiling(least / (slotWidth * 365.25D))), OfficeChartDateUnit.Years);
            }
            return ((int)Math.Max(1D, Math.Ceiling(least / slotWidth - 1E-6)), _unit);
        }

        /// <summary>The slots that start a stored minor step. Without a usable one they are a single unit of the label step apart.</summary>
        internal List<int> GetMinorSlots(double slotWidth, double fontSize) {
            if (_axis.MinorUnit is double step && step >= 1D) {
                if (GetSlots((int)Math.Min(step, 1_000_000D), _axis.MinorTimeUnit ?? _unit, 10_000) is { } stored) return stored;
            }
            return GetSlots(1, _axis.MajorUnit is >= 1D ? _axis.MajorTimeUnit ?? _unit : GetAutomaticStep(slotWidth, fontSize).Unit, 10_000) ??
                GetMajorSlots(slotWidth, fontSize);
        }

        // The slots a step apart, or null as soon as there are more than the limit.
        private List<int>? GetSlots(int step, OfficeChartDateUnit unit, int limit) {
            var result = new List<int> { 0 };
            // A step below the base unit starts a label at every slot.
            for (long index = step; ; index += step) {
                long slot;
                if (unit == _unit) slot = index;
                else {
                    long months = unit == OfficeChartDateUnit.Years ? index * 12L : index;
                    double days = unit == OfficeChartDateUnit.Days ? index : 0D;
                    if (unit != OfficeChartDateUnit.Days && (_first.Year - 1) * 12L + _first.Month - 1 + months >= 9999L * 12L ||
                        days > (DateTime.MaxValue.Date - _first).TotalDays) break;
                    slot = GetSlot(_first, unit == OfficeChartDateUnit.Days ? _first.AddDays(days) : _first.AddMonths((int)months), _unit);
                }
                if (slot > Count) break;
                if (slot <= result[result.Count - 1]) continue;
                if (result.Count == limit) return null;
                result.Add((int)slot);
            }
            return result;
        }

        internal string GetLabel(int slot) {
            DateTime date = _unit switch {
                OfficeChartDateUnit.Days => _first.AddDays(slot),
                OfficeChartDateUnit.Months => _first.AddMonths(slot),
                _ => _first.AddYears(slot)
            };
            // Days before the calendar have no names.
            if (date.ToOADate() < 0D) return string.Empty;
            double serial = ToSerial(date);
            return TryFormatDataLabelValue(serial, _axis.NumberFormat, out string? text, _offset != 0D) ? text! : serial.ToString("0", LabelCulture);
        }
    }

    private static OfficeChartLayout WithDateSlots(OfficeChartSnapshot snapshot, OfficeChartLayout layout) {
        if (layout.PlotDetails is not { DateAxis: { } axis } details) return layout;
        // A surface has its categories side by side in the stored order, whatever their dates are.
        if (details.ThreeD?.Surface != null)
            return layout with { CategoryAxisNumberFormat = axis.NumberFormat ?? layout.CategoryAxisNumberFormat, PlotDetails = details with { DateAxis = null } };
        double backward = 0D, forward = 0D;
        foreach (OfficeSeries series in snapshot.Data.Series) {
            if (series.Trendline is not { } trendline || trendline.Type == OfficeChartTrendlineType.MovingAverage) continue;
            backward = Math.Max(backward, trendline.Backward);
            forward = Math.Max(forward, trendline.Forward);
        }
        DateSlots? slots = DateSlots.Create(axis, snapshot.Data.Categories, details.Date1904, backward, forward);
        if (slots != null && GetSmoothedOverhang(snapshot, layout, slots) is var (before, after) && (before > 0D || after > 0D))
            slots = DateSlots.Create(axis, snapshot.Data.Categories, details.Date1904, Math.Max(backward, before), Math.Max(forward, after));
        if (slots == null && snapshot.Data.Categories.Any(category => !string.IsNullOrWhiteSpace(category)))
            ReportRenderApproximation(snapshot.Name, "Dates outside the calendar are placed side by side instead of along a date axis.");
        // Every point keeps its own place when the categories are not dates.
        return layout with {
            CategoryAxisNumberFormat = slots == null ? layout.CategoryAxisNumberFormat : axis.NumberFormat ?? layout.CategoryAxisNumberFormat,
            PlotDetails = details with { DateSlots = slots }
        };
    }

    // A smoothed line through uneven dates can turn back before its first point or beyond its last one, for which Office
    // lengthens the axis by whole steps.
    private static (double Before, double After) GetSmoothedOverhang(OfficeChartSnapshot snapshot, OfficeChartLayout layout, DateSlots slots) {
        double first = slots.Slots[slots.Order[0]], last = slots.Slots[slots.Order[slots.Order.Length - 1]], before = 0D, after = 0D;
        foreach (OfficeSeries series in snapshot.Data.Series) {
            if (series.LineDetails?.Smooth != true || !IsLineChart(GetEffectiveSeriesKind(snapshot, series))) continue;
            OfficePoint[] points = Array.ConvertAll(slots.Order, index => new OfficePoint(slots.Slots[index], 0D));
            bool[] plotted = Array.ConvertAll(slots.Order, index => TryGetSeriesValue(series, index, out _));
            if (layout.BlankDisplay == OfficeChartBlankDisplay.Span) CompactPlottedPoints(points, plotted, out points, out plotted);
            foreach (OfficePoint point in CreateSmoothLine(points, plotted, out _)) {
                before = Math.Max(before, Math.Truncate(first - point.X));
                after = Math.Max(after, Math.Truncate(point.X - last));
            }
        }
        return (before, after);
    }

    private static int GetCategorySlotCount(int categoryCount, OfficeChartLayout layout) => layout.PlotDetails?.DateSlots?.Count ?? categoryCount;

    // The intervals between tick marks, or category slots, that share the length of the axis.
    private static int GetCategoryIntervals(OfficeChartSnapshot snapshot, OfficeChartLayout layout) {
        int count = GetCategorySlotCount(snapshot.Data.Categories.Count, layout);
        return Math.Max(1, UsesTickMarkCategoryPoints(snapshot, layout) ? count - 1 : count);
    }

    /// <summary>The major or minor steps of a date axis as shares of its length, in drawing direction; null on other axes.</summary>
    private static IReadOnlyList<double>? GetDateTickFractions(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double length, bool horizontalBars,
        bool minor = false) {
        if (layout.PlotDetails?.DateSlots is not { } slots) return null;
        int intervals = GetCategoryIntervals(snapshot, layout);
        bool fromEnd = layout.ReverseCategoryAxis != horizontalBars;
        double slotLength = length / intervals, fontSize = layout.AxisLabelFontSize.ToPoints();
        return (minor ? slots.GetMinorSlots(slotLength, fontSize) : slots.GetMajorSlots(slotLength, fontSize)).Where(slot => slot <= intervals)
            .Select(slot => fromEnd ? 1D - slot / (double)intervals : slot / (double)intervals).ToArray();
    }

    /// <summary>Whether a category lies between the limits of a date axis; other axes show every category.</summary>
    private static bool IsVisibleCategory(int category, OfficeChartLayout layout) => layout.PlotDetails?.DateSlots?.IsVisible(category) != false;

    /// <summary>Cuts a line that runs along the date axis at the edges of the plot.</summary>
    private static void ClipToDateLimits(ref OfficePoint[] points, ref bool[] plotted, double start, double length, OfficeChartLayout layout,
        bool smoothed = false) {
        // A smoothed line can leave the axis although all of its points lie on it.
        if (layout.PlotDetails?.DateSlots is not { } dates || !dates.Clips && !smoothed) return;
        double end = start + length;
        var clipped = new List<OfficePoint>(points.Length + 2);
        var visible = new List<bool>(points.Length + 2);
        for (int index = 0; index < points.Length; index++) {
            OfficePoint to = points[index];
            if (!plotted[index] || index == 0 || !plotted[index - 1]) {
                Add(to, plotted[index] && to.X >= start && to.X <= end);
                continue;
            }
            OfficePoint from = points[index - 1];
            double entry = 0D, exit = 1D, delta = to.X - from.X;
            if (!Clip(-delta, from.X - start, ref entry, ref exit) || !Clip(delta, end - from.X, ref entry, ref exit)) {
                Add(to, false);
                continue;
            }
            if (entry > 0D) Add(At(entry), true);
            Add(exit < 1D ? At(exit) : to, true);
            if (exit < 1D) Add(to, false);

            OfficePoint At(double share) => new OfficePoint(from.X + delta * share, from.Y + (to.Y - from.Y) * share);
        }
        points = clipped.ToArray();
        plotted = visible.ToArray();

        void Add(OfficePoint point, bool shown) {
            clipped.Add(point);
            visible.Add(shown);
        }
    }

    private static List<OfficePoint> ClipToDateLimits(List<OfficePoint> run, double start, double length, OfficeChartLayout layout) {
        OfficePoint[] points = run.ToArray();
        bool[] plotted = Enumerable.Repeat(true, points.Length).ToArray();
        ClipToDateLimits(ref points, ref plotted, start, length, layout);
        return points.Where((_, index) => plotted[index]).ToList();
    }

    /// <summary>The position of a serial date along the category axis.</summary>
    private static double DateToPixel(DateSlots dates, double serial, double start, double length, bool onTickMarks, bool fromEnd) {
        double slot = dates.GetPosition(serial);
        if (fromEnd) slot = dates.Count - 1 - slot;
        return start + length * (slot + (onTickMarks ? 0D : 0.5D)) / Math.Max(1, onTickMarks ? dates.Count - 1 : dates.Count);
    }

    private static IEnumerable<int> GetCategoryOrder(int categoryCount, OfficeChartLayout layout) =>
        layout.PlotDetails?.DateSlots?.Order ?? Enumerable.Range(0, categoryCount);
}
