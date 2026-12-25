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

    /// <summary>The slots of a date axis, one for every day, month or year from the first date to the last.</summary>
    internal sealed class DateSlots {
        private readonly DateTime _first;
        private readonly OfficeChartDateUnit _unit;
        private readonly OfficeChartDateAxis _axis;

        private DateSlots(OfficeChartDateAxis axis, OfficeChartDateUnit unit, DateTime first, int[] slots, int count) {
            _axis = axis; _unit = unit; _first = first; Slots = slots; Count = count;
            Order = Enumerable.Range(0, slots.Length).OrderBy(index => slots[index]).ToArray();
        }

        /// <summary>The slot of every category.</summary>
        internal int[] Slots { get; }

        internal int Count { get; }

        /// <summary>The categories by date, in which lines and areas join them.</summary>
        internal int[] Order { get; }

        /// <summary>Places categories that are serial dates; null when one of them is not.</summary>
        internal static DateSlots? Create(OfficeChartDateAxis axis, IReadOnlyList<string> categories) {
            var dates = new DateTime[categories.Count];
            for (int index = 0; index < dates.Length; index++) {
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(categories[index], NumberStyles.Float, CultureInfo.InvariantCulture, out double serial) ||
                    !(serial >= 0D) || serial >= 2958466D) return null;
                dates[index] = DateTime.FromOADate(Math.Floor(serial));
            }
            if (dates.Length == 0) return null;
            DateTime first = dates.Min();
            OfficeChartDateUnit unit = axis.BaseUnit ?? GetBaseUnit(dates);
            if (unit != OfficeChartDateUnit.Days) first = new DateTime(first.Year, unit == OfficeChartDateUnit.Months ? first.Month : 1, 1);
            int[] slots = Array.ConvertAll(dates, date => GetSlot(first, date, unit));
            return new DateSlots(axis, unit, first, slots, slots.Max() + 1);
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

        internal double GetSlot(double serial) => serial >= 0D && serial < 2958466D
            ? Math.Max(0, Math.Min(Count - 1, GetSlot(_first, DateTime.FromOADate(Math.Floor(serial)), _unit))) : 0D;

        /// <summary>The slots that start a label step, up to and including the end of the axis.</summary>
        internal List<int> GetMajorSlots(double slotWidth, double fontSize) {
            if (_axis.MajorUnit is double step && step >= 1D)
                return GetMajorSlots((int)Math.Min(step, 1_000_000D), _axis.MajorTimeUnit ?? _unit);
            double least = LeastLabelDistance * fontSize;
            if (_unit == OfficeChartDateUnit.Days) {
                if (slotWidth >= least) return GetMajorSlots(1, OfficeChartDateUnit.Days);
                if (slotWidth * 2D >= least) return GetMajorSlots(2, OfficeChartDateUnit.Days);
                // Weeks need more room on wider axes: 24 of 400 points are enough, 25 of 544 are not.
                if (slotWidth * 7D >= LabelLineHeight * fontSize + slotWidth * Count / 40D) return GetMajorSlots(7, OfficeChartDateUnit.Days);
                if (slotWidth * 30.4D >= least) return GetMajorSlots(1, OfficeChartDateUnit.Months);
                if (slotWidth * 60.8D >= LeastTwoMonthDistance * fontSize) return GetMajorSlots(2, OfficeChartDateUnit.Months);
                return GetMajorSlots((int)Math.Max(1D, Math.Ceiling(least / (slotWidth * 365.25D))), OfficeChartDateUnit.Years);
            }
            return GetMajorSlots((int)Math.Max(1D, Math.Ceiling(least / slotWidth - 1E-6)), _unit);
        }

        private List<int> GetMajorSlots(int step, OfficeChartDateUnit unit) {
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
                if (slot > result[result.Count - 1]) result.Add((int)slot);
            }
            return result;
        }

        internal string GetLabel(int slot) {
            DateTime date = _unit switch {
                OfficeChartDateUnit.Days => _first.AddDays(slot),
                OfficeChartDateUnit.Months => _first.AddMonths(slot),
                _ => _first.AddYears(slot)
            };
            double serial = date.ToOADate();
            return TryFormatDataLabelValue(serial, _axis.NumberFormat, out string? text) ? text! : serial.ToString("0", LabelCulture);
        }
    }

    private static OfficeChartLayout WithDateSlots(OfficeChartSnapshot snapshot, OfficeChartLayout layout) {
        if (layout.PlotDetails is not { DateAxis: { } axis } details) return layout;
        DateSlots? slots = DateSlots.Create(axis, snapshot.Data.Categories);
        // Every point keeps its own place when the categories are not dates.
        return layout with {
            CategoryAxisNumberFormat = slots == null ? layout.CategoryAxisNumberFormat : axis.NumberFormat ?? layout.CategoryAxisNumberFormat,
            PlotDetails = details with { DateSlots = slots }
        };
    }

    private static int GetCategorySlotCount(int categoryCount, OfficeChartLayout layout) => layout.PlotDetails?.DateSlots?.Count ?? categoryCount;

    // The intervals between tick marks, or category slots, that share the length of the axis.
    private static int GetCategoryIntervals(OfficeChartSnapshot snapshot, OfficeChartLayout layout) {
        int count = GetCategorySlotCount(snapshot.Data.Categories.Count, layout);
        return Math.Max(1, UsesTickMarkCategoryPoints(snapshot, layout) ? count - 1 : count);
    }

    /// <summary>The tick marks of a date axis as shares of its length, in drawing direction; null on other axes.</summary>
    private static IReadOnlyList<double>? GetDateTickFractions(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double length, bool horizontalBars) {
        if (layout.PlotDetails?.DateSlots is not { } slots) return null;
        int intervals = GetCategoryIntervals(snapshot, layout);
        bool fromEnd = layout.ReverseCategoryAxis != horizontalBars;
        return slots.GetMajorSlots(length / intervals, layout.AxisLabelFontSize.ToPoints()).Where(slot => slot <= intervals)
            .Select(slot => fromEnd ? 1D - slot / (double)intervals : slot / (double)intervals).ToArray();
    }

    private static IEnumerable<int> GetCategoryOrder(int categoryCount, OfficeChartLayout layout) =>
        layout.PlotDetails?.DateSlots?.Order ?? Enumerable.Range(0, categoryCount);
}
