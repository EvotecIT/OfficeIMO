using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly HashSet<IElement> _reportedTablePercentageHeights = new HashSet<IElement>();

    /// <summary>Measures percentage tracks as auto before the definite table grid distributes its height.</summary>
    private HtmlRenderBoxStyle PrepareTablePercentageHeight(HtmlRenderBoxStyle style, HtmlRenderBoxStyle tableStyle) {
        if (!tableStyle.ExplicitHeight.HasValue || style.TablePercentageHeight.Length == 0) return style;
        HtmlRenderBoxStyle measured = style.Clone();
        double? absoluteTerm = _styleResolver.ResolveTablePercentageHeight(style, 0D);
        measured.ExplicitHeight = absoluteTerm > 0D ? absoluteTerm : null;
        return measured;
    }

    /// <summary>The rows of one row group, or a run of rows without one. Table height goes to groups first and then to the rows of each.</summary>
    private sealed class TableRowSection {
        internal TableRowSection(IReadOnlyList<TableRowLayout> rows, int start, int end, double spacing) {
            var section = new TableRowLayout[end - start];
            for (int index = start; index < end; index++) section[index - start] = rows[index];
            Rows = section;
            Spacing = spacing * (Rows.Count - 1);
            Height = Rows.Sum(row => row.Height) + Spacing;
        }

        internal IReadOnlyList<TableRowLayout> Rows { get; }
        internal IElement? Element => Rows[0].GroupElement;
        internal HtmlRenderBoxStyle? Style => Rows[0].GroupStyle;
        internal bool IsBody => !Rows[0].IsHeader && !Rows[0].IsFooter;
        internal double Spacing { get; }
        internal double Height { get; set; }
        internal double? AuthoredHeight => Style is { TablePercentageHeight.Length: 0 } ? Style.ExplicitHeight : null;
    }

    private static bool HasAuthoredRowGroupHeight(TableFormattingRow row) =>
        row.GroupStyle is { ExplicitHeight: not null } or { TablePercentageHeight.Length: > 0 };

    /// <summary>Gives rows the height that their groups and the table ask for beyond the content.</summary>
    private void ApplyTableHeights(IReadOnlyList<TableRowLayout> rows, HtmlRenderBoxStyle style, double spacing) {
        bool definite = style.ExplicitHeight.HasValue || style.MinHeight.HasValue;
        if (rows.Count == 0 || !definite && !rows.Any(row => row.GroupStyle?.ExplicitHeight != null)) return;
        var sections = new List<TableRowSection>();
        for (int start = 0, end; start < rows.Count; start = end) {
            end = start + 1;
            while (end < rows.Count && ReferenceEquals(rows[end].GroupElement, rows[start].GroupElement)) end++;
            var section = new TableRowSection(rows, start, end, spacing);
            section.Height = Math.Max(section.Height, section.AuthoredHeight ?? 0D);
            sections.Add(section);
        }
        if (definite) {
            double target = ResolveTableMinimumHeight(style) - style.VerticalInsets - spacing * (sections.Count + 1);
            var heights = new TableTrackHeights(sections.Select(section => section.Height).ToArray(), target);
            for (int index = 0; index < sections.Count; index++) {
                TableRowSection section = sections[index];
                if (section.Style != null) RequestTablePercentageHeight(heights, index, section.Element!, section.Style, target);
                if (section.AuthoredHeight.HasValue) heights.Constrain(index);
            }
            // Headers and footers keep their height when the table has a body.
            if (sections.Any(section => section.IsBody)) {
                for (int index = 0; index < sections.Count; index++) if (!sections[index].IsBody) heights.KeepFromGrowing(index);
            }
            // Extra height goes to automatic groups, then to those with a length, and to percentages last.
            heights.Resolve(percentagesShareWithLengths: false);
            for (int index = 0; index < sections.Count; index++) sections[index].Height = heights[index];
        }
        foreach (TableRowSection section in sections) ApplyTableRowGroupHeight(section);
    }

    /// <summary>Divides the height of a group among its rows. Row and cell percentages refer to the group.</summary>
    private void ApplyTableRowGroupHeight(TableRowSection section) {
        double available = section.Height - section.Spacing;
        if (available <= section.Rows.Sum(row => row.Height) + 0.0001D) return;
        var heights = new TableTrackHeights(section.Rows.Select(row => row.Height).ToArray(), available);
        double unclaimed = section.Height;
        for (int index = 0; index < section.Rows.Count; index++) {
            TableRowLayout row = section.Rows[index];
            if (HasAuthoredRowHeight(row)) heights.Constrain(index);
            double requested = RequestTablePercentageHeight(heights, index, row.Element, row.Style, section.Height, unclaimed);
            foreach (TableCellLayout cell in row.Cells) {
                // The percentage of a spanning cell belongs to no single row, and browsers leave it out.
                if (cell.RowSpan == 1) requested = Math.Max(requested,
                    RequestTablePercentageHeight(heights, index, cell.Element, cell.Style, section.Height, unclaimed));
            }
            unclaimed = Math.Max(0D, unclaimed - requested);
        }
        heights.Resolve(percentagesShareWithLengths: true);
        for (int index = 0; index < section.Rows.Count; index++) section.Rows[index].Height = heights[index];
    }

    private static bool HasAuthoredRowHeight(TableRowLayout row) => row.Style.ExplicitHeight.HasValue
        || row.Cells.Any(cell => cell.RowSpan == 1 && cell.Style.ExplicitHeight.HasValue);

    /// <summary>Asks for a percentage of the reference, up to what earlier percentages left, and returns the share.</summary>
    private double RequestTablePercentageHeight(TableTrackHeights heights, int index, IElement element, HtmlRenderBoxStyle style,
        double reference, double limit = double.PositiveInfinity) {
        if (style.TablePercentageHeight.Length == 0) return 0D;
        double? height = _styleResolver.ResolveTablePercentageHeight(style, reference);
        if (!height.HasValue) {
            ReportTablePercentageHeightFallback(element, style, "unresolved percentage height calculation");
            return 0D;
        }
        double requested = Math.Min(height.Value, limit);
        heights.Request(index, requested);
        return requested;
    }

    /// <summary>The heights of rows or row groups that share a height which their content does not use up.</summary>
    private sealed class TableTrackHeights {
        private enum Sizing { Automatic, Length, Percentage }

        private readonly double[] _heights;
        private readonly double[] _requested;
        private readonly Sizing[] _sizing;
        private readonly bool[] _keepsFromGrowing;
        private readonly double _target;

        internal TableTrackHeights(double[] heights, double target) {
            _heights = heights;
            _requested = (double[])heights.Clone();
            _sizing = new Sizing[heights.Length];
            _keepsFromGrowing = new bool[heights.Length];
            _target = target;
        }

        internal double this[int index] => _heights[index];

        internal void Constrain(int index) {
            if (_sizing[index] == Sizing.Automatic) _sizing[index] = Sizing.Length;
        }

        internal void Request(int index, double height) {
            _sizing[index] = Sizing.Percentage;
            _requested[index] = Math.Max(_requested[index], height);
        }

        internal void KeepFromGrowing(int index) => _keepsFromGrowing[index] = true;

        internal void Resolve(bool percentagesShareWithLengths) {
            double content = _heights.Sum();
            if (_target <= content + 0.0001D) return;
            double requested = _requested.Sum();
            if (requested > _target) {
                // Every track gets the same part of what it asks for beyond its content.
                double part = (_target - content) / (requested - content);
                for (int index = 0; index < _heights.Length; index++) _heights[index] += (_requested[index] - _heights[index]) * part;
                return;
            }
            _requested.CopyTo(_heights, 0);
            Sizing first = _sizing.Where((_, index) => !_keepsFromGrowing[index]).Min();
            Sizing last = first == Sizing.Length && percentagesShareWithLengths ? Sizing.Percentage : first;
            GrowTableTracks(_heights, _target - requested, index => !_keepsFromGrowing[index] && _sizing[index] >= first && _sizing[index] <= last);
        }
    }

    /// <summary>Adds height in proportion to the present heights, or in equal parts when the chosen tracks are all empty.</summary>
    private static void GrowTableTracks(double[] heights, double extra, Func<int, bool> takesPart) {
        double total = 0D;
        int count = 0;
        for (int index = 0; index < heights.Length; index++) {
            if (!takesPart(index)) continue;
            total += heights[index];
            count++;
        }
        for (int index = 0; index < heights.Length; index++) {
            if (takesPart(index)) heights[index] += total > 0D ? extra * heights[index] / total : extra / count;
        }
    }

    private void ReportTablePercentageHeightFallback(IElement element, HtmlRenderBoxStyle style, string reason) {
        if (!_reportedTablePercentageHeights.Add(element)) return;
        _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.TableValueUnsupported,
            "A table height used an allocation outside the qualified table-height subset.",
            OfficeDiagnosticSeverity.Warning, HtmlRenderStyleResolver.DescribeSource(element),
            "height=" + style.TablePercentageHeight + ";" + reason, OfficeConversionLossKind.Approximation);
    }
}
