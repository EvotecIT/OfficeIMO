using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>What a line of a pivot table shows.</summary>
    internal enum ExcelPivotLineKind { Data, Group, Subtotal, GrandTotal }

    /// <summary>
    /// The parts of a pivot table that its style tells apart: the rows above and the columns before the first value, and the
    /// lines below the header with the level of the last label of each. A compact table has all row labels in one column,
    /// indented by their level.
    /// </summary>
    internal sealed record ExcelPivotTableParts(int HeaderRows, int LabelColumns, IReadOnlyList<(ExcelPivotLineKind Kind, int Level)> Lines,
        int RowFields, bool Compact, bool ShowsButtons, bool RowHeaders, bool ColumnHeaders, bool RowStripes, bool ColumnStripes) {
        private const int Main = OfficeXmlNamespaces.SpreadsheetML;

        internal static ExcelPivotTableParts Read(OfficeXmlNode definition) {
            OfficeXmlNode location = definition.Child(Main, "location");
            OfficeXmlNode style = definition.Child(Main, "pivotTableStyleInfo");
            List<OfficeXmlNode> fields = definition.Child(Main, "pivotFields").Children(Main, "pivotField").ToList();
            int[] rowFields = definition.Child(Main, "rowFields").Children(Main, "field").ToList().Select(field => field.Int32Attribute("x") ?? -1).ToArray();
            bool compact = rowFields.Length > 0;
            // The form of the last field changes nothing, unless it is the only one.
            for (int index = 0; index < Math.Max(1, rowFields.Length - 1) && compact; index++) {
                OfficeXmlNode field = rowFields[index] >= 0 && rowFields[index] < fields.Count ? fields[rowFields[index]] : default;
                compact = field.IsNone || field.BooleanAttribute("compact") != false && field.BooleanAttribute("outline") != false;
            }
            var lines = new List<(ExcelPivotLineKind Kind, int Level)>();
            foreach (OfficeXmlNode item in definition.Child(Main, "rowItems").Children(Main, "i")) {
                int level = (int)(item.UInt32Attribute("r") ?? 0U) + Math.Max(1, item.Children(Main, "x").Count) - 1;
                string? type = item.Attribute("t");
                lines.Add((type == "grand" ? ExcelPivotLineKind.GrandTotal
                    : type is not (null or "data" or "blank") ? ExcelPivotLineKind.Subtotal
                    : level < rowFields.Length - 1 ? ExcelPivotLineKind.Group : ExcelPivotLineKind.Data, level));
            }
            return new ExcelPivotTableParts((int)(location.UInt32Attribute("firstDataRow") ?? 1U), (int)(location.UInt32Attribute("firstDataCol") ?? 1U),
                lines, rowFields.Length, compact, definition.BooleanAttribute("showDrill") != false,
                style.BooleanAttribute("showRowHeaders") != false, style.BooleanAttribute("showColHeaders") != false,
                style.BooleanAttribute("showRowStripes") == true, style.BooleanAttribute("showColStripes") == true);
        }
    }

    /// <summary>
    /// The look a built-in pivot style gives a pivot table. Each family of seven styles shares one design, drawn in the text
    /// color of the theme for the first style and in one of its six accents for the others.
    /// </summary>
    internal sealed class ExcelPivotStyleLook {
        private const double Thin = 0.75D, Medium = 1.5D;

        internal string? HeaderFill, HeaderText, LabelFill, GroupFill, GroupText, SubtotalFill, BodyFill, BodyText, TotalFill, TotalText, StripeFill;
        internal bool HeaderBold, CornerBold, LabelsBold, GroupBold, TotalBold, StripesFirstRow = true, Box, BoxesEnds, ColumnsInBody;
        // BoxesEnds: only the header and the grand total have sides. ColumnsInBody: the rules between columns leave them out.
        /// <summary>Rules below items, below groups, at the top, below the header, above and below the grand total.</summary>
        internal ExcelTableEdge? Item, Group, Top, Header, AboveTotal, Bottom;
        /// <summary>Rules between value columns, after the labels, and those that stripes add.</summary>
        internal ExcelTableEdge? Column, Labels, RowStripe, ColumnStripe;

        internal static ExcelPivotStyleLook? Create(ExcelDocument document, string? name) {
            if (!TryParse(name, out string family, out int index)) return null;
            int design = (index - 1) / 7, color = (index - 1) % 7;
            string? Theme(uint theme, double tint) {
                string? argb = document.ResolveThemeColorArgb(theme, tint == 0D ? null : tint)?.Trim().TrimStart('#');
                return argb is { Length: 8 } ? argb.Substring(2) : argb;
            }
            string? Paper(double tint) => Theme(0U, tint);
            string? ink = Theme(1U, 0D), white = Paper(0D);
            // The first style of a family is drawn in shades of the background and of the text.
            string? Main(double text, double accent) => color == 0 ? Theme(1U, text) : Theme((uint)(color + 3), accent);
            string? Tint(double paper, double accent) => color == 0 ? Paper(paper) : Theme((uint)(color + 3), accent);
            static ExcelTableEdge? Edge(string? shade, double width = Thin) => shade == null ? null : new ExcelTableEdge(shade, width);

            var look = new ExcelPivotStyleLook { HeaderText = ink, GroupText = ink, BodyText = ink, TotalText = ink, HeaderBold = true, GroupBold = true, TotalBold = true };
            string? main = Main(0.5D, 0D), pale = Tint(-0.15D, 0.8D);
            switch (family) {
                case "Light" when design == 0:
                    look.Item = look.Group = Edge(pale);
                    look.Top = look.Header = look.Bottom = Edge(main);
                    look.AboveTotal = Edge(main);
                    look.StripeFill = Paper(-0.15D);
                    break;
                case "Light" when design == 1:
                    look.GroupFill = pale;
                    look.BodyText = color == 0 ? ink : Main(0D, -0.25D);
                    look.Item = look.Group = Edge(pale);
                    look.Top = look.Header = look.AboveTotal = look.Bottom = Edge(main, Medium);
                    look.Labels = Edge(main);
                    look.Box = look.BoxesEnds = true;
                    look.StripeFill = Paper(-0.15D);
                    break;
                case "Light" when design == 2:
                    look.HeaderFill = look.TotalFill = pale;
                    look.Header = look.Group = look.AboveTotal = Edge(Tint(-0.35D, 0.4D));
                    look.StripeFill = Paper(-0.15D);
                    look.ColumnStripe = Edge(Paper(-0.35D));
                    break;
                case "Light":
                    look.HeaderBold = look.LabelsBold = look.TotalBold = color == 0;
                    look.GroupBold = false;
                    if (color > 0) look.HeaderText = look.GroupText = look.BodyText = look.TotalText = Main(0D, -0.25D);
                    look.Top = look.Header = look.AboveTotal = look.Bottom = look.Column = look.Labels = Edge(main);
                    look.Box = true;
                    look.StripeFill = Paper(-0.15D);
                    break;
                case "Medium" when design == 0:
                    look.HeaderFill = Main(0.5D, -0.25D);
                    look.HeaderText = look.GroupText = white;
                    look.HeaderBold = look.GroupBold = false;
                    look.CornerBold = true;
                    look.GroupFill = Tint(-0.35D, 0.4D);
                    look.Item = look.Group = Edge(pale);
                    look.AboveTotal = Edge(look.HeaderFill, Medium);
                    break;
                case "Medium" when design == 1:
                    look.HeaderFill = main;
                    look.HeaderText = white;
                    look.GroupFill = pale;
                    look.SubtotalFill = Tint(-0.25D, 0.6D);
                    look.AboveTotal = Edge(color == 0 ? ink : Main(0D, -0.25D));
                    look.Top = look.Bottom = Edge(Main(0.5D, -0.25D), Medium);
                    look.RowStripe = look.ColumnStripe = Edge(Tint(-0.35D, 0.4D));
                    break;
                case "Medium" when design == 2:
                    look.HeaderFill = look.TotalFill = ink;
                    look.HeaderText = look.TotalText = white;
                    look.HeaderBold = look.TotalBold = false;
                    look.BodyFill = look.GroupFill = Tint(-0.05D, 0.8D);
                    look.Column = look.Labels = Edge(Tint(-0.15D, 0.6D));
                    look.ColumnsInBody = true;
                    break;
                case "Medium":
                    look.BodyFill = look.GroupFill = look.HeaderFill = look.TotalFill = pale;
                    look.LabelFill = Tint(-0.25D, 0.6D);
                    look.HeaderText = look.BodyText = look.TotalText = Main(0.5D, -0.25D);
                    look.LabelsBold = true;
                    look.Header = look.Column = look.Labels = Edge(white);
                    break;
                case "Dark" when design == 0:
                    look.HeaderFill = look.TotalFill = Main(0.5D, -0.5D);
                    look.HeaderText = look.TotalText = white;
                    look.GroupFill = pale;
                    look.BodyFill = Tint(-0.25D, 0.6D);
                    look.Item = Edge(pale);
                    look.Group = Edge(Tint(-0.35D, 0.4D));
                    look.StripeFill = Tint(-0.35D, 0.4D);
                    look.StripesFirstRow = false;
                    look.ColumnStripe = Edge(pale);
                    break;
                case "Dark" when design == 1:
                    look.HeaderFill = look.TotalFill = Theme(1U, 0.25D);
                    look.HeaderText = look.TotalText = white;
                    look.GroupFill = Tint(-0.25D, 0.6D);
                    look.BodyFill = pale;
                    look.Top = look.Bottom = Edge(Theme(1U, 0.5D), Medium);
                    look.Box = true;
                    break;
                case "Dark" when design == 2:
                    look.HeaderFill = look.TotalFill = ink;
                    look.HeaderText = look.TotalText = look.GroupText = white;
                    look.GroupFill = Main(0.5D, -0.25D);
                    look.BodyFill = Tint(-0.45D, 0D);
                    look.BodyText = pale;
                    look.Group = Edge(color == 0 ? Paper(-0.35D) : "000000");
                    look.AboveTotal = look.Labels = color == 0 ? null : Edge("000000");
                    break;
                default:
                    look.LabelFill = look.HeaderFill = Main(0.5D, -0.25D);
                    look.HeaderText = look.BodyText = pale;
                    look.HeaderBold = false;
                    look.CornerBold = true;
                    look.GroupText = look.TotalText = white;
                    look.BodyFill = look.GroupFill = look.TotalFill = Tint(-0.5D, 0D);
                    look.Header = look.Group = look.AboveTotal = look.Bottom = Edge("000000");
                    look.Column = look.Labels = Edge(white);
                    break;
            }
            return look;
        }

        private static bool TryParse(string? name, out string family, out int index) {
            const string prefix = "PivotStyle";
            family = string.Empty;
            index = 0;
            if (name == null || !name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) return false;
            string rest = name.Substring(prefix.Length);
            foreach (string candidate in new[] { "Light", "Medium", "Dark" }) {
                if (!rest.StartsWith(candidate, StringComparison.OrdinalIgnoreCase)) continue;
                family = candidate;
                return int.TryParse(rest.Substring(candidate.Length), System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture, out index) && index is >= 1 and <= 28;
            }
            return false;
        }
    }

    /// <summary>One pivot table on a sheet with the look of its style.</summary>
    internal sealed class ExcelPivotTableVisual {
        // Excel moves labels right of the button that folds their group, and indents each level below it. Both are screen points.
        private const double ButtonPoints = 9D, LevelPoints = 11.63D;
        private readonly int _firstRow, _firstColumn, _lastRow, _lastColumn;
        private readonly ExcelPivotTableParts _parts;
        private readonly ExcelPivotStyleLook? _look;

        internal ExcelPivotTableVisual(int firstRow, int firstColumn, int lastRow, int lastColumn, ExcelPivotTableParts parts, ExcelPivotStyleLook? look) {
            _firstRow = firstRow; _firstColumn = firstColumn; _lastRow = lastRow; _lastColumn = lastColumn;
            _parts = parts;
            _look = look;
        }

        internal ExcelTableCellVisual Resolve(int row, int column) {
            int line = row - _firstRow - _parts.HeaderRows, valueColumn = column - _firstColumn - _parts.LabelColumns;
            bool header = line < 0, label = valueColumn < 0;
            (ExcelPivotLineKind kind, int level) = !header && line < _parts.Lines.Count ? _parts.Lines[line] : (ExcelPivotLineKind.Data, 0);
            bool named = !header && kind is ExcelPivotLineKind.Data or ExcelPivotLineKind.Group;
            double indent = header || !named || !label || column != _firstColumn || _parts.RowFields <= 1 ? 0D
                : (_parts.ShowsButtons ? ButtonPoints : 0D) + (_parts.Compact ? level * LevelPoints : 0D);
            if (_look == null) return new ExcelTableCellVisual(null, null, false, null, false, false, false, false) { LabelIndent = indent };

            ExcelPivotStyleLook look = _look;
            bool total = kind == ExcelPivotLineKind.GrandTotal && !header;
            bool anyGroup = !header && (kind == ExcelPivotLineKind.Group || kind == ExcelPivotLineKind.Subtotal);
            bool group = anyGroup && level == 0, innerGroup = anyGroup && level > 0;
            // In the tabular form the first column names the group next to its items.
            bool groupLabel = !header && !total && !group && label && !_parts.Compact && _parts.RowFields > 1 && column == _firstColumn;
            string? fill, text;
            bool bold;
            if (header) {
                bool styled = _parts.ColumnHeaders;
                fill = styled ? look.HeaderFill : look.BodyFill;
                text = styled ? look.HeaderText : look.BodyText;
                bold = styled && (look.HeaderBold || look.CornerBold && row == _firstRow && column == _firstColumn);
            } else if (total) {
                (fill, text, bold) = (look.TotalFill, look.TotalText, look.TotalBold);
            } else if ((group || groupLabel) && _parts.RowHeaders) {
                fill = kind == ExcelPivotLineKind.Subtotal ? look.SubtotalFill ?? look.GroupFill : look.GroupFill;
                (text, bold) = (look.GroupText, look.GroupBold);
            } else {
                (fill, text) = (look.BodyFill, look.BodyText);
                bold = innerGroup && look.GroupBold && _parts.RowHeaders;
            }
            if (label && look.LabelFill != null && _parts.RowHeaders) fill = look.LabelFill;
            if (label && look.LabelsBold && _parts.RowHeaders && !header && !total) bold = true;
            if (!header && !total) {
                bool striped = _parts.RowStripes && line % 2 == (look.StripesFirstRow ? 0 : 1) || _parts.ColumnStripes && valueColumn >= 0 && valueColumn % 2 == 0;
                if (striped && look.StripeFill != null && (fill == null || fill == look.BodyFill)) fill = look.StripeFill;
            }

            bool lastHeader = row == _firstRow + _parts.HeaderRows - 1, last = row == _lastRow;
            bool beforeTotal = !header && line + 1 < _parts.Lines.Count && _parts.Lines[line + 1].Kind == ExcelPivotLineKind.GrandTotal;
            ExcelTableEdge? bottom = last ? look.Bottom : lastHeader ? look.Header : header ? look.Box || look.HeaderFill != null ? null : look.Item
                : beforeTotal ? look.AboveTotal : _parts.RowStripes && look.RowStripe != null ? look.RowStripe : group ? look.Group : look.Item;
            bool sides = look.Box && (!look.BoxesEnds || header || total);
            ExcelTableEdge? right = look.ColumnsInBody && (header || total) ? null : column == _lastColumn ? sides ? look.Top : _parts.ColumnStripes && !header && !total ? look.ColumnStripe : null
                : label ? valueColumn == -1 ? look.Labels ?? (_parts.ColumnStripes && !header && !total ? look.ColumnStripe : null) : null
                : look.Column ?? (_parts.ColumnStripes && !header && !total ? look.ColumnStripe : null);
            return new ExcelTableCellVisual(fill, text, bold, null, false, false, false, false) {
                LabelIndent = indent,
                TopEdge = row == _firstRow ? look.Top : null,
                LeftEdge = column == _firstColumn && sides ? look.Top : null,
                RightEdge = right,
                BottomEdge = bottom
            };
        }
    }
}
