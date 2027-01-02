using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    internal const int CrossTabCellPaddingTwips = 100;

    private ReportCrossTabItem ReadCrossTabItem(CrystalRecordReader records, CrystalRecordReader source) {
        var header = source.ReadRecord(CrystalCrossTabRecords.HeaderTag, Schema);
        var size = ReadObjectSize(header.ReadRecord(0x009e, Schema));
        Require(header.Remaining == 53 && header.Consume([0, 1, 0, 1, 0, 0, 0, 0, 0, 0]), "Cross-tab dimensions");
        int headingHeight = header.ReadUInt16();
        Require(header.ReadUInt16() == 0, "Cross-tab heading spacing");
        int labelWidth = header.ReadUInt16();
        Require(headingHeight > 2 * CrossTabCellPaddingTwips && labelWidth > 2 * CrossTabCellPaddingTwips,
            "Cross-tab label extent");
        int x = header.ReadUInt16();
        int y = header.ReadUInt16();
        int key = header.ReadUInt16() >> 8;
        var binding = _crossTabs.SingleOrDefault(item => item.ObjectKey == key);
        if (binding is null) throw Unsupported("The cross-tab's placed object has no compiled bindings.");
        if (!binding.Definition.IsSimpleSum) {
            Require(CrystalCrossTabRecords.MatchesGroupedHeader(header), "Grouped cross-tab print controls");
            return ReadGroupedCrossTabItem(records, binding, size, x, y, labelWidth, headingHeight);
        }
        bool annual = binding.ColumnGrouping == ReportCrossTabGrouping.CalendarYear;
        bool monthly = binding.ColumnGrouping == ReportCrossTabGrouping.CalendarMonth;
        bool calendar = annual || monthly;
        bool integerRows = _isVersionFourteen && binding.IsIntegerRowSum;
        byte[] objectFormat = monthly || integerRows ? FitToBoxObjectFormatTail : CrossTabObjectFormatTail;
        bool leadingTotals = annual || integerRows;
        byte sizing = integerRows && header.PeekByte(0) == 0 ? (byte)0 : (byte)1;
        Require(CrystalCrossTabRecords.MatchesControls(header, sizing, leadingTotals, integerRows, calendar), "Cross-tab print controls");
        Require(integerRows || binding.RowField.Type == CrystalSavedFieldType.String
            && binding.ColumnField.Type == (annual ? CrystalSavedFieldType.DateTime : monthly ? CrystalSavedFieldType.Date : CrystalSavedFieldType.String)
            && binding.ValueField.Type == (monthly ? CrystalSavedFieldType.Number : CrystalSavedFieldType.Currency), "Cross-tab print field types");
        var (left, top) = ReadObjectPosition(records);
        Require(left == Points(x) && top == Points(y), "Cross-tab origin");
        Require(ReadObjectFormat(records, out bool grows, expectedTail: objectFormat, sizingOption: sizing) == 0 && grows
            && ReadTextBorder(records) == default, "Cross-tab frame");
        ReadCrossTabGrid(records, calendar || integerRows);

        ReportCrossTabCellStyle? rowLabel = null, columnLabel = null, value = null, totalLabel = null;
        ReportRectangle rowLabelBounds = default, columnLabelBounds = default;
        string? text = null;
        int cellHeight = 0;
        var prototypes = new CrossTabPrototypes(binding.Rows.Count, binding.Columns.Count);
        var totalBounds = new List<ReportRectangle>();
        bool usesAliases = false;
        var displays = new Dictionary<(bool AllRows, bool AllColumns), ReportExpression>();
        var cellPositions = new Dictionary<(int Row, int Column), (int X, int Y, int Width)>();
        CrystalCrossTabRecords.ReadBody(records, _token, (tag, schema, record) => {
            Require(schema == Schema, "Cross-tab print record schema");
            if (prototypes.Read(tag, record, ReadString)) return;
            switch (tag) {
                case 0x00a1:
                    var (field, style, position) = ReadCrossTabField(records, record, CrystalSavedFieldType.String, objectFormat);
                    if (field == ("Row #1 Name", 4, 0)) {
                        Require(rowLabel is null, "Duplicate cross-tab row label");
                        rowLabelBounds = position;
                        rowLabel = style;
                    } else {
                        Require(columnLabel is null && field == ("Column #1 Name", 4, 1), "Cross-tab column label");
                        columnLabelBounds = position;
                        columnLabel = style;
                    }
                    break;
                case 0x00a7:
                    var (total, labelStyle, totalPosition) = ReadCrossTabTotalLabel(records, record, objectFormat);
                    Require(text is null || (text == total && labelStyle == totalLabel), "Different cross-tab total labels");
                    text = total;
                    totalLabel = labelStyle;
                    totalBounds.Add(totalPosition);
                    break;
                case 0x00d7:
                    var (columnX, rowY, width, height, row, column) = CrystalCrossTabRecords.ReadCell(record);
                    Require(width > 2 * CrossTabCellPaddingTwips && height > 2 * CrossTabCellPaddingTwips
                        && row is 0 or 1 && column is 0 or 1
                        && !cellPositions.ContainsKey((row, column)), "Cross-tab summary cell geometry");
                    cellPositions.Add((row, column), (columnX, rowY, width));
                    Require(CrystalCrossTabRecords.MatchesSummaryOptions(records.ReadRecord(0x00db, Schema), 1),
                        "Cross-tab summary cell options");
                    var (summary, number, fieldPosition) = ReadCrossTabField(records, records.ReadRecord(0x00a1, Schema),
                        binding.ValueField.Type, objectFormat, display => {
                            usesAliases |= display.RequiresGridAlias;
                            displays.Add((row == 0, column == 0), display);
                        });
                    Require(summary == ("Sum of " + binding.ValueField.Name, 2, binding.SummaryOrdinal),
                        "Cross-tab summary cell field");
                    Require(fieldPosition == CrossTabContent(columnX, rowY, width, height), "Cross-tab summary cell padding");
                    Require((value is null || (value == number && cellHeight == height))
                        && records.ReadRecord(0x00dc, Schema).Remaining == 0, "Cross-tab summary cell formatting");
                    value = number;
                    cellHeight = height;
                    break;
                case 0x00e5:
                    // The native program has already verified the bound group fields and grouping options.
                    break;
                case 0x00d8: case 0x00df: case 0x00e0: case 0x00e6: case 0x017f:
                    Require(record.Remaining == 0, "Cross-tab print boundary");
                    break;
                case 0x017e:
                    Require(record.Matches([0, 0, 0, 0]), "Additional cross-tab members");
                    break;
                default:
                    throw Unsupported($"Cross-tab print record {tag:x4} is outside the positioned layout profile.");
            }
        });
        _unassessedCrossTabOption |= prototypes.HasUnknownOption;
        prototypes.Validate(usesAliases, (rows, index) => (rows ? binding.Rows : binding.Columns)[index].Field.Name);
        if (rowLabel is null || columnLabel is null || value is null || text is null || cellPositions.Count != 4 || totalBounds.Count != 4) {
            throw Unsupported("The cross-tab is missing its authored grid styles or totals.");
        }
        Require(rowLabel == totalLabel && columnLabel == totalLabel, "Cross-tab total label appearance");
        int cellWidth = cellPositions[(1, 1)].Width;
        int totalWidth = cellPositions[(0, 0)].Width;
        ValidateCrossTabBounds(x, y, labelWidth, headingHeight, cellHeight, leadingTotals, cellPositions, size,
            rowLabelBounds, columnLabelBounds, totalBounds);
        var layout = new ReportCrossTabLayout(Points(labelWidth), Points(cellWidth), Points(headingHeight), Points(cellHeight),
            rowLabel, monthly ? columnLabel with { NumberFormat = ReportCrossTab.CalendarMonthDateFormat } : columnLabel,
            value, text, RepeatRowLabels: false, AllowHorizontalContinuation: false,
            CellPadding: Points(CrossTabCellPaddingTwips)) {
            Displays = displays.Count == 0 ? null : displays,
            RowTotalsFirst = leadingTotals,
            ColumnTotalsFirst = leadingTotals,
            RowTotalWidth = leadingTotals ? Points(totalWidth) : null
        };
        return new ReportCrossTabItem(new ReportRectangle(left, top, size.Width, size.Height),
            "Cross-tab " + key.ToString(CultureInfo.InvariantCulture),
            binding.Definition, layout);
    }

    internal static void ValidateCrossTabBounds(int x, int y, int labelWidth, int headingHeight, int cellHeight,
        bool leadingTotals, IReadOnlyDictionary<(int Row, int Column), (int X, int Y, int Width)> cellPositions,
        (double Width, double Height) size, ReportRectangle rowLabelBounds, ReportRectangle columnLabelBounds,
        IReadOnlyList<ReportRectangle> totalBounds) {
        int cellWidth = cellPositions[(1, 1)].Width;
        int totalWidth = cellPositions[(0, 0)].Width;
        int firstColumnX = x + labelWidth;
        int firstRowY = y + headingHeight;
        int detailX = firstColumnX + (leadingTotals ? totalWidth : 0);
        int totalX = firstColumnX + (leadingTotals ? 0 : cellWidth);
        int detailY = firstRowY + (leadingTotals ? cellHeight : 0);
        int totalY = firstRowY + (leadingTotals ? 0 : cellHeight);
        Require((leadingTotals || totalWidth == cellWidth) && cellPositions.All(position =>
            position.Value == (position.Key.Column == 0 ? totalX : detailX,
                position.Key.Row == 0 ? totalY : detailY, position.Key.Column == 0 ? totalWidth : cellWidth)),
            "Cross-tab summary cell placement");
        Require(rowLabelBounds == CrossTabContent(x, detailY, labelWidth, cellHeight)
            && columnLabelBounds == CrossTabContent(detailX, y, cellWidth, headingHeight)
            && size == (Points(labelWidth + cellWidth + totalWidth), Points(headingHeight + 2 * cellHeight)), "Cross-tab label and grid bounds");
        Require(new HashSet<ReportRectangle>(totalBounds).SetEquals([
            CrossTabContent(totalX, y, totalWidth, headingHeight),
            CrossTabContent(x, totalY, labelWidth, cellHeight),
            CrossTabContent(leadingTotals ? totalX : detailX, detailY, cellWidth, cellHeight) with { Width = 0 },
            CrossTabContent(detailX, leadingTotals ? totalY : detailY, cellWidth, cellHeight) with { Height = 0 }
        ]), "Cross-tab total label bounds");
    }

    // Each axis contains a total prototype followed by one entry per grouping level.
    // The end marker belongs to the opening axis, even when both sets have equal depth.
    internal sealed class CrossTabPrototypes(int rowDepth, int columnDepth) {
        private readonly List<string> _rows = [];
        private readonly List<string> _columns = [];
        private ushort _end;
        internal bool HasUnknownOption { get; private set; }
        internal bool HasNames => _rows.Count != 0 || _columns.Count != 0;

        internal bool Read(ushort tag, CrystalRecordReader wrapper, Func<CrystalRecordReader, string> readString) {
            if (tag is 0x00cf or 0x00d3) {
                Require(tag == _end && wrapper.Remaining == 0, "Cross-tab axis end");
                _end = 0;
                return true;
            }
            if (tag is not (0x00ce or 0x00d2)) return false;
            Require(_end == 0, "Overlapping cross-tab axes");
            bool row = tag == 0x00d2;
            var names = row ? _rows : _columns;
            int depth = row ? rowDepth : columnDepth;
            int role = names.Count;
            Require(role <= depth, "Duplicate cross-tab axis prototype");
            var definition = wrapper.ReadRecord(row ? (ushort)0x00cd : (ushort)0x00cc, Schema);
            var layout = definition.ReadRecord(0x00cb, Schema);
            int style = wrapper.ReadUInt16();
            HasUnknownOption |= row && style == 0;
            Require((style == 0 || row && style == 2) && wrapper.Remaining == 0 && definition.Remaining == 0
                && layout.ReadSignedInt32() == -1, "Cross-tab axis prototype framing");
            layout.Skip(16); // Cached prototype geometry. Placed objects supply the dimensions of the grid.
            // Rows usually store a style, and the innermost level a flag. The effect of leaving them out is unknown.
            int option = layout.PeekByte(2);
            HasUnknownOption |= role == depth && option == 0;
            Require(layout.Consume([0, 1, role == depth && option == 1 ? (byte)1 : (byte)0, 0, role == 0 ? (byte)0 : (byte)1, 0, 1]),
                "Cross-tab axis prototype options");
            string name = readString(layout);
            Require(layout.Remaining == 0 && (role != 0 || name.Length == 0), "Cross-tab axis prototype field");
            names.Add(name);
            _end = (ushort)(tag + 1);
            return true;
        }

        internal void Validate(bool required, Func<bool, int, string> field) {
            Require(_end == 0, "Unterminated cross-tab axis");
            if (!required && !HasNames) return;
            Require(_rows.Count == rowDepth + 1 && _columns.Count == columnDepth + 1, "Incomplete cross-tab axis prototypes");
            for (int i = 0; i < rowDepth; i++) Require(_rows[i + 1] == field(true, i), "Cross-tab row prototype field");
            for (int i = 0; i < columnDepth; i++) {
                // In the two-level calendar profile the second name distinguishes the same field's second interval.
                string expected = field(false, i) + (i == 1 ? "1" : string.Empty);
                Require(_columns[i + 1] == expected, "Cross-tab column prototype field");
            }
        }
    }

    private static readonly byte[] CrossTabObjectFormatTail =
        [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0];

    internal static ReportRectangle CrossTabContent(int x, int y, int width, int height) =>
        new(Points(x + CrossTabCellPaddingTwips), Points(y + CrossTabCellPaddingTwips),
            Points(width - 2 * CrossTabCellPaddingTwips), Points(height - 2 * CrossTabCellPaddingTwips));

    private void ReadCrossTabGrid(CrystalRecordReader records, bool calendarColumns) {
        Require(records.ReadRecord(0x0143, Schema).Matches([0, 20]), "Cross-tab grid count");
        for (int i = 0; i < 20; i++) {
            Require(CrystalCrossTabRecords.MatchesLine(records.ReadRecord(0x0145, Schema), i, calendarColumns),
                "Cross-tab grid line style");
        }
        Require(records.ReadRecord(0x0144, Schema).Remaining == 0, "Cross-tab grid boundary");
    }

    private ((string Name, int Pool, int Index) Field, ReportCrossTabCellStyle Style, ReportRectangle TextBounds) ReadCrossTabField(
        CrystalRecordReader records, CrystalRecordReader wrapper, CrystalSavedFieldType type, byte[]? objectFormat = null,
        Action<CrystalDeclarativeFormula>? setDisplay = null) {
        var field = wrapper.ReadRecord(0x009f, Schema);
        var (width, height) = ReadObjectSize(field.ReadRecord(0x009e, Schema));
        bool matches = field.TryReadFieldObjectReference(_limits.MaxTextCharacters,
            ref _remainingCharacters, out var reference, out int highlights);
        Require(matches && wrapper.Remaining == 0 && highlights == 0 && field.Remaining == 0, "Cross-tab cell references");
        var (left, top) = ReadObjectPosition(records);
        var alignment = ReadObjectFormat(records, out bool grows, out var properties, supportsVisibility: false,
            expectedTail: objectFormat ?? CrossTabObjectFormatTail, supportsDisplayString: setDisplay is not null);
        if (properties.DisplayString is { } display) {
            if (setDisplay is null || !display.GridDisplay || display.Formula is null || type != CrystalSavedFieldType.Number)
                throw Unsupported("Cross-tab display string binding");
            setDisplay(display.Formula);
        }
        Require(!grows && alignment == 0 && ReadTextBorder(records) == default, "Cross-tab cell frame");
        var font = ReadFont(records);
        Require(!font.Underline, "Cross-tab cell underlining");
        var format = ReadFieldFormats(records, type, null);
        Require(!format.RequiresNonNegativeInteger && !format.SuppressZero && records.ReadRecord(0x00a2, Schema).Remaining == 0,
            "Cross-tab cell boundary or numeric formatting");
        return (reference, new ReportCrossTabCellStyle(font.Size, type == CrystalSavedFieldType.String
            ? ReportTextAlignment.Left : ReportTextAlignment.Right, font.Bold,
            new ReportTextAppearance(font.Italic, font.Color, null, Frame: true, Shadow: false) {
                FontFamily = font.Name, HairlineFrame = true
            }, format.Pattern) {
                NumberCulture = format.Culture
            },
            new ReportRectangle(left, top, width, height));
    }

    private (string Text, ReportCrossTabCellStyle Style, ReportRectangle TextBounds) ReadCrossTabTotalLabel(
        CrystalRecordReader records, CrystalRecordReader wrapper, byte[]? objectFormat = null) {
        var label = wrapper.ReadRecord(0x00a5, Schema);
        var (width, height) = ReadObjectSize(label.ReadRecord(0x009e, Schema));
        Require(wrapper.Remaining == 0 && label.Matches([0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0]),
            "Cross-tab total label options");
        var (left, top) = ReadObjectPosition(records);
        Require(ReadObjectFormat(records, out bool grows, expectedTail: objectFormat ?? CrossTabObjectFormatTail) == 0 && !grows
            && ReadTextBorder(records) == default, "Cross-tab total label frame");
        var paragraph = records.ReadRecord(0x00c0, Schema);
        Require(paragraph.ReadInt32() == 0 && paragraph.ReadInt32() == 0 && paragraph.ReadInt32() == 0
            && paragraph.ReadNarrow() == 1 && paragraph.ReadUInt16() == 0 && paragraph.ReadUInt16() == 1
            && paragraph.ReadNarrow() == 0 && paragraph.ReadInt32() == 65536 && paragraph.Matches([0]),
            "Cross-tab total label paragraph");
        var literal = ReadLiteralRun(records, out var font);
        Require(!font.Underline && records.ReadRecord(0x00c1, Schema).Remaining == 0
            && records.ReadRecord(0x00a8, Schema).Remaining == 0, "Cross-tab total label boundary");
        var style = new ReportCrossTabCellStyle(font.Size, ReportTextAlignment.Left, font.Bold,
            new ReportTextAppearance(font.Italic, font.Color, null, Frame: true, Shadow: false) {
                FontFamily = font.Name, HairlineFrame = true
            });
        return (literal.Source, style, new ReportRectangle(left, top, width, height));
    }

    private bool HasCalendarMatrix => _crossTabs.Count == 1
        && _crossTabs[0].ColumnGrouping == ReportCrossTabGrouping.CalendarYear;

    private ReportDocument MakeCrossTabLayout(double width, double height, int[] margins, double rightMarginOverlap,
        bool letterPageRectangleSetup, IReadOnlyList<OfficeDiagnostic> presentation) {
        var headers = Bands(0x008d);
        bool annual = HasCalendarMatrix;
        var pageHeaders = Bands(0x0091);
        bool groupedBlank = annual && !_crossTabs[0].Definition.IsSimpleSum
            && pageHeaders.Count == 1 && IsFixedEmptyBand(pageHeaders[0]);
        bool integerRows = _isVersionFourteen && _crossTabs.Count == 1 && _crossTabs[0].IsIntegerRowSum;
        bool monthly = _crossTabs.Count == 1 && _crossTabs[0].ColumnGrouping == ReportCrossTabGrouping.CalendarMonth;
        Require(_crossTabs.Count == 1 && headers.Count == 1 && headers[0].Items.Count is 1 or 2
            && !headers[0].SuppressesIfBlank && !headers[0].HasSectionSuppression && !_hasGroupBands
            && (monthly || integerRows || groupedBlank ? Bands(0x0095).All(IsPlainEmptyBand) : annual ? Bands(0x0095).All(IsFixedEmptyBand) : Bands(0x0095).Count == 0)
            && !_requiresPageHeaderRecord && !_requiresPageFooterRecord && !_requiresReportFooterRecord
            && _spanningBoxes.Count == 0 && _pageVerticalLines.Count == 0, "Cross-tab report sections");
        var items = headers[0].Items;
        var matrix = items.OfType<ReportCrossTabItem>().SingleOrDefault();
        if (matrix is null) {
            throw Unsupported("The authored cross-tab was not placed in the printable report header.");
        }
        if (items.Count == 2 && !monthly) {
            var chart = items.OfType<ReportCrossTabChartItem>().SingleOrDefault();
            Require(chart is not null && chart.CrossTab == matrix.Definition
                && chart.Rectangle.Top + chart.Rectangle.Height <= matrix.Rectangle.Top + .001, "Cross-tab companion chart placement");
        }
        Require(headers[0].Background is null && headers[0].BackgroundRgb is null, "Cross-tab section background");
        double bodyHeight = headers[0].Rectangle.Height;
        double matrixBottom = matrix.Rectangle.Top + matrix.Rectangle.Height;
        Require(matrixBottom <= bodyHeight + 0.001, "Cross-tab report header height");
        var reportFooters = Bands(0x008f);
        IReadOnlyList<ReportItem> firstPageHeader = [];
        OfficeDiagnostic? paginationDiagnostic = null;
        if (integerRows || groupedBlank) {
            var details = Bands(0x0095);
            Require(!letterPageRectangleSetup && items.Count == 1 && IsPlainBand(headers[0])
                && pageHeaders.Count == 1 && IsFixedEmptyBand(pageHeaders[0])
                && reportFooters.Count == 1 && IsFixedEmptyBand(reportFooters[0])
                && Bands(0x0093).Count == 1 && IsFixedEmptyBand(Bands(0x0093)[0])
                && details.Count == 1 && details[0].Rectangle.Height > 0, "Blank sections around the cross-tab");
            (items, bodyHeight) = PlaceHeaderMatrix(matrix, bodyHeight, pageHeaders,
                details[0].Rectangle.Height, reportFooters[0].Rectangle.Height);
        } else if (monthly) {
            Require(!letterPageRectangleSetup && IsPlainBand(headers[0]) && pageHeaders.All(IsFixedEmptyBand)
                && reportFooters.All(IsFixedEmptyBand), "Monthly cross-tab page furniture");
            if (items.Count == 2) {
                var title = items.OfType<ReportTextItem>().SingleOrDefault();
                Require(title is { Grows: false, UsesPageScope: false, HasTextConditions: false, Runs.Count: 1 }
                    && title.Runs[0].Definition is ReportExpressionDefinition.Literal
                    && title.Rectangle.Top >= 0 && title.Rectangle.Top + title.Rectangle.Height <= matrix.Rectangle.Top + .001,
                    "Monthly cross-tab title placement");
                firstPageHeader = [new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, matrix.Rectangle.Top), [title!])];
            }
            double leadingHeight = firstPageHeader.Count == 0 ? 0 : matrix.Rectangle.Top;
            var details = Bands(0x0095);
            bool retainSpace = details.Count == 1 && details[0].Rectangle.Height > 0
                && pageHeaders.Count == 1 && reportFooters.Count == 1
                && Bands(0x0093).Count == 1 && IsFixedEmptyBand(Bands(0x0093)[0]);
            (items, bodyHeight) = PlaceHeaderMatrix(matrix, bodyHeight, pageHeaders,
                retainSpace ? details[0].Rectangle.Height : 0, retainSpace ? reportFooters[0].Rectangle.Height : 0, leadingHeight);
            if (!retainSpace) {
                paginationDiagnostic = new OfficeDiagnostic("CRYSTAL_CROSS_TAB_PAGINATION_APPROXIMATION", OfficeDiagnosticSeverity.Warning,
                    "The shared paginator places fixed blank page-header space after the monthly matrix and omits blank detail and report footer spacing.",
                    "Crystal cross-tab", lossKind: OfficeConversionLossKind.Approximation);
            }
        } else if (letterPageRectangleSetup || annual) {
            Require(items.Count == (annual ? 1 : 2) && pageHeaders.Count == 1 && reportFooters.Count == 1
                && IsFixedPlainBand(pageHeaders[0]) && IsFixedEmptyBand(reportFooters[0]) && IsPrintDateHeader(pageHeaders[0]),
                "Cross-tab page furniture");
            var following = new ReportCrossTabPageHeader(pageHeaders, Math.Max(0, bodyHeight - matrixBottom));
            var continued = new ReportCrossTabItem(matrix.Rectangle, matrix.Name, matrix.Definition,
                matrix.Layout with { AllowHorizontalContinuation = true }, following);
            items = items.Select(item => ReferenceEquals(item, matrix) ? continued : item).ToArray();
            bodyHeight = matrixBottom;
            paginationDiagnostic = new OfficeDiagnostic("CRYSTAL_CROSS_TAB_PAGINATION_APPROXIMATION",
                OfficeDiagnosticSeverity.Warning,
                matrix.Layout.Hierarchy is not null
                    ? "The grouped matrix uses the shared paginator. Headings are repeated within sliced spans, the print date follows the primary grid, " +
                      "and blank detail and report footer spacing are omitted."
                    : annual
                    ? "The annual matrix uses the shared paginator for intact columns, continuation and page furniture. " +
                      "The print date follows the primary grid, and blank detail and report footer spacing are omitted."
                    : "The Letter preview keeps each cross-tab column intact, places the print date after the primary grid, " +
                      "uses the shared paginator for continuation page labels and furniture, and omits the blank report footer's height.",
                "Crystal cross-tab", lossKind: OfficeConversionLossKind.Approximation);
        } else {
            Require(pageHeaders.Count == 0 && reportFooters.Count == 0, "Cross-tab report sections");
        }
        var pageBands = new ReportPageBands(firstPageHeader, [], Bands(0x0093), _requiresPageScope, _requiresPrintDate, _footerRequiresPageCount);
        var section = new ReportSection(width, height, Points(margins[0]), Points(margins[2]), Points(margins[1]),
            Points(margins[3]), bodyHeight, items, pageBands, UseStandardFontMetrics: true) {
            RightMarginOverlap = rightMarginOverlap,
            PresentationDiagnostics = presentation,
            PaginationDiagnostic = paginationDiagnostic
        };
        return new ReportDocument(ReportDocument.CrystalPositionedProfile, [_dataset], [section],
            CultureInfo.GetCultureInfo("en-US"), parameters: _parameters) {
            PageFontDiagnostic = DescribePageFontSubstitution()
        };

        static bool IsPlainBand(ReportPositionedBandItem band) => !band.HasSectionSuppression && !band.SuppressesIfBlank
            && band.Background is null && band.BackgroundRgb is null && !band.UnderlaysFollowing
            && band.PageBreakBefore == ReportPageBreak.None && !band.RestartPageNumberAfter && !band.PrintAtPageBottom;

        static bool IsPlainEmptyBand(ReportPositionedBandItem band) => band.Items.Count == 0 && IsPlainBand(band);

        static bool IsFixedPlainBand(ReportPositionedBandItem band) => band.CanReserveHeight && IsPlainBand(band);

        static bool IsFixedEmptyBand(ReportPositionedBandItem band) => band.Items.Count == 0 && IsFixedPlainBand(band);

        static bool IsPrintDateHeader(ReportPositionedBandItem band) => band.Items.Count == 1
            && band.Items[0] is ReportTextItem { UsesPageScope: false, Runs.Count: 1 } text
            && text.Runs[0].Definition is ReportExpressionDefinition.PrintDate;
    }

    internal static (IReadOnlyList<ReportItem> Items, double Height) PlaceHeaderMatrix(ReportCrossTabItem matrix,
        double headerHeight, IReadOnlyList<ReportItem> pageHeaders, double detailHeight, double footerHeight, double leadingHeight = 0) {
        // The growing grid owns the gap to the page header and one sequence of blank
        // details after the final row, regardless of how many horizontal pages it spans.
        double bottom = matrix.Rectangle.Top + matrix.Rectangle.Height;
        var following = new ReportCrossTabPageHeader(pageHeaders, Math.Max(0, headerHeight - bottom)) {
            TrailingSpace = detailHeight > 0 ? new ReportCrossTabBlankBands(detailHeight, footerHeight) : null
        };
        var grid = new ReportCrossTabItem(matrix.Rectangle with { Top = matrix.Rectangle.Top - leadingHeight },
            matrix.Name, matrix.Definition, matrix.Layout with { AllowHorizontalContinuation = true }, following);
        return ([grid], bottom - leadingHeight);
    }
}
