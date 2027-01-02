using System.Data;
using System.Xml.Linq;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void CrystalPageNumberVisibilityCollapsesTheFirstHeaderAndKeepsSelectedRows() {
        var limits = new LegacyImportLimits();
        var (layout, fields, compiled) = ReadPageNumberVisibility("pagenumber=1\r\n", limits, attributes: 5);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        for (short i = 1; i <= 7; i++) rows.Rows.Add(i, $"Row {i}");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);

        var output = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelData).Prepare(options).Run();

        Assert.Collection(output.Pages,
            page => Assert.Equal(new[] { ("Row 1", 10d), ("Row 2", 35d), ("Row 3", 60d) }, Text(page)),
            page => Assert.Equal(new[] { ("Continued", 10d), ("Row 4", 30d), ("Row 5", 55d) }, Text(page)),
            page => Assert.Equal(new[] { ("Continued", 10d), ("Row 6", 30d), ("Row 7", 55d) }, Text(page)));
        Assert.Equal(Enumerable.Range(1, 7).Select(value => (short)value), output.EvaluatedRecords["Records"].Table.Rows
            .Cast<DataRow>().Select(row => Assert.IsType<short>(row["Items.Code"])));
        Assert.Empty(Assert.Single(output.FlowSections).Header.Items);
        var reading = definition.Compile(ReportOutputs.HtmlResponsive).Prepare(options).Run();
        Assert.Empty(Assert.Single(reading.FlowSections).Header.Items);

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_PAGE_SECTION_HEIGHT"
            && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        rdl.Position = 0;
        var xml = XDocument.Load(rdl);
        var ns = xml.Root!.Name.Namespace;
        var header = Assert.Single(xml.Descendants(ns + "PageHeader"));
        Assert.Contains("Globals!PageNumber", Assert.Single(header.Descendants(ns + "Hidden")).Value);
        Assert.Equal("Continued", Assert.Single(header.Descendants(ns + "Value")).Value);
        Assert.Empty(Assert.Single(xml.Descendants(ns + "Body")).Descendants(ns + "Hidden"));

        static IEnumerable<(string Text, double Top)> Text(ReportPage page) => page.Items.OfType<PlacedReportText>()
            .Select(item => (item.Value, item.Rectangle.Top));
    }

    [Fact]
    public void CrystalPageNumberVisibilityLetsATallDetailFitOnTheNextPage() {
        var limits = new LegacyImportLimits();
        var (layout, fields, compiled) = ReadPageNumberVisibility("PageNumber = 2", limits, attributes: 5, pageHeight: 1900,
            detailHeight: 1300);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add((short)8, "Tall detail");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);

        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();

        Assert.Collection(output.Pages,
            page => Assert.Equal("Continued", Assert.Single(page.Items.OfType<PlacedReportText>()).Value),
            page => {
                var placed = Assert.Single(page.Items.OfType<PlacedReportText>());
                Assert.Equal("Tall detail", placed.Value);
                Assert.Equal(10, placed.Rectangle.Top);
            });
    }

    [Fact]
    public void CrystalPageNumberVisibilityWithoutItsPageAttributeKeepsTheDataDefinition() {
        var limits = new LegacyImportLimits();
        var (layout, fields, compiled) = ReadPageNumberVisibility("PageNumber = 1", limits, attributes: 1);

        Assert.Equal(typeof(short), compiled.Dataset.FieldTypes!["Items.Code"]);
        var failure = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Section_Visibility", failure.Message);
    }

    private static (byte[] Layout, IReadOnlyList<CrystalDatabaseField> Fields, CrystalCompiledDefinition Definition) ReadPageNumberVisibility(
        string predicate, LegacyImportLimits limits, int attributes, int pageHeight = 2100, int detailHeight = 500) {
        byte[] formulas = [
            .. Calculated("Continued", "'Continued'", CrystalSavedFieldType.String, false, false, [], textBytes: 20),
            .. PrintCondition("Section_Visibility", 22, predicate, [Reference("Page Number", 3, 17)], attributes)
        ];
        byte[] layout = RecordScopedPageLayout(headerName: "@Continued", headerIndex: 7, includeReportFooter: false,
            pageHeight: pageHeight, detailHeight: detailHeight);
        byte[] source = [.. DeclarativeDefinition(extraFormulas: formulas), .. layout];
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        return (layout, fields, CrystalReportProgram.Read(source, fields, 16, limits, default));
    }

    [Fact]
    public void CrystalHeaderVisibilityUsesEachPagesFirstRecordAndReservesOnlyVisibleHeight() {
        byte[] formulas = [
            .. Calculated("Opening", "{Items.Open}", CrystalSavedFieldType.Number, false, true, [Reference("Items.Open", 0, 2)]),
            .. PrintCondition("Section_Visibility", 22, "{@Opening} = 0", [Reference("@Opening", 1, 7)], 1),
            .. Calculated("Page", "ToText(PageNumber,'#') + '/' + ToText(TotalPageCount,'#')", CrystalSavedFieldType.String,
                true, true, [Reference("Page Number", 3, 17), Reference("Total Page Count", 3, 15)], printPhase: true),
            .. Calculated("Last label", "{Items.Label}", CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)])
        ];
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Yes\"",
            dependency: Reference("Items.Filter", 0, 3), flags: flags);
        byte[] layout = RecordScopedPageLayout();
        byte[] source = [.. DeclarativeDefinition(extraFormulas: formulas, recordSelection: selection,
            extraFields: [.. Field("Open", CrystalSavedFieldType.Number), .. Field("Filter", CrystalSavedFieldType.String)]), .. layout];
        var limits = new LegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(0, "excluded", 100d, "No");
        rows.Rows.Add(1, "A1", 0d, "Yes");
        rows.Rows.Add(2, "A2", 100d, "Yes");
        rows.Rows.Add(3, "A3", 0d, "Yes");
        rows.Rows.Add(4, "B1", 100d, "Yes");
        rows.Rows.Add(5, "B2", 0d, "Yes");
        rows.Rows.Add(6, "C1", 0d, "Yes");
        rows.Rows.Add(7, "C2", 100d, "Yes");
        rows.Rows.Add(8, "C3", 100d, "Yes");
        var options = new ReportData();
        options.Tables["Records"] = rows;
        options.Parameters.Set("LanguageCode", 11d);

        var combined = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive).Prepare(options).Run();
        Assert.Collection(combined.Pages,
            first => Check(first, ["A1", "A2", "A3"], [10, 35, 60]),
            second => Check(second, ["2/4", "B1", "B2"], [10, 30, 55]),
            third => Check(third, ["C1", "C2", "C3"], [10, 35, 60]),
            last => Check(last, ["4/4", "C3"], [10, 30]));
        var flowOnly = definition.Compile(ReportOutputs.HtmlResponsive).Prepare(options).Run();
        foreach (var report in new[] { combined, flowOnly }) {
            var flow = Assert.Single(report.FlowSections);
            Assert.Empty(flow.Header.Items);
            Assert.Equal("C3", Assert.IsType<PlacedReportText>(Assert.Single(flow.Body.Last().Items)).Value);
        }

        using var filtered = rows.Clone();
        filtered.ImportRow(rows.Rows[0]);
        options.Tables["Records"] = filtered;
        var empty = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive).Prepare(options).Run();
        Assert.All(Assert.Single(empty.Pages).Items.OfType<PlacedReportText>(), item => Assert.Equal(string.Empty, item.Value));
        Assert.Empty(Assert.Single(empty.FlowSections).Header.Items);

        using var rdl = new MemoryStream();
        var failure = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report));
        Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_SECTION_VISIBILITY");
        Assert.Equal(0, rdl.Length);

        static void Check(ReportPage page, string[] value, double[] top) {
            var text = page.Items.OfType<PlacedReportText>().ToArray();
            Assert.Equal(value, text.Select(item => item.Value));
            Assert.Equal(top, text.Select(item => item.Rectangle.Top));
        }
    }

    private static byte[] RecordScopedPageLayout(string headerName = "@Page", int headerIndex = 9,
        string footerName = "@Last label", byte footerPool = 1, int footerIndex = 10, bool numericFurniture = false,
        bool includeReportHeader = false, byte[]? pageHeaderBackground = null,
        byte headerPool = 1, (string Group, string Decimal)? headerSeparators = null,
        string? pageFooterName = null, int reportFooterHeight = 400, int pageHeight = 2100, bool conditionalPageFooter = false,
        byte pageFooterPool = 1, int pageFooterIndex = 11, byte[]? reportHeaderExtra = null, bool conditionalPageHeader = true,
        byte[]? pageHeaderObject = null, bool includeReportFooter = true, bool emptyReportHeader = false,
        byte[][]? detailExtras = null, bool conditionalDetail = false, byte[]? suppressedReportFooter = null,
        int detailHeight = 500, byte[]? detailObject = null, byte[]? reportFooterObject = null,
        byte[]? nativeReportFooter = null, bool includePageHeader = true, byte[]? paperOptions = null,
        (string Name, int Ordinal, bool Numeric, byte[]? Conditions)? displayedDetail = null,
        (string Name, byte Pool, int Ordinal, int Height, bool Conditional)? secondDetail = null, bool keepDetailsTogether = false,
        (byte[] Format, byte[] Section)? linkedDetail = null, byte[]? secondHeaderBackground = null,
        (bool PageHeader, bool Detail) suppressBlank = default, bool printReportFooterAtBottom = false,
        (string Name, int Ordinal, bool BottomFirst)? additionalReportFooter = null,
        (int Color, byte[] Sides)? detailBorder = null, (string Name, int Ordinal)? growingSecondHeader = null,
        bool pageHeaderObjectsLast = false, bool conditionalFirstReportFooter = false, bool growFirstReportFooter = false,
        int? firstReportFooterTextHeight = null, byte[]? pageFooterBackground = null,
        (int Height, byte[] Objects, bool Suppressed)[]? reportHeaderBands = null, bool growReportHeader = false,
        int reportHeaderColorRef = -1, bool reportFooterAreaBreak = false, bool reportFooterSectionBreak = false,
        int detailSpacer = 0, int? reportHeaderVisibility = null, bool hidePageFooter = false, int? underlayReportHeader = null,
        (int Ordinal, int ColorRef)? underlayBackground = null, string? underlaidHeaderName = null,
        (byte[] Tail, byte[]? DetailReferences)? legacySectionData = null, string detailFont = "Arial", bool growDetail = false,
        byte[]? pageRecords = null, bool legacyClippedFields = false, string? pageHeaderSectionName = null,
        int? pageHeaderVisibility = null, bool emptyPageHeader = false, byte[]? pageFooterObject = null, int pageFooterHeight = 400,
        byte[][]? reportFooterObjects = null, bool bottomFooterArea = false, bool hiddenFooterArea = false, byte[]? footerConditions = null,
        byte headerInterpretation = 0, int? headerHeight = null, bool suppressDetails = false, byte[]? selectedChild = null,
        bool underlayPageHeader = false, (int Flags, int Keep) detailProperties = default) {
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] Unset(int count) => Enumerable.Range(0, count).SelectMany(_ => unset).ToArray();
        byte[] Format(byte area, bool conditional = false, bool suppressed = false, bool keepTogether = false,
            bool suppressBlankSection = false, bool printAtBottom = false, bool hiddenReportHeader = false,
            int colorRef = -1, bool breaksBefore = false, int visibilityOrdinal = 8, bool hiddenPageFooter = false, bool underlay = false,
            bool detail = false, bool footerArea = false) => Record(0x00ff,
            Record(0x00fe, [area], Word(hiddenReportHeader || underlay ? 1 : 0),
                Word(printAtBottom || hiddenReportHeader || hiddenPageFooter || underlay ? 1 : 0),
                Word(conditional || suppressed ? 0 : 1), Word(footerArea && hiddenFooterArea ? 0 : 1),
                Word(breaksBefore ? 1 : 0), Word(0), Word(keepTogether || printAtBottom ? 1 : detail ? detailProperties.Keep : 0),
                Word(suppressBlankSection ? 1 : 0),
                Word(0), Word(printAtBottom || (footerArea && bottomFooterArea) ? 1 : 0), Word(underlay ? 1 : 0), Dword(colorRef),
                legacySectionData?.Tail ?? [.. new byte[8], .. Name(string.Empty), .. new byte[7], .. Dword(0)]),
            legacySectionData is { } legacy ? (detail ? legacy.DetailReferences : null) ?? Unset(12)
                : conditional ? [.. Reference("@Section_Visibility", 1, visibilityOrdinal), .. Unset(13)]
                : underlay && underlayBackground is { } fill ? [.. Unset(9), .. Reference("@Section_Back_Color", 1, fill.Ordinal), .. Unset(4)]
                : Unset(14));
        byte[] Band(byte area, ushort tag, int height, byte[] field, bool conditional,
            byte[]? background = null, byte[][]? extraObjects = null, bool suppressed = false, bool printAtBottom = false,
            bool suppressBlankBand = false, bool breaksBefore = false, bool underlay = false, string? sectionName = null) {
            int objectCount = (field is { Length: > 0 } ? 1 : 0) + (background is null ? 0 : 1) + (extraObjects?.Length ?? 0);
            bool fieldFirst = tag == 0x0091 && pageHeaderObjectsLast;
            return [.. Record(tag, Record(0x008c, Dword(height), Word(tag == 0x0095 ? detailProperties.Flags : 0),
                    Word(objectCount), sectionName is null ? [] : Name(sectionName))),
                .. Record(0x009d), .. Format(area, conditional, suppressed,
                    keepTogether: underlay || (tag is 0x008d or 0x0093 or 0x0095) && suppressed,
                    suppressBlankSection: suppressBlankBand || (tag == 0x0091 && suppressBlank.PageHeader) || (tag == 0x0095 && suppressBlank.Detail),
                    printAtBottom: printAtBottom, hiddenReportHeader: (tag is 0x008d or 0x0095) && suppressed,
                    colorRef: underlay && underlayBackground is { } fill ? fill.ColorRef : tag == 0x008d ? reportHeaderColorRef : -1,
                    breaksBefore: breaksBefore,
                    visibilityOrdinal: tag == 0x008d ? reportHeaderVisibility ?? 8 : tag == 0x0091 ? pageHeaderVisibility ?? 8 : 8,
                    hiddenPageFooter: tag == 0x0093 && suppressed, underlay: underlay, detail: tag == 0x0095),
                .. (fieldFirst ? field : []), .. background ?? [],
                .. extraObjects?.SelectMany(item => item) ?? [], .. (fieldFirst ? [] : field), .. Record((ushort)(tag + 1))];
        }
        byte[] Area(byte area, ushort tag = 0, int height = 0, byte[]? field = null, bool conditional = false,
            byte[]? background = null, byte[][]? extraObjects = null, bool suppressed = false, byte[]? nextBand = null,
            byte[]? areaFormat = null, bool printAtBottom = false, bool sectionBreak = false, string? sectionName = null) {
            int bands = (field is null ? 0 : 1) + (nextBand is null ? 0 : 1);
            return [.. Record(0x008a, Dword(0), Word(bands)), .. Record(0x009c),
                .. areaFormat ?? Format(area, keepTogether: area == 4 && field is not null && keepDetailsTogether,
                    breaksBefore: tag == 0x008f && reportFooterAreaBreak, footerArea: tag == 0x008f),
                .. (field is null ? [] : Band(area, tag, height, field, conditional, background, extraObjects, suppressed, printAtBottom,
                    breaksBefore: sectionBreak, sectionName: sectionName, underlay: tag == 0x0091 && underlayPageHeader)),
                .. nextBand ?? [], .. Record(0x008b)];
        }
        byte[] Text(string field, byte pool, int ordinal, bool numeric = false, (string Group, string Decimal)? separators = null,
            byte[]? conditions = null, (int Color, byte[] Sides)? border = null, bool grows = false, int? height = null,
            string fontName = "Arial", byte interpretation = 0, int width = 5000, int top = 0) => [
            .. Record(0x009f, Record(0x009e, Dword(width), Dword(height ?? (conditions is null ? 250 : 400)), new byte[8], Name(string.Empty), Dword(-1),
                Record(0x0151), Record(0x0165), Name(string.Empty)), Reference(field, pool, ordinal), new byte[6], Word(ordinal), [pool]),
            .. Record(0x00be, Word(0), Word(top)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [1, 6], Word(1), Word(0), Word(grows ? 1 : 0), Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty), grows || legacyClippedFields ? [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0] : []),
                conditions ?? Unset(legacyClippedFields ? 11 : 14)),
            .. Record(0x00ed, Record(0x00ec, border?.Sides ?? new byte[4], new byte[6], Dword(border?.Color ?? 0), Dword(-1),
                [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), Unset(11)),
            .. Record(0x0101, Record(0x0100, Dword(0)), Unset(6)),
            .. Record(0x0008, Name(fontName), new byte[11], Word(400), Dword(200)),
            .. Record(0x0102), .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset),
            .. Record(0x00f9),
            .. (numeric ? Record(0x00f9, Record(0x00f8, Word(0), [1], Word(separators.HasValue ? 1 : 0), Word(1), Word(2),
                [9, 0], Word(0), [0], Name(separators?.Group ?? ","), Name(separators?.Decimal ?? "."),
                Name(string.Empty), Word(legacyClippedFields ? 1 : 0), new byte[4], Name("<Default Format>"),
                legacyClippedFields ? [0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0] : []), Unset(14)) : Record(0x00f9)),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[14], [interpretation, 0], Dword(65536), Dword(0), [0]), Unset(7)),
            .. Record(0x00eb), .. Record(0x00a0)
        ];
        return [
            .. pageRecords ?? [.. Record(0x0066, new byte[3], Dword(200), Dword(200), Dword(200), Dword(200)),
                .. Record(0x018e, Dword(9000), Dword(pageHeight), Unset(4), Word(1), paperOptions ?? [])],
            .. Record(0x0082), .. Record(0x009b, [2], Word(0)),
            .. (reportHeaderBands is { } headers
                ? [.. Record(0x008a, Dword(0), Word(headers.Length)), .. Record(0x009c), .. Format(2),
                    .. headers.SelectMany((header, index) => Band(2, 0x008d, header.Height, header.Objects, false,
                        suppressed: header.Suppressed, underlay: index == underlayReportHeader,
                        sectionName: index == underlayReportHeader ? underlaidHeaderName : null)),
                    .. Record(0x008b)]
                : includeReportHeader ? Area(2, 0x008d, 400,
                    Text(headerName, headerPool, headerIndex, numericFurniture, headerSeparators, grows: growReportHeader),
                conditional: reportHeaderVisibility is not null, background: reportHeaderExtra) : emptyReportHeader ? Area(2, 0x008d, 0, []) : Area(2)),
            .. (nativeReportFooter is not null ? [.. Record(0x008a, Dword(0), Word(1)), .. Record(0x009c),
                    .. Format(2, breaksBefore: reportFooterAreaBreak),
                    .. nativeReportFooter, .. Record(0x008b)]
                : suppressedReportFooter is not null ? Area(2, 0x008f, reportFooterHeight, suppressedReportFooter,
                    suppressed: true, printAtBottom: printReportFooterAtBottom, sectionBreak: reportFooterSectionBreak)
                : additionalReportFooter is { } another ? Area(2, 0x008f, reportFooterHeight,
                    another.BottomFirst ? Text(footerName, footerPool, footerIndex)
                        : Text(another.Name, 1, another.Ordinal, grows: growFirstReportFooter, height: firstReportFooterTextHeight),
                    conditional: conditionalFirstReportFooter,
                    nextBand: Band(2, 0x008f, reportFooterHeight,
                        another.BottomFirst ? Text(another.Name, 1, another.Ordinal) : Text(footerName, footerPool, footerIndex),
                        conditional: false, printAtBottom: printReportFooterAtBottom && !another.BottomFirst,
                        breaksBefore: reportFooterSectionBreak),
                    printAtBottom: printReportFooterAtBottom && another.BottomFirst)
                : reportFooterObjects is not null ? Area(2, 0x008f, reportFooterHeight, [], extraObjects: reportFooterObjects)
                : includeReportFooter ? Area(2, 0x008f, reportFooterHeight,
                    reportFooterObject ?? Text(footerName, footerPool, footerIndex, numericFurniture || selectedChild is not null, conditions: footerConditions, height: firstReportFooterTextHeight),
                    printAtBottom: printReportFooterAtBottom, sectionBreak: reportFooterSectionBreak) : Area(2)),
            .. Record(0x0083),
            .. Record(0x0084), .. Record(0x009b, [1], Word(0)),
            .. (emptyPageHeader ? Area(1, 0x0091, 0, []) : includePageHeader ? Area(1, 0x0091, headerHeight ?? 400,
                pageHeaderObject ?? Text(headerName, headerPool, headerIndex, numericFurniture, headerSeparators,
                    height: headerHeight, interpretation: headerInterpretation),
                conditional: pageHeaderVisibility.HasValue ||
                    (conditionalPageHeader && !numericFurniture && pageHeaderBackground is null && pageHeaderObject is null),
                background: pageHeaderBackground, sectionName: pageHeaderSectionName,
                nextBand: growingSecondHeader is { } caption
                    ? Band(1, 0x0091, 400, Text(caption.Name, 0, caption.Ordinal, grows: true), false, suppressBlankBand: true)
                    : secondHeaderBackground is not null ? Band(1, 0x0091, 400, secondHeaderBackground, false) : null) : Area(1)),
            .. (pageFooterName is null && pageFooterBackground is null && pageFooterObject is null ? Area(1) : Area(1, 0x0093, pageFooterHeight,
                pageFooterObject ?? (pageFooterName is null ? [] : Text(pageFooterName, pageFooterPool, pageFooterIndex, numericFurniture)),
                conditional: conditionalPageFooter, background: pageFooterBackground, suppressed: hidePageFooter)), .. Record(0x0085),
            .. Record(0x0086), .. Record(0x009b, [4], Word(0)),
            .. (selectedChild is null ? Area(4, 0x0095, detailHeight, detailObject ?? (displayedDetail is { } display
                ? Text(display.Name, 1, display.Ordinal, display.Numeric, conditions: display.Conditions)
                : Text("Items.Label", 0, 1, border: detailBorder, grows: growDetail, fontName: detailFont)), conditionalDetail, extraObjects: detailExtras, suppressed: suppressDetails,
                nextBand: linkedDetail?.Section ?? (secondDetail is { } next ? Band(4, 0x0095, next.Height,
                    Text(next.Name, next.Pool, next.Ordinal, numeric: true), next.Conditional)
                    : detailSpacer > 0 ? Band(4, 0x0095, detailSpacer, [], false) : null), areaFormat: linkedDetail?.Format)
                : SelectedDetailSection(Text("Items.Label", 0, 1, width: 2400), Text("Items.Note", 0, 2, width: 2400, top: 300), selectedChild)),
            .. Area(4), .. Record(0x0087)
        ];
    }
}
