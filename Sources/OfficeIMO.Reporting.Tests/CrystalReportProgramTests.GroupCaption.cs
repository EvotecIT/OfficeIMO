using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void CrystalStandaloneGroupNameFitsThePdfAndRetainsTheCompleteGroupKey() {
        const string fitted = "$15,000 to $35,000";
        const string overflow = "Territory with a long descriptive label";
        var definition = ReadGroupCaption(inHeader: false, footerObject: StandaloneGroupName());
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Rows.Add(fitted);
        rows.Rows.Add(overflow);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.Xml)
            .Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        string text = rendered.ExtractText();
        Assert.Contains(fitted, text);
        Assert.Contains("Territory", text);
        Assert.DoesNotContain("descriptive label", text);

        using var data = new MemoryStream();
        result.SaveAsDataXml(data);
        data.Position = 0;
        Assert.Equal(new[] { fitted, overflow }, XDocument.Load(data).Descendants("Group")
            .Select(group => (string?)group.Attribute("key")));

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_FIXED_TEXT"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    private static byte[] StandaloneGroupName(string name = "Group #1 Name", byte pool = 4, int ordinal = 0,
        byte[]? numberFormat = null, int left = 0, byte alignment = 0, byte secondaryAlignment = 6, int? colorSlot = null, int width = 1580, bool shadow = false, byte[]? growth = null) => [
        .. Record(0x009f, NativeTextGeometry(width, 235), Reference(name, pool, ordinal), new byte[6], Word(ordinal), [pool]),
        .. NativeTextProperties(true, Reference(string.Empty, 0, 0xffff), left: left, top: 0, alignment: alignment,
            secondaryAlignment: secondaryAlignment, frame: shadow, shadow: shadow, grows: growth is not null,
            growthExtension: growth), .. NativeTextFont(colorSlot),
        .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), UnsetTextReferences(1)),
        .. Record(0x00f9), .. (numberFormat is null ? Record(0x00f9) : Record(0x00f9, numberFormat, UnsetTextReferences(14))),
        .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
        .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
        .. Record(0x00eb), .. Record(0x00a0)
    ];

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EmbeddedGroupCaptionUsesTheActiveGroupInPdfAndEditableRdl(bool inHeader) {
        var definition = ReadGroupCaption(inHeader);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Rows.Add("Zulu");
        rows.Rows.Add("Alpha");
        rows.Rows.Add("Alpha");
        var output = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData)
            .Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        var captions = Assert.Single(output.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { "Totals for Alpha:\t", "Totals for Zulu:\t" }, captions.Select(caption => caption.Value));
        Assert.All(captions, caption => {
            Assert.Equal(ReportTextAlignment.Right, caption.Alignment);
            Assert.Equal(16.4d, caption.Rectangle.Height);
            Assert.Equal(14d, caption.FontSize);
            Assert.True(caption.Bold);
            Assert.Equal(0x000080, caption.Appearance.TextRgb);
            Assert.True(caption.UsesInlineTabs);
        });
        Assert.Equal(3, Assert.Single(output.Tables).Rows.Count);

        using var pdf = new MemoryStream();
        output.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var text = rendered.ExtractText();
        Assert.Contains("Totals for Alpha:", text);
        Assert.Contains("Totals for Zulu:", text);

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_INLINE_TABS"
            && item.LossKind == OfficeConversionLossKind.Omission);
        var root = XDocument.Load(rdl).Root!;
        XNamespace ns = root.Name.Namespace;
        var group = Assert.Single(root.Descendants(ns + "Group"), group => group.Element(ns + "GroupExpressions") is not null);
        var box = Assert.Single(root.Descendants(ns + "Textbox"));
        Assert.Equal("Right", Assert.Single(box.Descendants(ns + "TextAlign")).Value);
        Assert.Equal(new[] { "Totals for ", $"=First(Fields!Accounts_Region.Value, \"{group.Attribute("Name")?.Value}\")", ":\t" },
            box.Descendants(ns + "Value").Select(value => value.Value));
    }

    [Theory]
    [InlineData(0, true)]
    [InlineData(1, false)]
    public void EmbeddedGroupCaptionRequiresTheQualifiedGroupSlotAndBand(int ordinal, bool inDetail) {
        var definition = ReadGroupCaption(inHeader: true, ordinal, inDetail);
        _ = definition.Compile(ReportOutputs.ExcelData);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Embedded text field or layout", failure.Message);
    }

    [Theory]
    [InlineData(false, 2)]
    [InlineData(true, 2)]
    [InlineData(true, 4)]
    public void NativeKeepGroupTogetherMovesWholeGroupsBeforeAllowingOverflow(bool keepTogether, int secondGroupRows) {
        var definition = ReadGroupCaption(inHeader: true, printGroupDetails: true, keepTogether: keepTogether);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Rows.Add("Alpha");
        for (int i = 0; i < secondGroupRows; i++) rows.Rows.Add("Beta");
        var output = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData)
            .Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        string[][] expected = (keepTogether, secondGroupRows) switch {
            (false, _) => [["Totals for Alpha:\t", "Regional register", "Totals for Beta:\t", "Regional register"], ["Regional register"]],
            (true, 2) => [["Totals for Alpha:\t", "Regional register"], ["Totals for Beta:\t", "Regional register", "Regional register"]],
            _ => [["Totals for Alpha:\t", "Regional register"], ["Totals for Beta:\t", "Regional register", "Regional register", "Regional register"], ["Regional register"]]
        };
        Assert.Equal(expected, output.Pages.Select(page => page.Items.OfType<PlacedReportText>().Select(text => text.Value).ToArray()).ToArray());
        Assert.Equal(rows.Rows.Count, Assert.Single(output.Tables).Rows.Count);

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        var root = XDocument.Load(rdl).Root!;
        var ns = root.Name.Namespace;
        var member = Assert.Single(root.Descendants(ns + "Group"), group => group.Element(ns + "GroupExpressions") is not null).Parent!;
        Assert.Equal(keepTogether ? "true" : null, (string?)member.Element(ns + "KeepTogether"));
        Assert.Equal(keepTogether, conversion.Diagnostics.Any(item => item.Code == "RDL_EXPORT_CRYSTAL_KEEP_GROUP_TOGETHER"
            && item.LossKind == OfficeConversionLossKind.Approximation));
    }

    [Fact]
    public void NativeKeepGroupTogetherRequiresFirstPageEvidenceOnlyWhenPlacementCanChange() {
        var definition = ReadGroupCaption(inHeader: true, printGroupDetails: true, keepTogether: true);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        for (int i = 0; i < 4; i++) rows.Rows.Add("Alpha");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        var prepared = definition.Compile(ReportOutputs.Pdf).Prepare(options);
        var issue = Assert.Throws<ReportException>(() => prepared.Run());
        Assert.Equal("REPORT_GROUP_FIRST_PAGE_UNQUALIFIED", issue.Code);

        var data = definition.Compile(ReportOutputs.ExcelData | ReportOutputs.HtmlResponsive).Prepare(options).Run();
        Assert.Equal(4, Assert.Single(data.Tables).Rows.Count);
        Assert.Equal(5, Assert.Single(data.FlowSections).Body.Count);
    }

    [Fact]
    public void NativeKeepGroupTogetherChecksTheFreshPageWithItsActualHeader() {
        var groups = ReadGroupCaption(inHeader: true, printGroupDetails: true, keepTogether: true,
            groupHeaderHeight: 1750, detailHeight: 300);
        var limits = new LegacyImportLimits();
        var (layout, fields, compiled) = ReadPageNumberVisibility("PageNumber <> 2", limits, attributes: 5);
        var header = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        var section = Assert.Single(groups.Sections) with { PageBands = Assert.Single(header.Sections).PageBands };
        var definition = new ReportDocument(groups.Profile, groups.Datasets, [section], groups.DefaultCulture);

        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Rows.Add("Alpha");
        rows.Rows.Add("Beta");
        var prepared = definition.Compile(ReportOutputs.Pdf).Prepare(new ReportData { Tables = { ["Records"] = rows } });
        var issue = Assert.Throws<ReportException>(() => prepared.Run());
        Assert.Equal("REPORT_BAND_OVERFLOW", issue.Code);
    }

    [Fact]
    public void DeferredTextGroupUsesTheBoundKeyOncePerGroupAndKeepsAllDetailRows() {
        var definition = ReadGroupCaption(inHeader: true, producerMajor: 14, textRegister: true);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("West");
        rows.Rows.Add("East");
        rows.Rows.Add("East");
        var options = new ReportData();
        options.Tables["Records"] = rows;
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options).Run();
        using var table = result.CopyData("Records");
        Assert.Equal(new[] { "East", "East", "West" }, table.Rows.Cast<DataRow>().Select(row => row[GroupField]));
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var lines = rendered.ExtractText().Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(new[] { "Totals for East:", "Totals for West:" }, lines.Select(line => line.TrimEnd()));
    }

    [Theory]
    [InlineData("All", 2)]
    [InlineData("East", 1)]
    [InlineData("Missing", 0)]
    public void GroupVisibilityUsesTheCurrentKeyWithoutDroppingRowsOrChangingTextCounts(string region, int captions) {
        var definition = ReadGroupCaption(inHeader: true, producerMajor: 14, visibilityKey: GroupField,
            printGroupDetails: true, extraProgram: [.. Field("Note", CrystalSavedFieldType.String),
                .. NativeRecordSummary(6, "Accounts.Note", 1, 4, 4, 0)]);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("West", DBNull.Value);
        rows.Rows.Add("East", "");
        rows.Rows.Add("East", "Text");
        var options = new ReportData();
        options.Tables["Records"] = rows;
        options.Parameters.Set("Region", region);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.Xml).Prepare(options).Run();
        var text = result.Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()).Select(item => item.Value).ToArray();
        Assert.Equal(captions, text.Count(value => value.StartsWith("Totals for ", StringComparison.Ordinal)));
        Assert.Equal(captions > 0, text.Contains("Totals for East:\t"));
        Assert.Equal(3, text.Count(item => item == "Regional register"));
        using var xml = new MemoryStream();
        result.SaveAsDataXml(xml);
        xml.Position = 0;
        Assert.Equal(2, (int)Assert.Single(XDocument.Load(xml).Descendants("Summary")));
    }

    [Fact]
    public void GroupNameInASectionHonorsTheFormulaTextLimit() {
        var definition = ReadGroupCaption(inHeader: true, producerMajor: 14, visibilityKey: GroupField);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(new string('x', CrystalFormulaTokens.MaximumStringCharacters + 1));
        var options = new ReportData();
        options.Tables["Records"] = rows;
        options.Parameters.Set("Region", "East");
        var plan = definition.Compile(ReportOutputs.Pdf);
        var failure = Assert.Throws<ReportException>(() => plan.Prepare(options).Run());
        Assert.Equal("CRYSTAL_FORMULA_RANGE", failure.Code);
    }

    [Fact]
    public void GroupNameInASectionMustUseTheDeclaredKey() {
        var definition = ReadGroupCaption(inHeader: true, producerMajor: 14, visibilityKey: "Accounts.City");
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
        definition.Compile(ReportOutputs.ExcelData);
    }

    private static ReportDocument ReadGroupCaption(bool inHeader, int ordinal = 0, bool inDetail = false,
        bool printGroupDetails = false, bool keepTogether = false, int groupHeaderHeight = 400, int detailHeight = 500,
        byte[]? footerObject = null, byte[]? extraProgram = null, int repeatGroupHeader = 0, bool includeFooterCaption = false,
        byte[]? groupRecords = null, byte[]? groupOrder = null, byte[]? groupName = null,
        bool compactGroupBands = false, bool groupAreaBreak = false, int? producerMajor = null, byte[]? recordSelection = null,
        byte[][]? footerObjects = null, byte[][]? reportFooterObjects = null, byte[]? reportHeaderExtra = null, bool textRegister = false, string? visibilityKey = null, byte[]? footerPredicate = null, bool footerRecord = false,
        (int Index, byte[] Header, byte[] Footer, byte[] Definition)[]? nestedBands = null, byte[]? headerObject = null, bool integerGroup = false,
        byte[]? groupSelection = null, byte[]? pageRecords = null, byte[]? pageHeaderObject = null,
        int? hierarchyIndent = null, byte[][]? hierarchyHeader = null, LegacyImportLimits? limits = null,
        (string Prompt, byte[] Detail, byte[] Extra)? procedure = null,
        (bool Repeat, bool Keep)[]? pagination = null, byte[]? headerVisibility = null,
        byte[]? breakCondition = null) {
        byte[] font = [
            .. Record(0x0101, Record(0x0100, Dword(0x00800000)), UnsetTextReferences(6)),
            .. Record(0x0008, Name("Arial"), new byte[11], Word(700), Dword(280)), .. Record(0x0102)
        ];
        byte[] Literal(string text) => [.. Record(0x00c2, Name(text), Dword(0)), .. font, .. Record(0x00c3)];
        byte[] caption = [
            .. Record(0x00a5, NativeTextGeometry(4564, 328), new byte[8], Word(1), Dword(0), Word(0)),
            .. NativeTextProperties(true, Reference(string.Empty, 0, 0xffff), left: 0, top: 0),
            .. Record(0x00c0, new byte[12], [3], Word(0), Word(3), [0], Dword(65536), [0]),
            .. Literal("Totals for "),
            .. Record(0x00c4, Reference("Group #1 Name", 4, ordinal), new byte[10], Word(ordinal), [4]),
            .. font, .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0), Word(1)), UnsetTextReferences(1)),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00c5), .. Literal(":\t"), .. Record(0x00c1), .. Record(0x00a6)
        ];
        byte[] groupAreaExtension = compactGroupBands ? [] : [0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255];
        byte[] groupLayout = [
            .. Record(0x0088, Word(repeatGroupHeader), Word(keepTogether ? 1 : 0), Dword(hierarchyIndent ?? 0), [57, 81, 7, 0], groupAreaExtension),
            .. Record(0x009b, [3], Word(0)), .. Area(true, hierarchyHeader ?? (inHeader && !inDetail ? [headerObject ?? caption] : [])),
            .. Area(false, footerObjects ?? (footerObject is not null ? [footerObject]
                : includeFooterCaption || (!inHeader && !inDetail) ? [caption] : [])),
            .. groupRecords ?? [.. Group(textRegister ? 0 : 1), .. Record(0x00e6)], .. Record(0x0089)
        ];
        if (nestedBands is not null) {
            groupLayout = nestedBands.SelectMany(level => new byte[][] {
                Record(0x0088, Word(pagination?[level.Index].Repeat == true ? 1 : 0),
                    Word(pagination?[level.Index].Keep == true ? 1 : 0), [0, 0, 0, 0, 57, 81, 7, 0], groupAreaExtension),
                Record(0x009b, [3], Word(level.Index)), Area(true, [level.Header]), Area(false, [level.Footer]),
                level.Definition, Record(0x0089)
            }.SelectMany(data => data)).ToArray();
        }
        int? major = compactGroupBands ? 11 : producerMajor;
        byte[] version = major is int value ? Record(0x0064, Word(value), Word(0), [0, 0, 0]) : [];
        bool hasPrompts = visibilityKey is not null || footerPredicate is not null || procedure.HasValue;
        byte[]? promptDirectory = !hasPrompts ? null
            : [.. Dword(0), .. Dword(8), .. Dword(8), .. Dword(8), .. new byte[8], .. Dword(16), .. Dword(0)];
        byte[] visibility = visibilityKey is null ? [] : [
            .. TextParameter("Region", 0, false, []),
            .. Record(0x0077, Record(0x0076,
                Record(0x0071, Name("Section_Visibility"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
                Word(2), Reference("Group #1 Name", 4, 0), Reference("?Region", 5, 0),
                FormulaSource("GroupName ({" + visibilityKey + "}) <> {?Region} and {?Region} <> 'All'"),
                [6, 22, .. new byte[5], 1, .. new byte[3], 1, .. new byte[8]]), new byte[4])
        ];
        byte[] program = textRegister ? [
            .. Record(0x016d, new byte[32]), .. Field("Region", CrystalSavedFieldType.String),
            .. Formula("Group #1 Order", 5, "if IsNull ({" + GroupField + "})\r\nthen 2\r\nelse 2",
                [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8], Reference(GroupField, 0, 0), [0, 0, 1, .. new byte[16]]),
            .. DeferredLabel(0), .. groupLayout,
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(1), Word(1),
                [0, 1, .. new byte[5], 1, .. new byte[7], 1, .. new byte[11], 1, 0, 1, .. new byte[6]])
        ] : Definition([], groupLayout: groupLayout, groupOrder: groupOrder, groupName: groupName,
            recordSelection: recordSelection, groupSelection: groupSelection, promptDirectory: promptDirectory,
            regionType: integerGroup ? CrystalSavedFieldType.Int32 : CrystalSavedFieldType.String);
        byte[] contents = [.. version, .. RecordScopedPageLayout(includePageHeader: pageHeaderObject is not null, includeReportFooter: false,
                pageRecords: pageRecords, pageHeaderObject: pageHeaderObject, suppressDetails: hierarchyHeader is not null,
                includeReportHeader: reportHeaderExtra is not null || procedure.HasValue, reportHeaderExtra: reportHeaderExtra,
                headerName: procedure?.Prompt ?? "@Page", headerPool: procedure.HasValue ? (byte)5 : (byte)1,
                headerIndex: procedure.HasValue ? 2 : 9, conditionalPageHeader: !procedure.HasValue,
                detailExtras: procedure is { } display ? [display.Extra] : null,
                pageFooterName: footerRecord ? "Accounts.Status" : null, pageFooterPool: 0, pageFooterIndex: 1,
                reportFooterObjects: reportFooterObjects,
                detailObject: procedure?.Detail ?? (printGroupDetails ? null : inDetail ? caption : []), pageHeight: printGroupDetails ? 2500 : 4500,
                displayedDetail: printGroupDetails ? ("@Title", 0, false, null) : null, detailHeight: detailHeight),
            .. program, .. visibility, .. breakCondition ?? [], .. headerVisibility ?? [], .. footerPredicate ?? [], .. extraProgram ?? []];
        OfficeCompoundStream[] prompts = !hasPrompts ? [] : [new("PromptManager", new byte[16])];
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", DefinitionStream(contents)), .. prompts]));
        return CrystalReport.LoadReport(native, [], useSavedData: false, 360, limits).Definition;

        byte[] Area(bool header, byte[][] items) {
            ushort tag = header ? (ushort)0x0097 : (ushort)0x0099;
            byte[] band = items.Length == 0 ? [] : [
                .. Record(tag, Record(0x008c, Dword(header ? groupHeaderHeight : 400), Word(0), Word(items.Length))), .. Record(0x009d),
                .. Format(header, true), .. items.SelectMany(item => item), .. Record((ushort)(tag + 1))
            ];
            return [.. Record(0x008a, Dword(0), Word(items.Length == 0 ? 0 : 1)), .. Record(0x009c),
                .. Format(header, false), .. band, .. Record(0x008b)];
        }

        byte[] Format(bool header, bool section) => Record(0x00ff,
            Record(0x00fe, [3], Word(header ? 1 : 0), Word(section ? 1 : 0), Word(1), Word(1),
                Word(groupAreaBreak && header && !section ? 1 : 0), Word(0),
                Word(section ? 1 : 0), new byte[8], Dword(-1),
                [0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, .. new byte[compactGroupBands ? 7 : 14]]),
            header && !section && breakCondition is not null
                ? [.. UnsetTextReferences(2), .. Reference("@New_Page_Before", 1, 6), .. UnsetTextReferences(compactGroupBands ? 9 : 11)]
                : (header ? visibilityKey is not null || headerVisibility is not null : footerPredicate is not null) && section
                ? [.. Reference("@Section_Visibility", 1, 6), .. UnsetTextReferences(13)]
                : UnsetTextReferences(compactGroupBands ? 12 : 14));
    }
}
