using System.Text;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed class CrystalRdlExportTests {
    private static readonly XNamespace Rdl = "http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition";

    [Fact]
    public void RdlAuthoringKeepsScopedCrystalBandsAndSeparatesAliasesFromSourceColumns() {
        var selection = new ReportRecordSelection.TextEquals("Sales.Region", "North “Q” and ＂R＂");
        var dataset = new ReportDataset("Records", new Dictionary<string, string>(StringComparer.Ordinal) {
            ["Sales.Region"] = "Source Region",
            ["Sales.Amount"] = "Order Amount",
            ["Sales Amount"] = "Other Amount",
            ["Sales.Id"] = "Order ID"
        }, new Dictionary<string, Type>(StringComparer.Ordinal) {
            ["Sales.Region"] = typeof(string), ["Sales.Amount"] = typeof(decimal), ["Sales Amount"] = typeof(decimal),
            ["Sales.Id"] = typeof(int)
        }, new ReportRecordExecution((_, _, _) => throw new InvalidOperationException("Authoring must be inert."),
            new ReportRecordGroup("Sales.Region", StringComparer.Ordinal), new[] { new ReportRecordSummary(0, "Sales.Amount", true) },
            selection));
        var title = Band(new CrystalStaticExpression("=Actual report title"));
        var pageHeader = Band(new CrystalStaticExpression("Order amount"));
        var footer = Band(Described("Page total", new ReportExpressionDefinition.PageNumber(IncludeTotal: true)));
        var groupHeader = Band(Described("Group label", new ReportExpressionDefinition.GroupKey()));
        var groupFooter = Band(Described("Group amount", new ReportExpressionDefinition.Sum("Sales.Amount", InGroup: true)), "N2");
        var amount = new CrystalStaticExpression("Bound detail", "Sales.Amount");
        var id = new CrystalNonNegativeIntegerExpression(new CrystalStaticExpression("Bound ID", "Sales.Id"));
        var detail = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 16), new[] {
            new ReportTextItem(new ReportRectangle(0, 0, 200, 15), new[] { amount }, 10, numberFormat: "N2"),
            new ReportTextItem(new ReportRectangle(198, 0, 80, 15), new[] { id }, 10, numberFormat: "F0")
        }, detailDataset: "Records");
        var group = new ReportPositionedGroupItem("Records", new[] { groupHeader }, detail, new[] { groupFooter },
            ReportPageBreak.BeforeBandAndRestartNumbering);
        var definition = Definition(dataset, title, pageHeader, footer, group);
        using var output = new MemoryStream(Encoding.UTF8.GetBytes("Existing definition"));
        var blocked = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, output));
        Assert.Equal("Existing definition", Encoding.UTF8.GetString(output.ToArray()));
        Assert.Contains(blocked.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_BINDING"
            && item.LossKind == OfficeConversionLossKind.Omission);

        using var exported = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, exported, OfficeLossPolicy.Report);
        Assert.Equal("RDL-2016", conversion.Target);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_PAGINATION");
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_NUMERIC_FORMAT"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_INTEGER_DOMAIN"
            && item.LossKind == OfficeConversionLossKind.Omission);
        var xml = XDocument.Load(exported);
        XElement table = Assert.Single(xml.Descendants(Rdl + "Tablix"));
        var fields = xml.Descendants(Rdl + "Field").ToDictionary(field => field.Element(Rdl + "DataField")!.Value,
            field => (string)field.Attribute("Name")!);
        Assert.Equal(4, fields.Values.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        var groupElement = Assert.Single(table.Descendants(Rdl + "Group"), item => item.Element(Rdl + "GroupExpressions") is not null);
        string groupKey = groupElement.Element(Rdl + "GroupExpressions")!.Value;
        Assert.Contains("New System.Text.UnicodeEncoding(True, False, True)", groupKey);
        // A null key keeps its own group instead of failing inside GetBytes.
        Assert.Matches(@"^=If\(IsNothing\((Fields!\w+\.Value)\), Nothing, System\.BitConverter\.ToString\(.*GetBytes\(CStr\(\1\)\)\)\)$", groupKey);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_TEXT_ENCODING"
            && item.LossKind == OfficeConversionLossKind.Omission);
        string alias = fields["Order Amount"];
        string groupName = (string)groupElement.Attribute("Name")!;
        Assert.Contains(table.Descendants(Rdl + "Value"), item => item.Value == $"=Fields!{alias}.Value");
        Assert.Contains(table.Descendants(Rdl + "Value"), item => item.Value == $"=Fields!{fields["Order ID"]}.Value");
        var detailItems = Assert.Single(table.Descendants(Rdl + "ReportItems"), items => items.Elements(Rdl + "Textbox").Count() == 2);
        Assert.Equal(new[] { "0", "1" }, detailItems.Elements(Rdl + "Textbox").Select(box => box.Element(Rdl + "ZIndex")!.Value));
        Assert.Contains(table.Descendants(Rdl + "Value"), item => item.Value.Contains($"Sum(CDec(Fields!{alias}.Value), \"{groupName}\")"));
        Assert.Equal("true", groupElement.Element(Rdl + "PageBreak")!.Element(Rdl + "ResetPageNumber")!.Value);
        Assert.Equal("true", Assert.Single(table.Descendants(Rdl + "RepeatOnNewPage")).Value);
        var constant = Assert.Single(xml.Descendants(Rdl + "Value"), item => item.Value == "=Actual report title");
        Assert.Equal("Constant", (string?)constant.Attribute("EvaluationMode"));
        var pageFooter = Assert.Single(xml.Descendants(Rdl + "PageFooter"));
        Assert.Contains(pageFooter.Descendants(Rdl + "Value"), item => item.Value.Contains("Globals!TotalPages"));
        Assert.Contains(xml.Descendants(Rdl + "FilterExpression"), item => item.Value.Contains(
            "CompareOrdinal(CStr(Fields!" + fields["Source Region"] +
            ".Value), \"North \" & ChrW(8220) & \"Q\" & ChrW(8221) & \" and \" & ChrW(65282) & \"R\" & ChrW(65282)) = 0"));
    }

    [Theory]
    [InlineData("F2")]
    [InlineData("$#,##0.00;($#,##0.00)")]
    public void CrystalDoubleLiteralsPreservePrecisionInFormulaAndParameterMarkup(string format) {
        const double value = 0.84551240822557006;
        const string literal = "0.84551240822557006";
        var dataset = new ReportDataset("Records", new Dictionary<string, string> { ["Value"] = "Source Value" },
            new Dictionary<string, Type> { ["Value"] = typeof(double) });
        var detail = Band(Described("Scale", new ReportExpressionDefinition.ScaledNumber("Value", value, 1)),
            format, dataset.Name);
        var positioned = Definition(dataset, Band(new CrystalStaticExpression("Title")),
            Band(new CrystalStaticExpression("Heading")), Band(new CrystalStaticExpression("Footer")), detail);
        var definition = new ReportDocument(positioned.Profile, positioned.Datasets, positioned.Sections, positioned.DefaultCulture,
            parameters: new[] { new ReportParameter("Scale", typeof(double), choices: new[] { new ReportParameterChoice(value, "Factor") })
                .WithSavedValue(value, isFixed: true) });
        var parameter = Assert.Single(definition.Parameters);
        if (parameter.Choices is System.Collections.ICollection { SyncRoot: ReportParameterChoice[] choices }) {
            choices[0] = new ReportParameterChoice(42d, "Changed");
        }
        Assert.Equal(value, Assert.Single(parameter.Choices).Value);
        if (definition.Parameters is System.Collections.ICollection { SyncRoot: ReportParameter[] declarations }) {
            declarations[0] = new ReportParameter("Changed", typeof(string));
        }
        Assert.Same(parameter, Assert.Single(definition.Parameters));
        using var output = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, output, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_NUMERIC_RANGE"
            && item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_NUMERIC_FORMAT"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_SAVED_PARAMETER_CONTEXT"
            && item.LossKind == OfficeConversionLossKind.Omission);
        var xml = XDocument.Load(output);
        var expression = Assert.Single(xml.Descendants(Rdl + "TextRun").Select(run => run.Element(Rdl + "Value")!),
            item => item.Value.StartsWith("=", StringComparison.Ordinal));
        Assert.Contains(" * " + literal + " / ", expression.Value);
        var choice = Assert.Single(xml.Descendants(Rdl + "ParameterValue"));
        Assert.Equal(literal, choice.Element(Rdl + "Value")!.Value);
    }

    [Fact]
    public void RdlAuthoringBindsPhysicalPageFieldsToTheDetailRowScope() {
        var dataset = new ReportDataset("Records", new Dictionary<string, string> { ["Records.Key"] = "Source Key" },
            new Dictionary<string, Type> { ["Records.Key"] = typeof(string) });
        var header = Band(new CrystalStaticExpression("First record", "Records.Key"));
        var footer = Band(new CrystalStaticExpression("Last record", "Records.Key"));
        var detail = Band(new CrystalStaticExpression("Detail"), dataset: dataset.Name);
        var bands = new ReportPageBands(new[] { header }, new[] { header }, new[] { footer }) {
            HeaderRecordDataset = dataset.Name, FooterRecordDataset = dataset.Name
        };
        var report = new ReportDocument(ReportDocument.CrystalPositionedProfile, new[] { dataset }, new[] {
            new ReportSection(240, 150, 12, 12, 12, 12, 16, new[] { detail }, bands, UseStandardFontMetrics: true)
        }, System.Globalization.CultureInfo.GetCultureInfo("en-US"));
        using var output = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(report, output, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_PAGE_RECORDS"
            && item.LossKind == OfficeConversionLossKind.Approximation);

        var xml = XDocument.Load(output);
        var field = Assert.Single(xml.Descendants(Rdl + "Field"));
        Assert.Equal("Source Key", field.Element(Rdl + "DataField")!.Value);
        var detailRow = Assert.Single(xml.Descendants(Rdl + "TablixRow"));
        var source = Assert.Single(detailRow.Descendants(Rdl + "Textbox"), box =>
            box.Element(Rdl + "Visibility")?.Element(Rdl + "Hidden")?.Value == "true");
        Assert.Equal("=Fields!" + (string?)field.Attribute("Name") + ".Value",
            Assert.Single(source.Descendants(Rdl + "Value")).Value);
        string reference = "ReportItems!" + (string?)source.Attribute("Name") + ".Value";
        Assert.Equal("=First(" + reference + ")", Assert.Single(xml.Descendants(Rdl + "PageHeader")
            .SelectMany(page => page.Descendants(Rdl + "Value"))).Value);
        Assert.Equal("=Last(" + reference + ")", Assert.Single(xml.Descendants(Rdl + "PageFooter")
            .SelectMany(page => page.Descendants(Rdl + "Value"))).Value);

        var section = report.Sections.Single();
        var titled = new ReportDocument(report.Profile, report.Datasets, new[] {
            section with { PageBands = bands with { FirstPageHeader = new[] { Band(new CrystalStaticExpression("Title")), header } } }
        }, report.DefaultCulture);
        byte[] existing = output.ToArray();
        var blocked = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(titled, output));
        Assert.Contains(blocked.Report.Diagnostics,
            item => item.Code == "RDL_EXPORT_CRYSTAL_PAGE_HEADER_ORDER" && item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Equal(existing, output.ToArray());
    }

    [Fact]
    public void CrystalTextParameterChoicesRemainLiteralStringsInRdl() {
        var dataset = new ReportDataset("Records", new Dictionary<string, string> { ["Value"] = "Source Value" },
            new Dictionary<string, Type> { ["Value"] = typeof(string) });
        var detail = Band(new CrystalStaticExpression("Value", "Value"), dataset: dataset.Name);
        var positioned = Definition(dataset, Band(new CrystalStaticExpression("Title")),
            Band(new CrystalStaticExpression("Heading")), Band(new CrystalStaticExpression("Footer")), detail);
        var definition = new ReportDocument(positioned.Profile, positioned.Datasets, positioned.Sections, positioned.DefaultCulture,
            parameters: new[] { new ReportParameter("Basis", typeof(string), choices: [new("001", "First"), new("=value", "=Label")]) });
        using var output = new MemoryStream();
        ReportResultExports.SaveRdl(definition, output, OfficeLossPolicy.Report);
        var parameter = Assert.Single(XDocument.Load(output).Descendants(Rdl + "ReportParameter"));
        Assert.Equal("String", parameter.Element(Rdl + "DataType")?.Value);
        Assert.Null(parameter.Element(Rdl + "AllowBlank"));
        Assert.Equal(new[] { ("001", "First"), ("=\"=value\"", "=\"=Label\"") }, parameter.Descendants(Rdl + "ParameterValue").Select(choice =>
            (choice.Element(Rdl + "Value")!.Value, choice.Element(Rdl + "Label")!.Value)));
    }

    [Theory]
    [InlineData("x", 120)]
    [InlineData("“", 8220)]
    public void CrystalCharacterCountExportsOnlyAnEquivalentCaseSensitiveFormula(string character, int codeUnit) {
        const string field = "Items.Label";
        const string formula = """
            Local NumberVar Position;
            Local NumberVar matches := 0;
            Local NumberVar limit := Length({Items.Label});
            // Local names are case insensitive, but the character operand is case sensitive.
            For position := 1 To limit Step 1 Do (
                If ({Items.Label}[Position] = "x") Then (matches := matches + 1;)
                Else (matches := matches;)
            );
            matches
            """;
        var dataset = new ReportDataset("Records", new Dictionary<string, string> { [field] = "Source Label" },
            new Dictionary<string, Type> { [field] = typeof(string) });
        var title = Band(new CrystalStaticExpression("Title"));
        var header = Band(new CrystalStaticExpression("Heading"));
        var footer = Band(new CrystalStaticExpression("Footer"));
        string source = formula.Replace("\"x\"", "\"" + character + "\"");
        using var output = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(FromFormula(source), output, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CHARACTER_COUNT_RANGE"
            && item.LossKind == OfficeConversionLossKind.Omission);
        var xml = XDocument.Load(output);
        var declaredField = Assert.Single(xml.Descendants(Rdl + "Field"));
        Assert.Equal("Source Label", declaredField.Element(Rdl + "DataField")!.Value);
        string value = $"Fields!{(string?)declaredField.Attribute("Name")}.Value";
        Assert.Contains(xml.Descendants(Rdl + "Value"), item => item.Value ==
            $"=If(IsNothing({value}), Nothing, CObj(CDbl(Len(CStr({value})) - Len(Replace(CStr({value}), ChrW({codeUnit}), \"\", 1, -1, 0)))))");

        byte[] previous = output.ToArray();
        string weighted = source.Replace("matches + 1", "matches + 2");
        var blocked = Assert.Throws<OfficeConversionException>(() =>
            ReportResultExports.SaveRdl(FromFormula(weighted), output, OfficeLossPolicy.Report));
        Assert.Contains(blocked.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_EXPRESSION");
        Assert.Equal(previous, output.ToArray());

        ReportDocument FromFormula(string expression) => Definition(dataset, title, header, footer,
            Band(CrystalLocalNumberFormula.Compile("Matched characters", expression, field), "F0", dataset.Name));
    }

    [Fact]
    public void RdlAuthoringKeepsTheAlwaysVisibleGroupHeaderAndOrderedSubtotalStyles() {
        const string field = "Sales.Amount";
        var dataset = new ReportDataset("Records", new Dictionary<string, string> {
            ["Sales.Region"] = "Source Region", [field] = "Source Amount"
        }, new Dictionary<string, Type> { ["Sales.Region"] = typeof(string), [field] = typeof(decimal) },
            new ReportRecordExecution(include: null,
                new ReportRecordGroup("Sales.Region", StringComparer.Ordinal), new[] { new ReportRecordSummary(0, field, true) }));
        var title = Band(new CrystalStaticExpression("Title"));
        var header = Band(new CrystalStaticExpression("Heading"));
        var footer = Band(new CrystalStaticExpression("Footer"));
        var detail = Band(new CrystalStaticExpression("Detail value", field), "N2", dataset.Name);
        var highlights = new ReportCurrencyHighlights(new[] {
            new ReportCurrencyHighlight(true, 1000.00000000000000000001m, 0xff0000, null),
            new ReportCurrencyHighlight(false, 500m, 0x008000, 0xc0c0c0)
        });
        var subtotal = new ReportTextItem(new ReportRectangle(0, 0, 200, 15),
            new[] { Described("Subtotal", new ReportExpressionDefinition.Sum(field, InGroup: true)) },
            10, numberFormat: "N2", appearance: default(ReportTextAppearance) with { BackgroundRgb = 0xffffff },
            currencyHighlights: highlights);
        var groupFooter = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 16), new[] { subtotal });
        using var output = new MemoryStream();
        ReportResultExports.SaveRdl(FromGroupHeading(new CrystalStaticExpression("Order amount")), output, OfficeLossPolicy.Report);
        var xml = XDocument.Load(output);
        Assert.Contains(xml.Descendants(Rdl + "Value"), item => item.Value == "Order amount");
        var textBox = Assert.Single(xml.Descendants(Rdl + "Textbox"), item =>
            item.Descendants(Rdl + "Value").Any(value => value.Value.Contains("Sum(")));
        string ink = Assert.Single(textBox.Descendants(Rdl + "Color")).Value;
        string fill = Assert.Single(textBox.Descendants(Rdl + "BackgroundColor")).Value;
        Assert.Contains("<= 1000.00000000000000000001D, \"#FF0000\", If(", ink);
        Assert.Contains(">= 500D, \"#008000\", \"Black\")))", ink);
        Assert.Contains("<= 1000.00000000000000000001D, \"#FFFFFF\", If(", fill);
        Assert.Contains(">= 500D, \"#C0C0C0\", \"#FFFFFF\")))", fill);

        byte[] previous = output.ToArray();
        var blocked = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(
            FromGroupHeading(Described("Potentially blank group", new ReportExpressionDefinition.GroupKey())),
            output, OfficeLossPolicy.Report));
        Assert.Contains(blocked.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_LAYOUT");
        Assert.Equal(previous, output.ToArray());

        ReportDocument FromGroupHeading(ReportExpression label) {
            var groupHeader = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 16),
                new[] { new ReportTextItem(new ReportRectangle(0, 0, 200, 15), new[] { label }, 10) }, suppressIfBlank: true);
            return Definition(dataset, title, header, footer,
                new ReportPositionedGroupItem(dataset.Name, new[] { groupHeader }, detail, new[] { groupFooter }));
        }
    }

    [Fact]
    public void EmptyCrystalBandsRetainSpacingWithoutEmptyReportItems() {
        var dataset = new ReportDataset("Records", new Dictionary<string, string> { ["Value"] = "Value" },
            new Dictionary<string, Type> { ["Value"] = typeof(string) });
        var detail = Band(new CrystalStaticExpression("Bound detail", "Value"), dataset: "Records");
        var blank = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 12), Array.Empty<ReportItem>());
        var title = Band(new CrystalStaticExpression("Title"));
        var pageHeader = Band(new CrystalStaticExpression("Header"));
        var definition = Definition(dataset, title, pageHeader, blank, detail, blank);
        using var output = new MemoryStream();
        ReportResultExports.SaveRdl(definition, output, OfficeLossPolicy.Report);
        var xml = XDocument.Load(output);
        var pageFooter = Assert.Single(xml.Descendants(Rdl + "PageFooter"));
        var lastRow = xml.Descendants(Rdl + "TablixRow").Last();
        Assert.Equal("12pt", pageFooter.Element(Rdl + "Height")!.Value);
        Assert.Equal("12pt", lastRow.Element(Rdl + "Height")!.Value);
        Assert.Null(pageFooter.Element(Rdl + "ReportItems"));
        Assert.Null(Assert.Single(lastRow.Descendants(Rdl + "Rectangle")).Element(Rdl + "ReportItems"));
    }

    [Fact]
    public void UntranslatedCrystalExpressionsPreserveTheDestinationEvenWithAllow() {
        var dataset = new ReportDataset("Records", new Dictionary<string, string> { ["Value"] = "Value" },
            new Dictionary<string, Type> { ["Value"] = typeof(string) });
        var title = Band(new CrystalStaticExpression("Title"));
        var pageHeader = Band(new CrystalStaticExpression("Header"));
        var footer = Band(new CrystalStaticExpression("Footer"));
        var detail = Band(new CrystalStaticExpression("Unknown formula", _ => throw new InvalidOperationException()), dataset: dataset.Name);
        var definition = Definition(dataset, title, pageHeader, footer, detail);
        string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            string path = Path.Combine(folder, "report.rdlc");
            File.WriteAllText(path, "Existing definition");
            var failure = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, path, OfficeLossPolicy.Report));
            Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_EXPRESSION");
            Assert.Equal("Existing definition", File.ReadAllText(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(folder)));
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    [Theory]
    [InlineData(true, true, false, false)]
    [InlineData(false, true, false, false)]
    [InlineData(true, false, false, false)]
    [InlineData(true, true, true, false)]
    [InlineData(true, true, true, true)]
    public void RdlAuthoringKeepsCrystalMatrixTotalsAndAnEditableCompanionChart(bool showRowTotals,
        bool showColumnTotals, bool includeChart, bool includePrintDate) {
        var dataset = new ReportDataset("Records", new Dictionary<string, string> {
            ["Sales.Region"] = "Source Region", ["Sales.Channel"] = "Source Channel", ["Sales.Amount"] = "Source Amount"
        }, new Dictionary<string, Type> {
            ["Sales.Region"] = typeof(string), ["Sales.Channel"] = typeof(int), ["Sales.Amount"] = typeof(decimal)
        }, new ReportRecordExecution((_, _, _) => throw new InvalidOperationException("Authoring must be inert."),
            group: null, Array.Empty<ReportRecordSummary>(), new ReportRecordSelection.NumberAtLeastParameter("Sales.Channel", "Minimum")));
        var grid = new ReportTextAppearance(false, null, null, Frame: true, Shadow: false) { HairlineFrame = true };
        var label = new ReportCrossTabCellStyle(9, ReportTextAlignment.Left, true, grid);
        var amount = new ReportCrossTabCellStyle(8, ReportTextAlignment.Right, false, grid, "N2");
        double matrixTop = includeChart ? 110 : 6;
        var date = new ReportTextItem(new ReportRectangle(4, 2, 49.7, 11.05),
            [Described("Print Date", new ReportExpressionDefinition.PrintDate(AsText: false))], 10, numberFormat: "d");
        var dateBand = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 16), [date]);
        var following = includePrintDate ? new ReportCrossTabPageHeader([dateBand], 3) : null;
        var matrix = new ReportCrossTabItem(new ReportRectangle(4, matrixTop, 112, 48), "Summary",
            new ReportCrossTab(dataset.Name, "Sales.Region", "Sales.Channel", "Sales.Amount", Floating: false),
            new ReportCrossTabLayout(32, 40, 16, 16, label, label, amount, "All", RepeatRowLabels: true,
                ShowRowTotals: showRowTotals, ShowColumnTotals: showColumnTotals, CellPadding: 3), following);
        ReportItem[] items = includeChart
            ? [matrix, new ReportCrossTabChartItem(new ReportRectangle(4, 6, 160, 101),
                matrix.Definition, "=Sales", "Channels", "Turnover", "Arial")]
            : [matrix];
        var section = new ReportSection(612, 792, 18, 18, 18, 18, matrixTop + 50, items,
            new ReportPageBands(Array.Empty<ReportItem>(), Array.Empty<ReportItem>(), Array.Empty<ReportItem>()));
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, new[] { dataset }, new[] { section },
            System.Globalization.CultureInfo.GetCultureInfo("en-US"),
            parameters: new[] { new ReportParameter("Minimum", typeof(double)) });

        using var output = new MemoryStream(Encoding.UTF8.GetBytes("Existing definition"));
        var blocked = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, output));
        Assert.Equal("Existing definition", Encoding.UTF8.GetString(output.ToArray()));
        Assert.Contains(blocked.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGINATION");
        if (includeChart) {
            Assert.Contains(blocked.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CHART_APPEARANCE"
                && item.LossKind == OfficeConversionLossKind.Approximation);
        }

        using var exported = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, exported, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGINATION"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        var xml = XDocument.Load(exported);
        if (includePrintDate) {
            Assert.Contains(blocked.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGE_HEADER"
                && item.LossKind == OfficeConversionLossKind.Approximation);
            Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGE_HEADER"
                && item.LossKind == OfficeConversionLossKind.Approximation);
            var body = Assert.Single(xml.Descendants(Rdl + "Body"));
            var itemsInBody = body.Element(Rdl + "ReportItems")!.Elements().ToArray();
            Assert.Equal(new[] { "Chart", "Tablix", "Textbox" }, itemsInBody.Select(item => item.Name.LocalName));
            var exportedDate = itemsInBody[2];
            Assert.Equal("=Parameters!PrintDate.Value", Assert.Single(exportedDate.Descendants(Rdl + "Value")).Value);
            Assert.Equal("d", Assert.Single(exportedDate.Descendants(Rdl + "Format")).Value);
            Assert.Equal("DateTime", Assert.Single(xml.Descendants(Rdl + "ReportParameter"),
                parameter => (string?)parameter.Attribute("Name") == "PrintDate").Element(Rdl + "DataType")!.Value);
            Assert.Equal("165pt", exportedDate.Element(Rdl + "Top")!.Value);
            Assert.Equal("4pt", exportedDate.Element(Rdl + "Left")!.Value);
            Assert.Equal("572pt", exportedDate.Element(Rdl + "Width")!.Value);
            Assert.Equal("179pt", body.Element(Rdl + "Height")!.Value);

            var tallDate = new ReportTextItem(date.Rectangle with { Height = 757 }, date.Runs, date.FontSize, numberFormat: "d");
            var tallBand = new ReportPositionedBandItem(dateBand.Rectangle with { Height = 760 }, [tallDate]);
            var tallMatrix = new ReportCrossTabItem(matrix.Rectangle, matrix.Name, matrix.Definition, matrix.Layout,
                new ReportCrossTabPageHeader([tallBand], 3));
            var oversizedReport = new ReportDocument(definition.Profile, [dataset], [section with { Items = [tallMatrix] }],
                definition.DefaultCulture, parameters: definition.Parameters);
            var oversized = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(oversizedReport, output,
                OfficeLossPolicy.Report));
            Assert.Contains(oversized.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGE_HEADER_SIZE");
            Assert.Equal("Existing definition", Encoding.UTF8.GetString(output.ToArray()));
        }
        Assert.Equal("true", xml.Root!.Element(Rdl + "ConsumeContainerWhitespace")!.Value);
        var fields = xml.Descendants(Rdl + "Field").ToDictionary(field => field.Element(Rdl + "DataField")!.Value,
            field => (string)field.Attribute("Name")!);
        var tablix = Assert.Single(xml.Descendants(Rdl + "Tablix"));
        var cells = tablix.Descendants(Rdl + "CellContents").ToArray();
        var corner = Assert.Single(tablix.Element(Rdl + "TablixCorner")!.Descendants(Rdl + "CellContents"));
        Assert.Empty(corner.Descendants(Rdl + "Border"));
        Assert.All(cells.Where(cell => cell != corner), cell => {
            var border = Assert.Single(cell.Descendants(Rdl + "Border"));
            Assert.Equal("0.25pt", border.Element(Rdl + "Width")!.Value);
            Assert.Equal("Solid", border.Element(Rdl + "Style")!.Value);
        });
        var rowGroup = Assert.Single(tablix.Element(Rdl + "TablixRowHierarchy")!.Descendants(Rdl + "GroupExpression"));
        Assert.Contains($"(New System.Text.UnicodeEncoding(True, False, True)).GetBytes(CStr(Fields!{fields["Source Region"]}.Value))",
            rowGroup.Value);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_TEXT_ENCODING"
            && item.LossKind == OfficeConversionLossKind.Omission);
        var columnGroup = Assert.Single(tablix.Element(Rdl + "TablixColumnHierarchy")!.Descendants(Rdl + "GroupExpression"));
        Assert.Equal($"=Fields!{fields["Source Channel"]}.Value", columnGroup.Value);
        var rows = tablix.Descendants(Rdl + "TablixRow").ToArray();
        Assert.Equal(showColumnTotals ? 2 : 1, rows.Length);
        Assert.All(rows, row => Assert.Equal(showRowTotals ? 2 : 1, row.Descendants(Rdl + "TablixCell").Count()));
        string sum = $"Sum(CDec(Fields!{fields["Source Amount"]}.Value))";
        Assert.All(tablix.Descendants(Rdl + "TablixCell"), cell => {
            Assert.Equal($"=If(IsNothing({sum}), CDec(0), {sum})", Assert.Single(cell.Descendants(Rdl + "Value")).Value);
            Assert.Equal("3pt", Assert.Single(cell.Descendants(Rdl + "PaddingLeft")).Value);
        });
        Assert.Equal("true", tablix.Element(Rdl + "RepeatRowHeaders")!.Value);
        Assert.Equal(includeChart ? "110pt" : "6pt", tablix.Element(Rdl + "Top")!.Value);
        Assert.Equal("4pt", tablix.Element(Rdl + "Left")!.Value);
        Assert.Contains($"CDbl(Fields!{fields["Source Channel"]}.Value) >= CDbl(Parameters!Minimum.Value)",
            Assert.Single(xml.Descendants(Rdl + "FilterExpression")).Value);

        if (!includeChart) {
            Assert.Empty(xml.Descendants(Rdl + "Chart"));
            return;
        }

        var chart = Assert.Single(xml.Descendants(Rdl + "Chart"));
        Assert.Equal("Records", chart.Element(Rdl + "DataSetName")!.Value);
        Assert.Equal("6pt", chart.Element(Rdl + "Top")!.Value);
        Assert.Equal("101pt", chart.Element(Rdl + "Height")!.Value);
        var category = Assert.Single(chart.Element(Rdl + "ChartCategoryHierarchy")!.Descendants(Rdl + "ChartMember"));
        Assert.Equal(columnGroup.Value, Assert.Single(category.Descendants(Rdl + "GroupExpression")).Value);
        Assert.Equal(columnGroup.Value, Assert.Single(category.Descendants(Rdl + "SortExpression")).Element(Rdl + "Value")!.Value);
        Assert.Equal($"=If(IsNothing({sum}), CDec(0), {sum})", Assert.Single(chart.Descendants(Rdl + "Y")).Value);
        Assert.Equal("=\"=Sales\"", Assert.Single(chart.Descendants(Rdl + "ChartTitle")).Element(Rdl + "Caption")!.Value);
        Assert.Equal(new[] { "=\"Channels\"", "=\"Turnover\"" },
            chart.Descendants(Rdl + "ChartAxisTitle").Select(title => title.Element(Rdl + "Caption")!.Value));
    }

    [Fact]
    public void RdlAuthoringKeepsNestedMatrixTotalsAndEditableWeightedMeasures() {
        var dataset = new ReportDataset("Records", new Dictionary<string, string> {
            ["Sales.Country"] = "Source Country", ["Sales.Customer"] = "Source Customer",
            ["Sales.OrderDate"] = "Source Date", ["Sales.Amount"] = "Source Amount"
        }, new Dictionary<string, Type> {
            ["Sales.Country"] = typeof(string), ["Sales.Customer"] = typeof(string),
            ["Sales.OrderDate"] = typeof(DateTime), ["Sales.Amount"] = typeof(decimal)
        });
        var grid = new ReportTextAppearance(false, null, null, Frame: true, Shadow: false) { HairlineFrame = true };
        var label = new ReportCrossTabCellStyle(9, ReportTextAlignment.Left, true, grid);
        var amount = new ReportCrossTabCellStyle(8, ReportTextAlignment.Right, false, grid, "$#,##0.00;($#,##0.00)");
        var matrix = new ReportCrossTabItem(new ReportRectangle(4, 6, 235, 96), "Grouped sales",
            new ReportCrossTab(dataset.Name, [new("Sales.Country"), new("Sales.Customer")],
                [new("Sales.OrderDate", ReportCrossTabGrouping.CalendarYear), new("Sales.OrderDate", ReportCrossTabGrouping.CalendarQuarter)],
                [new("Sales.Amount", ReportCrossTabOperation.Sum), new("Sales.Amount", ReportCrossTabOperation.Average)]),
            new ReportCrossTabLayout(100, 40, 24, 24, label, label, amount, "All", RepeatRowLabels: false, CellPadding: 2) {
                RowTotalsFirst = true,
                ColumnTotalsFirst = true,
                RowTotalWidth = 55,
                Hierarchy = new ReportCrossTabHierarchyLayout(30, 42, 12, [new("Sum", label, amount), new("Average", label, amount)])
            });
        var section = new ReportSection(612, 792, 18, 18, 18, 18, 102, [matrix],
            new ReportPageBands(Array.Empty<ReportItem>(), Array.Empty<ReportItem>(), Array.Empty<ReportItem>()));
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, [dataset], [section],
            System.Globalization.CultureInfo.GetCultureInfo("en-US"));
        using var strict = new MemoryStream(Encoding.UTF8.GetBytes("Existing definition"));

        var rejected = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, strict));
        Assert.Contains(rejected.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGINATION");
        Assert.Equal("Existing definition", Encoding.UTF8.GetString(strict.ToArray()));

        using var output = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, output, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_CROSS_TAB_PAGINATION"
            && item.LossKind == OfficeConversionLossKind.Approximation);
        var xml = XDocument.Load(output);
        var names = xml.Descendants(Rdl + "Field").ToDictionary(field => field.Element(Rdl + "DataField")!.Value,
            field => (string)field.Attribute("Name")!);
        var tablix = Assert.Single(xml.Descendants(Rdl + "Tablix"));
        var rowAxes = tablix.Element(Rdl + "TablixRowHierarchy")!.Element(Rdl + "TablixMembers")!.Elements().ToArray();
        var columnAxes = tablix.Element(Rdl + "TablixColumnHierarchy")!.Element(Rdl + "TablixMembers")!.Elements().ToArray();
        Assert.Equal(new[] { "All", "=" + Field("Source Country") }, rowAxes.Select(HeaderValue));
        var customers = Children(rowAxes[1]);
        Assert.Equal(new[] { "All", "=" + Field("Source Customer") }, customers.Select(HeaderValue));
        Assert.Null(customers[0].Element(Rdl + "Group"));
        Assert.Equal(string.Empty, HeaderValue(columnAxes[0]));
        Assert.Equal("All", HeaderValue(columnAxes[1]));
        Assert.Contains($"CDate({Field("Source Date")}).Year", HeaderValue(columnAxes[2]));
        var quarters = Children(columnAxes[2]);
        Assert.Equal("All", HeaderValue(quarters[0]));
        Assert.Null(quarters[0].Element(Rdl + "Group"));
        Assert.Contains($"(CDate({Field("Source Date")}).Month - 1) \\ 3",
            Assert.Single(quarters[1].Descendants(Rdl + "GroupExpression")).Value);
        Assert.Contains("& \"/\" &", HeaderValue(quarters[1]));

        var rows = tablix.Descendants(Rdl + "TablixRow").ToArray();
        Assert.Equal(3, rows.Length);
        string amountField = Field("Source Amount");
        string sum = $"Sum(If(IsNothing({amountField}), CDec(0), CDec({amountField})))";
        string count = $"Count({amountField})";
        Assert.All(rows, row => {
            var cells = row.Descendants(Rdl + "TablixCell").ToArray();
            Assert.Equal(4, cells.Length);
            Assert.Equal(new[] { "Sum", "Average" }, StackedValues(cells[0]));
            Assert.All(cells.Skip(1), cell => Assert.Equal([
                $"=If(IsNothing({sum}), CDec(0), {sum})",
                $"=If({count} = 0, CDec(0), CDec({sum}) / {count})"
            ], StackedValues(cell)));
        });

        string Field(string name) => $"Fields!{names[name]}.Value";
        static string HeaderValue(XElement member) =>
            Assert.Single(member.Element(Rdl + "TablixHeader")!.Descendants(Rdl + "Value")).Value;
        static XElement[] Children(XElement member) => member.Element(Rdl + "TablixMembers")!.Elements().ToArray();
        static string[] StackedValues(XElement cell) =>
            cell.Element(Rdl + "CellContents")!.Element(Rdl + "Rectangle")!.Element(Rdl + "ReportItems")!
                .Elements(Rdl + "Textbox").Select(box => Assert.Single(box.Descendants(Rdl + "Value")).Value).ToArray();
    }

    private static ReportDocument Definition(ReportDataset dataset, ReportPositionedBandItem title, ReportPositionedBandItem pageHeader,
        ReportPositionedBandItem pageFooter, params ReportItem[] body) =>
        new(ReportDocument.CrystalPositionedProfile, new[] { dataset }, new[] {
            new ReportSection(612, 792, 18, 18, 18, 18, body.Sum(item => item.Rectangle.Height), body,
                new ReportPageBands(new ReportItem[] { title, pageHeader }, new[] { pageHeader }, new[] { pageFooter }),
                UseStandardFontMetrics: true)
        }, System.Globalization.CultureInfo.GetCultureInfo("en-US"));

    private static ReportPositionedBandItem Band(ReportExpression value, string? format = null, string? dataset = null) =>
        new(new ReportRectangle(0, 0, 0, 16), new[] { new ReportTextItem(new ReportRectangle(0, 0, 200, 15),
            new[] { value }, 10, numberFormat: format) }, detailDataset: dataset);

    private static ReportExpression Described(string name, ReportExpressionDefinition description) =>
        new CrystalStaticExpression(name, _ => throw new InvalidOperationException("Authoring must be inert."), definition: description);
}
