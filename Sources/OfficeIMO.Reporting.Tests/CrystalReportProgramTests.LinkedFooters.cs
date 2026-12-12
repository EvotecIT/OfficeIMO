using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Serialization;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RdlPackagePreservesTheNativeLinkedFooterAndItsTypedBindings(bool childPrintDate) {
        using var source = CreateLinkedParentReport("LanguageCode", includeChildPrintDate: childPrintDate).Report;
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 240);
        string path = Path.GetTempFileName();
        try {
            byte[] original = [0x52, 0x44, 0x4c];
            File.WriteAllBytes(path, original);
            Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, path, OfficeConversionLossPolicy.Allow));
            Assert.Equal(original, File.ReadAllBytes(path));
            Assert.Throws<OfficeConversionException>(() => RdlReport.SavePackage(definition, path));
            Assert.Equal(original, File.ReadAllBytes(path));

            var report = RdlReport.SavePackage(definition, path, OfficeConversionLossPolicy.Allow);
            Assert.Equal(path, report.OutputPath);
            Assert.Equal(2, report.ItemsWritten);
            using var input = File.OpenRead(path);
            using var zip = new ZipArchive(input, ZipArchiveMode.Read);
            var manifest = Part("Manifest.xml").Root!;
            Assert.Equal("1", (string?)manifest.Attribute("version"));
            var child = Assert.Single(manifest.Elements("Subreport"));
            Assert.Equal("ReportFooter", (string?)child.Attribute("band"));
            Assert.Equal("Records", (string?)child.Attribute("dataset"));
            Assert.Null(child.Attribute("detailRowParameter"));
            Assert.Contains(child.Elements("Field"), field => (string?)field.Attribute("name") == "Code" &&
                (string?)field.Attribute("type") == "System.Int16");
            var root = Part((string)manifest.Attribute("root")!);
            var childReport = Part((string)child.Attribute("file")!);
            XNamespace ns = root.Root!.Name.Namespace;
            string context = (string)child.Attribute("contextDataset")!;
            var contextDataset = Assert.Single(childReport.Descendants(ns + "DataSet"), element => (string?)element.Attribute("Name") == context);
            Assert.Equal("Active", Assert.Single(contextDataset.Descendants(ns + "DataField")).Value);
            Assert.Contains(childReport.Descendants(ns + "Value"), value => value.Value.Contains($"First(Fields!Active.Value, \"{context}\")", StringComparison.Ordinal));
            var invocation = Assert.Single(root.Descendants(ns + "Subreport"));
            Assert.Equal((string?)child.Attribute("name"), (string?)invocation.Element(ns + "ReportName"));
            Assert.Equal(childReport.Descendants(ns + "ReportParameter").Select(element => (string?)element.Attribute("Name")).OrderBy(name => name),
                invocation.Descendants(ns + "Parameter").Select(element => (string?)element.Attribute("Name")).OrderBy(name => name));
            var binding = Assert.Single(child.Elements("Parameter"));
            Assert.Equal("System.Double", (string?)binding.Attribute("type"));
            var argument = Assert.Single(invocation.Descendants(ns + "Parameter"), element =>
                (string?)element.Attribute("Name") == (string?)binding.Attribute("name"));
            Assert.Contains("Parameters!LanguageCode.Value", (string)argument.Element(ns + "Value")!);
            Assert.Contains("If(", (string)argument.Element(ns + "Value")!);
            if (childPrintDate) {
                string date = (string)manifest.Element("Report")!.Attribute("printDateParameter")!;
                var dateDeclaration = Assert.Single(root.Descendants(ns + "ReportParameter"), element => (string?)element.Attribute("Name") == date);
                Assert.Equal("true", (string?)dateDeclaration.Element(ns + "Nullable"));
                Assert.Equal("=Nothing", (string?)Assert.Single(dateDeclaration.Descendants(ns + "Value")));
                var childDate = Assert.Single(invocation.Descendants(ns + "Parameter"), element =>
                    (string?)element.Attribute("Name") == (string?)child.Attribute("printDateParameter"));
                string value = (string)childDate.Element(ns + "Value")!;
                Assert.Contains("If(", value);
                Assert.Contains("REPORT_PRINT_DATE_MISSING", value);
            }

            XDocument Part(string file) {
                using var part = zip.GetEntry(file)!.Open();
                return XDocument.Load(part);
            }
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeFooterLinksKeepCanonicalChildParametersAndResolveVisibleChildrenOnce(bool additionalRootCommand) {
        var plan = ReadLinkedFooters("Language", additionalRootCommand);
        Assert.All(plan.Children, child => Assert.Equal(ReportBandKind.ReportFooter, child.Site.Band));
        Assert.Equal(new[] { "RegisterLanguage", "CardLanguage" }, plan.Children.Select(child => Assert.Single(child.Links).ChildParameter));
        var copy = CrystalReportImport.ReadLinkedDataExchange(ReportLinkedDataSerializer.Write(plan));
        using var parent = new DataTable();
        parent.Columns.Add("Totals.Register", typeof(double));
        parent.Columns.Add("Totals.Card", typeof(double));
        parent.Rows.Add(18.5d, 0d);
        parent.Rows.Add(0d, 32.25d);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = parent } };
        options.Parameters.Set("Language", 9);
        if (additionalRootCommand) options.Parameters.Set("Resource", "Runtime source");
        using var childRows = new DataTable();
        childRows.Columns.Add("Amount", typeof(double));
        childRows.Columns.Add("Code", typeof(short));
        childRows.Rows.Add(32.25d, (short)-7);
        var requests = new List<ReportSubreportRequest>();
        DataTable Resolve(ReportSubreportRequest request, CancellationToken token) {
            requests.Add(request);
            return childRows;
        }

        using var result = Assert.Single(copy.ResolveReportFooters(options, Resolve, default));
        var request = Assert.Single(requests);
        Assert.Equal("CardTotals", request.Site.SectionName);
        Assert.Null(request.PageNumber);
        Assert.Null(request.DetailRowIndex);
        Assert.Equal(new KeyValuePair<string, object>("CardLanguage", 9d), Assert.Single(request.Parameters));
        Assert.Equal(typeof(short), request.Columns["Code"]);
        var row = Assert.Single(result.Rows.Rows.Cast<DataRow>());
        Assert.Equal(32.25d, row["Amount"]);
        Assert.Equal((short)-7, Assert.IsType<short>(row["Code"]));
        Assert.Equal("REPORT_SUBREPORT_SCOPE", Assert.Throws<ReportException>(() => copy.ResolvePageHeaders(options, 1, Resolve, default)).Code);
    }

    [Fact]
    public void FooterAliasMustMatchTheLinkedParentDeclaration() {
        var failure = Assert.Throws<ReportException>(() => ReadLinkedFooters("UnrelatedLanguage"));
        Assert.Equal("CRYSTAL_SUBREPORT_UNSUPPORTED", failure.Code);
        Assert.Contains("alias", failure.Message);
    }

    [Fact]
    public void LinkedPageHeaderUsesOneTypedParameterSnapshotForAllPages() {
        using var source = CreateLinkedParentReport("LanguageCode", pageHeader: true).Report;
        var (definition, _) = CrystalReportImport.LoadReport(source, [], false, 240);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        for (int i = 1; i <= 4; i++) rows.Rows.Add(i, $"Line {i}");
        int calls = 0;
        var options = new ReportRunOptions { MaxRows = 5 };
        options.SetData("Records", rows);
        options.Parameters.Set("LanguageCode", 9);
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx);
        Assert.Equal("REPORT_SUBREPORT_DATA_MISSING", Assert.Throws<ReportException>(() => plan.Prepare(options)).Code);
        using var child = new DataTable();
        child.Columns.Add("Code", typeof(short));
        child.Columns.Add("Label", typeof(string));
        child.Rows.Add((short)7, "Child");
        options.SubreportResolver = (request, _) => {
            Assert.Null(request.PageNumber);
            Assert.Null(request.DetailRowIndex);
            Assert.Equal("RegisterTitle", request.ObjectName);
            Assert.Equal(9d, request.Parameters["LanguageCode"]);
            calls++;
            return child;
        };
        var prepared = plan.Prepare(options);
        child.Clear();
        options.Parameters.Set("LanguageCode", 11);
        var result = prepared.Run();
        Assert.Equal(1, calls);
        Assert.Equal(4, Assert.Single(result.Tables).Rows.Count);
        Assert.True(result.PageCount > 1);
        Assert.All(result.Pages, page => Assert.Equal(new[] { "DE", "Child" },
            page.Items.OfType<PlacedReportText>().Take(2).Select(item => item.Value)));
        Assert.Equal(new[] { "Line 1", "Line 2", "Line 3", "Line 4" }, result.Pages.SelectMany(page =>
            page.Items.OfType<PlacedReportText>().Skip(2)).Select(item => item.Value));
    }

    [Theory]
    [InlineData(0, 0, "object geometry")]
    [InlineData(5400, 1, "object border and fill")]
    public void LinkedNativeParentKeepsItsTableWhenFooterPresentationIsUnsupported(int width, byte stroke, string reason) {
        using var report = LinkedParentReport("LanguageCode", width: width, stroke: stroke);
        var (definition, _) = CrystalReportImport.LoadReport(report, [], false, 240);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(42.25d, "Parent row");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 9);
        var result = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();
        var record = Assert.Single(Assert.Single(result.Tables).Rows.Cast<DataRow>());
        Assert.Equal(42.25d, Assert.IsType<double>(record["Items.Code"]));
        Assert.Equal("Parent row", record["Items.Label"]);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(reason, failure.Message);

        report.Position = 0;
        var inspected = CrystalReportImport.InspectReport(report, [], 240);
        Assert.Null(inspected.DataDiagnostic);
        Assert.Equal(1, inspected.Features[CrystalReportFeature.SubreportObject]);
        Assert.Equal(failure.Code, inspected.PrintDiagnostic?.Code);
    }

    [Theory]
    [InlineData(2)]
    [InlineData(4)]
    public void NativeFooterLoadsItsChildWithItsOwnDataAndLinkedParameterAtTheAuthoredPosition(int paperPadding) {
        using var report = CreateLinkedParentReport("LanguageCode", childPaperOptions: new byte[paperPadding]).Report;
        var (definition, _) = CrystalReportImport.LoadReport(report, [], false, 240);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(42.25d, "Parent row");
        using var child = new DataTable();
        child.Columns.Add("Code", typeof(short));
        child.Columns.Add("Label", typeof(string));
        child.Rows.Add((short)7, "Native child row");
        string? linkedSite = null;
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 9);
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx);
        var missing = Assert.Throws<ReportException>(() => plan.Prepare(options));
        Assert.Equal("REPORT_SUBREPORT_DATA_MISSING", missing.Code);
        Assert.Equal("Subdocument 1", missing.Location);

        // The public resolver is the application's input for a linked child without saved rows.
        options.SubreportResolver = (request, _) => {
            linkedSite = request.ObjectName;
            Assert.Equal("Subdocument 1", request.ChildId);
            Assert.Equal(typeof(short), request.Columns["Code"]);
            Assert.Equal(9d, request.Parameters["LanguageCode"]);
            return child;
        };
        var result = plan.Prepare(options).Run();

        Assert.Equal("RegisterTotalsChild", linkedSite);
        Assert.Equal("Parent row", Assert.Single(result.Tables.Single().Rows.Cast<DataRow>())["Items.Label"]);
        Assert.Collection(Assert.Single(result.Pages).Items.OfType<PlacedReportText>(),
            parent => Assert.Equal("Parent row", parent.Value),
            language => {
                Assert.Equal("DE", language.Value);
                Assert.Equal(new ReportRectangle(40, 38, 250, 12.5), language.Rectangle);
            },
            detail => {
                Assert.Equal("Native child row", detail.Value);
                Assert.Equal(new ReportRectangle(40, 58, 250, 12.5), detail.Rectangle);
            });
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        pdf.Position = 0;
        using var rendered = PdfDocument.Load(pdf);
        Assert.Contains("Native child row", rendered.ExtractText());

        rows.Rows[0]["Items.Code"] = 0d;
        options.SubreportResolver = null;
        var suppressed = plan.Prepare(options).Run();
        Assert.Equal("Parent row", Assert.Single(Assert.Single(suppressed.Pages).Items.OfType<PlacedReportText>()).Value);
    }

    [Fact]
    public void EmbeddedChildWithNonzeroPaperOptionsRetainsATabularDefinition() {
        using var report = CreateLinkedParentReport("LanguageCode", childPaperOptions: [0, 0, 0, 1]).Report;
        var child = CrystalReportImport.LoadLinkedChildReport(report, [], 1, 240);

        Assert.Equal(ReportOutputs.TabularXlsx, child.Compile(ReportOutputs.TabularXlsx).Outputs);
        var error = Assert.Throws<ReportException>(() => child.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Paper options", error.Message);
    }

    [Fact]
    public void LinkedChildPictureBudgetLeavesParentTabularExecutionAvailable() {
        var fixture = CreateLinkedParentReport("LanguageCode", width: 7000, includeChildPicture: true);
        using var report = fixture.Report;
        var limits = new OfficeLegacyImportLimits { MaxResourceBytes = fixture.DefinitionBytes };
        var (limited, _) = CrystalReportImport.LoadReport(report, [], false, 240, limits);
        using var parent = new DataTable();
        parent.Columns.Add("Items.Code", typeof(double));
        parent.Columns.Add("Items.Label", typeof(string));
        parent.Rows.Add(42.25d, "Parent row");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = parent } };
        options.Parameters.Set("LanguageCode", 9);

        var data = limited.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();
        Assert.Equal(42.25d, Assert.Single(data.Tables.Single().Rows.Cast<DataRow>())["Items.Code"]);
        var printError = Assert.Throws<ReportException>(() => limited.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_LIMIT", printError.Code);
        Assert.Equal("crystal-print-resources", Assert.IsType<OfficeInspectionResourceLimitException>(printError.InnerException).Owner);

        report.Position = 0;
        var (pixelLimited, _) = CrystalReportImport.LoadReport(report, [], false, 240, new OfficeLegacyImportLimits { MaxImagePixels = 1 });
        var pixelError = Assert.Throws<ReportException>(() => pixelLimited.Compile(ReportOutputs.Pdf));
        Assert.Equal(nameof(OfficeLegacyImportLimits.MaxImagePixels),
            Assert.IsType<OfficeInspectionResourceLimitException>(pixelError.InnerException).LimitName);

        report.Position = 0;
        var (qualified, _) = CrystalReportImport.LoadReport(report, [], false, 240);
        using var child = new DataTable();
        child.Columns.Add("Code", typeof(short));
        child.Columns.Add("Label", typeof(string));
        child.Rows.Add((short)7, "Child row");
        options.SubreportResolver = (_, _) => child;
        var rendered = qualified.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var image = Assert.Single(Assert.Single(rendered.Pages).Items.OfType<PlacedReportImage>());
        Assert.Equal(EmbeddedBitmap(), image.Bytes);
    }

    [Fact]
    public void LinkedNativeParentRejectsUnboundChildAliasInLoadAndInspection() {
        using var report = LinkedParentReport("UnrelatedLanguage");
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(report, [], false, 240));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains("alias", failure.Message);

        report.Position = 0;
        var inspected = CrystalReportImport.InspectReport(report, [], 240);
        Assert.Null(inspected.Definition);
        Assert.Equal(failure.Message, inspected.DataDiagnostic?.Message);
    }

    [Fact]
    public void LinkedNativeParentAcceptsARootNumericPromptWithAFieldLookup() {
        byte[] prompt = LanguageParameter("Region", 1, lookup: ("Items.Code", 0));
        using var source = CreateLinkedParentReport("LanguageCode", rootParameter: prompt).Report;

        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 240);

        Assert.Contains(definition.Parameters, parameter => parameter.Name == "Region");
        Assert.Null(definition.PrintDiagnostic);
    }

    [Fact]
    public void LinkedNativeParentRejectsACompoundNameContainingAStorageSeparator() {
        using var report = LinkedParentReport("LanguageCode", invalidChildName: true);
        Assert.Throws<InvalidDataException>(() => CrystalReportImport.LoadReport(report, [], false, 240));

        report.Position = 0;
        Assert.Throws<InvalidDataException>(() => CrystalReportImport.InspectReport(report, [], 240));
    }

    private static MemoryStream LinkedParentReport(string childAlias, bool invalidChildName = false, int width = 5400, byte stroke = 0) =>
        CreateLinkedParentReport(childAlias, invalidChildName, width, stroke).Report;

    private static (MemoryStream Report, int DefinitionBytes) CreateLinkedParentReport(string childAlias, bool invalidChildName = false,
        int width = 5400, byte stroke = 0, bool includeChildPicture = false, byte[]? childPaperOptions = null,
        bool includeChildPrintDate = false, byte[]? childLayout = null, byte[]? rootParameter = null, bool pageHeader = false) {
        byte[] source = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number, additionalParameter: rootParameter,
            extraFormulas: pageHeader ? [] : FooterVisibilityFormula("Code", 0, table: "Items")),
            .. (pageHeader ? RecordScopedPageLayout(pageHeaderSectionName: "RegisterHeader", includeReportFooter: false,
                pageHeaderObject: LinkedObject("RegisterTitle", 1, 0, Reference("?LanguageCode", 5, 0), detail: false, placement: (width, stroke)))
                : RecordScopedPageLayout(includePageHeader: false, nativeReportFooter: LinkedFooterSection("RegisterTotals", 1, 0, 7,
                    parentParameter: "LanguageCode", placement: (width, stroke))))];
        byte[] child = [.. Record(0x0064, Word(12), new byte[5], Name("Register")),
            .. DeclarativeDefinition(languageAlias: childAlias),
            .. (childLayout ?? RecordScopedPageLayout(headerName: "@Language", headerIndex: 1, includeReportHeader: true,
                includePageHeader: false, includeReportFooter: false, detailHeight: 300,
                detailExtras: includeChildPicture ? [Picture(500, 800, 600, 240, alternateReference: true)] : null,
                paperOptions: childPaperOptions, reportHeaderExtra: includeChildPrintDate ? ShortPrintDateField() : null))];
        const string rootName = "Subdocument 1_Contents";
        byte[] container = OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(source)),
            new OfficeCompoundStream("PromptManager", new byte[16]),
            new OfficeCompoundStream(invalidChildName ? rootName : "Subdocument 1/Contents", DefinitionStream(child)),
            new OfficeCompoundStream("Subdocument 1/PromptManager", new byte[16]),
            .. (includeChildPicture ? new[] { new OfficeCompoundStream("Subdocument 1/Embedding 1/CONTENTS", EmbeddedBitmap()) } : [])
        ]);
        if (invalidChildName) {
            int nameOffset = container.AsSpan().IndexOf(Encoding.Unicode.GetBytes(rootName));
            Assert.True(nameOffset >= 0);
            container[nameOffset + rootName.IndexOf('_') * sizeof(char)] = (byte)'/';
        }
        return (new MemoryStream(container), source.Length + child.Length);
    }

    [Fact]
    public void ChildDefinitionCompilesWithItsBoundAliasAndMakesTheCanonicalParameterAvailableToFormulas() {
        var expression = Calculated("Bound caption", "Switch({?DisplayLocale}=9,'DE',True,'EN')", CrystalSavedFieldType.String,
            false, false, [Reference("?DisplayLocale", 5, 1)]);
        byte[] source = DeclarativeDefinition(additionalParameter: LanguageParameter("DisplayLocale", 21, storedName: "ParentLocale"),
            extraFormulas: expression);
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var invocation = new CrystalSubreportInvocation(new ReportSubreportSite(ReportBandKind.ReportFooter, "Footer", 2, "Child"),
            1, "Child", [NumericLink(0, "LanguageCode", "LanguageCode"), NumericLink(21, "ParentLocale", "DisplayLocale")]);
        var program = CrystalReportProgram.Read(source, fields, 16, limits, default, invocation);
        var scope = ReportScope.Root(new Dictionary<string, DataTable>(), CultureInfo.InvariantCulture, 1000,
            parameters: new Dictionary<string, object> { ["LanguageCode"] = 3d, ["DisplayLocale"] = 9d });

        Assert.Equal("DE", program.ComputedFields[7].Expression!.Evaluate(scope, default));
        Assert.Equal("DisplayLocale", program.Parameters[1].Name);
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() =>
            CrystalReportProgram.Read(source, fields, 16, limits, default)).Code);
        var mismatched = invocation with { Links = [invocation.Links[0], NumericLink(21, "Other", "DisplayLocale")] };
        Assert.Contains("parameter alias", Assert.Throws<ReportException>(() =>
            CrystalReportProgram.Read(source, fields, 16, limits, default, mismatched)).Message);

        static CrystalSubreportLink NumericLink(int id, string source, string parameter) => new(
            CrystalLinkSourceKind.Parameter, "?" + source, 0, source, CrystalSavedFieldType.Number, id, parameter, CrystalSavedFieldType.Number);
    }

    [Fact]
    public void EmbeddedChildLoadsItsOwnPromptsAndBindsTheLinkedInputColumns() {
        byte[] parent = [
            .. LinkedNumberField("Register"), .. LanguageParameter("Language", 6),
            .. FooterVisibilityFormula("Register", 0), .. LinkedFooterSection("RegisterTotals", 1, 0, 0)
        ];
        byte[] child = [.. Record(0x0064, Word(12), new byte[5], Name("Register")),
            .. DeclarativeDefinition(languageAlias: "Language")];
        using var report = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(parent)),
            new OfficeCompoundStream("PromptManager", new byte[3]),
            new OfficeCompoundStream("Subdocument 1/Contents", DefinitionStream(child)),
            new OfficeCompoundStream("Subdocument 1/PromptManager", new byte[16])
        ]));

        var definition = CrystalReportImport.LoadLinkedChildReport(report, [], 1, 240);
        using var rows = new DataTable();
        rows.Columns.Add("Code", typeof(short));
        rows.Columns.Add("Label", typeof(string));
        rows.Rows.Add((short)-7, "Register entry");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 9);
        var result = definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run();

        var record = Assert.Single(result.Tables.Single().Rows.Cast<DataRow>());
        Assert.Equal((short)-7, Assert.IsType<short>(record["Items.Code"]));
        Assert.Equal("Register entry", record["Items.Label"]);
        Assert.Equal("LanguageCode", Assert.Single(definition.Parameters).Name);
    }

    private static byte[] DefinitionStream(byte[] logical) =>
        [0xa4, 0, 0xff, 0xff, 7, 0, 0, 6, 0, 0, 1, 0, 0, 0, .. OfficeZlibCodec.Compress(logical)];

    [Theory]
    [InlineData(",\"suppressSource\":\"{Totals.Register}=0\"", "")]
    [InlineData("\"parentParameter\":\"Language\",\"childParameter\":\"RegisterLanguage\",\"sourceLanguage\":\"Crystal\",\"sourceText\":\"?Language\"",
        "\"parentField\":\"Totals.Register\",\"childParameter\":\"RegisterLanguage\",\"sourceLanguage\":\"Crystal\",\"sourceText\":\"Totals.Register\"")]
    public void FooterExchangeRejectsMissingSuppressionOrALinkOutsideItsParameterScope(string before, string after) {
        string document = ReportLinkedDataSerializer.Write(ReadLinkedFooters("Language"));
        string altered = document.Replace(before, after);
        Assert.NotEqual(document, altered);

        Assert.Equal("REPORT_EXCHANGE_INVALID", Assert.Throws<ReportException>(() =>
            CrystalReportImport.ReadLinkedDataExchange(altered)).Code);
    }

    private static ReportLinkedDataPlan ReadLinkedFooters(string firstAlias, bool additionalRootCommand = false) {
        byte[] report = [
            .. LinkedNumberField("Register"), .. LinkedNumberField("Card"),
            .. LanguageParameter("Language", 6),
            .. (additionalRootCommand ? TextParameter("Resource", 7, command: true, choices: []) : []),
            .. FooterVisibilityFormula("Register", 0), .. FooterVisibilityFormula("Card", 1),
            .. LinkedFooterSection("RegisterTotals", 1, 21, 0), .. LinkedFooterSection("CardTotals", 2, 22, 1)
        ];
        return CrystalSubreportReader.ReadLinkedData(report,
            id => id == 1 ? FooterChild("Register", 21, firstAlias) : FooterChild("Card", 22, "Language"), new OfficeLegacyImportLimits(), default);
    }

    private static byte[] LinkedNumberField(string name) =>
        Record(0x0073, Record(0x0072, Record(0x0071, Name(name), [6])));

    private static byte[] FooterVisibilityFormula(string field, int ordinal, string table = "Totals") => Record(0x0077,
        Record(0x0076, Record(0x0071, Name("Section_Visibility"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(1), Reference(table + "." + field, 0, ordinal), FormulaSource($"{{{table}.{field}}}=0"),
            [6, 22, 0, 1, .. new byte[16]]), new byte[4]);

    private static byte[] FooterChild(string name, int parameterId, string alias) => [
        .. Record(0x0064, Word(12), new byte[5], Name(name)), .. LinkedNumberField("Amount"),
        .. (name == "Card" ? Record(0x0073, Record(0x0072, Record(0x0071, Name("Code"), [2]))) : []),
        .. LanguageParameter(name + "Language", parameterId, storedName: alias)
    ];

    private static byte[] LinkedFooterSection(string name, int childId, int parameterId, int conditionOrdinal,
        string parentParameter = "Language", (int Width, byte Stroke)? placement = null) => [
        .. Record(0x008f, Record(0x008c, Dword(placement.HasValue ? 600 : 240), Word(0), Word(1), Name(name))),
        .. (placement.HasValue ? Record(0x009d) : []),
        .. Record(0x00ff,
            Record(0x00fe, [2, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, .. new byte[8], 255, 255, 255, 255,
                0, 1, .. new byte[9], 1, .. new byte[14]]),
            Reference("@Section_Visibility", 1, conditionOrdinal), FooterUnsetReferences(13)),
        .. LinkedObject(name + "Child", childId, parameterId, Reference("?" + parentParameter, 5, 0), detail: false, placement),
        .. Record(0x0090)
    ];

    private static byte[] LinkedObject(string name, int childId, int parameterId, byte[] source, bool detail,
        (int Width, byte Stroke)? placement = null, byte[]? extraLink = null, bool horizontalRules = false, bool independent = false,
        int left = 600, bool legacyFramed = false, int? selectionField = null, bool onDemand = false) => [
        .. Record(0x00a3, Record(0x009e, Dword(placement?.Width ?? 0), Dword(placement.HasValue ? 240 : 0),
            new byte[8], Name(name), placement.HasValue ? [.. Dword(-1), .. Record(0x0151), .. Record(0x0165),
                .. Name(string.Empty), .. new byte[11], 1, 0, .. (legacyFramed ? [] : Enumerable.Repeat(byte.MaxValue, 8))] : []), Dword(childId),
            [0, 1, 0, onDemand ? (byte)1 : (byte)0, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0]),
        .. Record(0x00be, placement.HasValue ? [.. Word(left), .. Word(60)] : []),
        .. Record(0x00fd, Record(0x00fc, [0, 1, 1, 6, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0,
            1, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 6, .. new byte[detail ? 8 : 6]],
            selectionField.HasValue ? [.. Word(1), .. Dword(1), .. Name("Fit to box")] : []), FooterUnsetReferences(legacyFramed ? 11 : 14)),
        .. Record(0x00ed, Record(0x00ec, placement.HasValue ? [.. (legacyFramed || selectionField.HasValue ? [1, 1, 1, 1] :
            new byte[] { placement.Value.Stroke, 0, (byte)(horizontalRules ? 1 : 0), (byte)(horizontalRules ? 1 : 0) }),
            .. new byte[6], .. Dword(horizontalRules ? 0xc0c0c0 : 0), .. Dword(-1),
            0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0] : []), FooterUnsetReferences(11)),
        .. Record(0x0101), .. Record(0x0008), .. Record(0x0102),
        .. Record(0x0104, Record(0x0103, Word(independent ? 0 : extraLink is null ? 1 : 2))),
        .. (independent ? [] : Record(0x0106, Word(parameterId), source,
            selectionField is int ordinal ? [0, 0, 0, .. Word(ordinal)] : Word(1))), .. extraLink ?? [],
        .. Record(0x0105), .. Record(0x00a4)
    ];

    private static byte[] FooterUnsetReferences(int count) =>
        Enumerable.Range(0, count).SelectMany(_ => Reference(string.Empty, 0, 0xffff)).ToArray();
}
