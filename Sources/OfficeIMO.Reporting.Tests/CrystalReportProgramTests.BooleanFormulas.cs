using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData("=", 13, 17)]
    [InlineData("<>", 17, 13)]
    public void NativeBooleanFormulaControlsVisibilityInPdfAndRdl(string operation, int shown, int hidden) {
        using var source = BooleanReport(operation);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        var plan = definition.Compile(ReportOutputs.Pdf);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.DueDate", typeof(DateTime));
        rows.Columns.Add("Items.DisplayDate", typeof(DateTime));
        rows.Rows.Add((short)7, "Marker", new DateTime(2026, 12, 4), new DateTime(2026, 12, 8));
        var options = new ReportData { Tables = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 9);
        options.Parameters.Set("ObjectId@", shown);

        var visible = plan.Prepare(options).Run();
        options.Parameters.Set("ObjectId@", hidden);
        var suppressed = plan.Prepare(options).Run();

        Assert.Equal("12/8/2026", Assert.Single(Assert.Single(visible.Pages).Items.OfType<PlacedReportText>()).Value);
        Assert.Empty(Assert.Single(suppressed.Pages).Items);
        using var pdf = new MemoryStream();
        visible.SaveAsPdf(pdf);
        pdf.Position = 0;
        using var rendered = PdfDocument.Load(pdf);
        Assert.Contains("12/8/2026", rendered.ExtractText());

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        var xml = XDocument.Load(rdl);
        var ns = xml.Root!.Name.Namespace;
        var parameter = Assert.Single(xml.Descendants(ns + "ReportParameter"), item =>
            (string?)item.Attribute("Name") == "ObjectId_");
        Assert.Equal("Float", (string?)parameter.Element(ns + "DataType"));
        var expression = Assert.Single(xml.Descendants(ns + "Textbox")).Element(ns + "Visibility")?.Element(ns + "Hidden");
        Assert.Equal($"=If((CDbl(Parameters!ObjectId_.Value) {operation} CDbl(13)) = False, True, False)", expression?.Value);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_BINDING");
    }

    [Theory]
    [InlineData("{?ObjectId@} + 13", false, "unexpected operand")]
    [InlineData("{?ObjectId@} = 13", true, "Declarative formula attributes")]
    public void NativeBooleanRejectsNumericResultsOrUnknownAttributes(string expression, bool badFlags, string reason) {
        using var source = BooleanReport("=", result: expression, badFlags: badFlags);
        var error = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(source, [], useSavedData: false, 360));

        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.StartsWith("IsInvoice", error.Location);
        Assert.Contains(reason, error.Message);
    }

    [Fact]
    public void NativeBooleanDisplayStillDiagnosesTheUnqualifiedTextStyle() {
        using var source = BooleanReport("=", showBooleanField: true);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);

        Assert.Equal(ReportOutputs.ExcelData, definition.Compile(ReportOutputs.ExcelData).Outputs);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Contains("Native Boolean field display", failure.Message);
    }

    [Theory]
    [InlineData(true, "Yes", 0xff0000)]
    [InlineData(false, "No", 0x008000)]
    public void ConditionsReadTheYesOrNoValueAndNotItsPrintedWord(bool value, string word, int color) {
        var conditions = new ReportTextConditions(null,
            new CrystalStaticExpression("Color", scope => scope.CurrentFieldValue is true ? 0xff0000 : 0x008000), false);
        var text = new ReportTextItem(new ReportRectangle(0, 0, 80, 14), [new CrystalStaticExpression("Ready", _ => value)], 9,
            conditions: conditions) { BooleanText = ("Yes", "No") };
        var report = new ReportDocument(ReportDocument.CrystalPositionedProfile, [new ReportDataset("Records", new Dictionary<string, string>())],
            [new ReportSection(200, 100, 5, 5, 5, 5, 14, [new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 14), [text])])], CultureInfo.InvariantCulture);
        using var rows = new DataTable();
        var page = Assert.Single(report.Compile(ReportOutputs.Pdf).Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run().Pages);
        var printed = Assert.Single(page.Items.OfType<PlacedReportText>());
        Assert.Equal((word, color), (printed.Value, printed.Appearance.TextRgb));
    }

    [Theory]
    [InlineData("{Items.Code} = 7", true, "12/8/2026")]
    [InlineData("not IsNull({Items.Code})", false, "12/9/2026,12/8/2026")]
    public void NativeFieldBooleanBindsTheQualifiedRowFieldInPdfAndRdl(string predicate, bool includeReference, string visible) {
        using var source = FieldBooleanReport(predicate, includeReference ? [Reference("Items.Code", 0, 0)] : []);
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.DueDate", typeof(DateTime));
        rows.Columns.Add("Items.DisplayDate", typeof(DateTime));
        rows.Rows.Add(7, "Matches", new DateTime(2026, 12, 4), new DateTime(2026, 12, 8));
        rows.Rows.Add(0, "Different", new DateTime(2026, 12, 5), new DateTime(2026, 12, 9));
        rows.Rows.Add(DBNull.Value, "Missing", new DateTime(2026, 12, 6), new DateTime(2026, 12, 10));
        var options = new ReportData { Tables = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 9);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options).Run();
        Assert.Equal(visible.Split(','), result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Select(text => text.Value));
        Assert.Equal(3, Assert.Single(result.Tables).Rows.Count);

        using var editable = new MemoryStream();
        ReportResultExports.SaveRdl(definition, editable, OfficeLossPolicy.Report);
        var xml = XDocument.Load(editable);
        XNamespace ns = xml.Root!.Name.Namespace;
        var field = Assert.Single(xml.Descendants(ns + "Field"), item => item.Element(ns + "DataField")?.Value == "Items.Code");
        string alias = (string)field.Attribute("Name")!;
        var hidden = Assert.Single(xml.Descendants(ns + "Textbox").SelectMany(item => item.Elements(ns + "Visibility"))
            .Elements(ns + "Hidden")).Value;
        Assert.Contains($"Fields!{alias}.Value", hidden);
        Assert.Contains(includeReference ? "CObj(7R)" : $"IsNothing(Fields!{alias}.Value)", hidden);
    }

    [Theory]
    [InlineData("{Items.Code} = 7", 11, "Declarative formula attributes")]
    [InlineData("True", 14, "Boolean formula field binding")]
    [InlineData("not IsNull({Items.Unbound})", 14, "Unresolved declarative formula name")]
    public void NativeFieldBooleanRejectsAnUnqualifiedFieldMarker(string predicate, int version, string reason) {
        using var source = FieldBooleanReport(predicate, [], version);
        var error = Assert.Throws<ReportException>(() => CrystalReport.LoadReport(source, [], useSavedData: false, 360));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Equal("Matches", error.Location);
        Assert.Contains(reason, error.Message);
    }

    [Theory]
    [InlineData(13, "Invoice")]
    [InlineData(17, "Purchase order")]
    [InlineData(23, "Purchase order")]
    [InlineData(19, "Due date")]
    public void NativeSwitchAcceptsBooleanFormulaPredicates(int objectId, string expected) {
        var objectIdReference = Reference("?ObjectId@", 5, 1);
        byte[] formulas = [
            .. BooleanFormula("IsInvoice", "{?ObjectId@} = 13", objectIdReference),
            .. BooleanFormula("IsPurchaseOrder", "{?ObjectId@} = 17", objectIdReference),
            .. BooleanFormula("IsPurchaseRequest", "{?ObjectId@} = 23", objectIdReference),
            .. Calculated("DueDateCaption", "Switch({@IsInvoice}, 'Invoice', {@IsPurchaseOrder} Or {@IsPurchaseRequest}, 'Purchase order', True, 'Due date')",
                CrystalSavedFieldType.String, hasFormula: true, hasField: false,
                [Reference("@IsInvoice", 1, 7), Reference("@IsPurchaseOrder", 1, 8), Reference("@IsPurchaseRequest", 1, 9)])
        ];
        byte[] content = [.. DeclarativeDefinition(extraFormulas: formulas, additionalParameter: LanguageParameter("ObjectId@", 1, command: true)),
            .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false, displayedDetail: ("@DueDateCaption", 10, false, null))];
        using var source = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(content)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Marker");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 9);
        options.Parameters.Set("ObjectId@", objectId);

        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(expected, Assert.Single(Assert.Single(output.Pages).Items.OfType<PlacedReportText>()).Value);
    }

    private static MemoryStream BooleanReport(string operation, string? result = null, bool badFlags = false, bool showBooleanField = false) {
        byte[] formulas = [.. BooleanFormula("IsInvoice", result ?? "{?ObjectId@}" + operation + "13", Reference("?ObjectId@", 5, 1), badFlags),
            .. BooleanFormula("InvoiceAlias", "{@IsInvoice}", Reference("@IsInvoice", 1, 7)),
            .. PrintCondition("Object_Visibility", 22, "{@InvoiceAlias} = false", [Reference("@InvoiceAlias", 1, 8)])];
        byte[] source = [.. DeclarativeDefinition(extraFormulas: formulas, additionalParameter: LanguageParameter("ObjectId@", 1, command: true),
                extraFields: [.. Field("DueDate", CrystalSavedFieldType.DateTime), .. Field("DisplayDate", CrystalSavedFieldType.DateTime)]),
            .. Sort("Items.DueDate", 2), .. (showBooleanField ? Sort("Items.DisplayDate", 3) : []),
            .. ConditionalDetailLayout(9, -1, displayedField: showBooleanField ? ("@InvoiceAlias", 1, 8) : null)];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(source)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }

    private static MemoryStream FieldBooleanReport(string predicate, byte[][] references, int version = 14) {
        byte[] formulas = [.. FieldBooleanFormula("Matches", predicate, references),
            .. PrintCondition("Object_Visibility", 22, "{@Matches} = false", [Reference("@Matches", 1, 7)], [1, 15])];
        byte[] contents = [.. Record(0x0064, Word(version), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFormulas: formulas,
                extraFields: [.. Field("DueDate", CrystalSavedFieldType.DateTime), .. Field("DisplayDate", CrystalSavedFieldType.DateTime)]),
            .. Sort("Items.Code", 0), .. Sort("Items.DueDate", 2), .. ConditionalDetailLayout(8, -1)];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(contents)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }

    private static byte[] FieldBooleanFormula(string name, string predicate, byte[][] references) {
        byte[] attributes = new byte[19];
        attributes[2] = 1;
        return Record(0x0077, Record(0x0076, Record(0x0071, Name(name), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(references.Length), references.SelectMany(reference => reference).ToArray(), FormulaSource(predicate), [0], attributes), new byte[4]);
    }

    private static byte[] BooleanFormula(string name, string expression, byte[] input, bool invalid = false, bool printPhase = false) {
        var attributes = new byte[19];
        if (invalid) attributes[0] = 1;
        if (printPhase) attributes[2] = attributes[6] = 1;
        return Record(0x0077, Record(0x0076, Record(0x0071, Name(name), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(1), input, FormulaSource(expression), [0], attributes), new byte[4]);
    }
}
