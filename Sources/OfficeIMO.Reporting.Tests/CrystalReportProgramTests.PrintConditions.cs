using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeSubtotalFontColorComparesTheExactTypedValueInItsOwnGroup() {
        var definition = GroupSubtotalWithConditionalFont(GroupField, summaryOrdinal: 0);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add("Accounts.Amount", typeof(decimal));
        rows.Rows.Add("A", 600m);
        rows.Rows.Add("B", 1000m);
        rows.Rows.Add("A", 399.9999m);
        rows.Rows.Add("C", 1000.0001m);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(new ReportData {
            Tables = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US")
        }).Run();

        var subtotals = result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
            .Where(item => item.ScalarValue is decimal).ToArray();
        Assert.Equal(new[] { 999.9999m, 1000m, 1000.0001m }, subtotals.Select(item => Assert.IsType<decimal>(item.ScalarValue)));
        Assert.All(subtotals, item => Assert.Equal("$1,000.00", item.Value));
        Assert.Equal(new int?[] { 0xff0000, 0x000000, 0x000000 }, subtotals.Select(item => item.Appearance.TextRgb));

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        var report = XDocument.Load(rdl);
        XNamespace ns = report.Root!.Name.Namespace;
        string group = Assert.Single(report.Descendants(ns + "Group"), item => item.Element(ns + "GroupExpressions") is not null)
            .Attribute("Name")!.Value;
        var color = Assert.Single(report.Descendants(ns + "Color"), item => item.Value.StartsWith("=", StringComparison.Ordinal));
        Assert.Contains($"Sum(CDec(Fields!Accounts_Amount.Value), \"{group}\")", color.Value);
        Assert.Contains("< CDec(1000)", color.Value);
        Assert.EndsWith("\"#FF0000\", \"#000000\")", color.Value);
    }

    [Theory]
    [InlineData("Accounts.OtherRegion", 0, "group field")]
    [InlineData(GroupField, 1, "grouped Currency summary")]
    public void NativeSubtotalFontColorRejectsUnresolvedGrouping(string groupField, int summaryOrdinal, string reason) {
        var definition = GroupSubtotalWithConditionalFont(groupField, summaryOrdinal);
        Assert.NotNull(definition.PrintDiagnostic);
        Assert.Contains(reason, definition.PrintDiagnostic!.Message);
    }

    [Fact]
    public void BasicFontColorUsesTheUnroundedSubtotalAndItsOwnDefault() {
        var rule = PrintCondition("Font_Color", 1,
            "If CurrentFieldValue = 1000 Then\nFormula = RGB(33,34,35)\nElse\nFormula = DefaultAttribute\nEnd If", [], 14);
        var report = GroupSubtotalWithConditionalFont(GroupField, 0, rule);
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add("A", 999.9999m);
        rows.Rows.Add("B", 1000m);
        rows.Rows.Add("C", 1000.0001m);
        var result = report.Compile(ReportOutputs.Pdf).Prepare(new ReportData {
            Tables = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US")
        }).Run();
        var values = result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>()
            .Where(item => item.ScalarValue is decimal).ToArray();
        Assert.Equal(new int?[] { 0, 0x212223, 0 }, values.Select(item => item.Appearance.TextRgb));
        Assert.All(values, item => Assert.Equal("$1,000.00", item.Value));
    }

    [Theory]
    [InlineData(false, "Local NumberVar n := CurrentFieldValue; If n < 0 Then n := -n Else n := n; If n > 1 Then crRed Else crGreen")]
    [InlineData(true, "Dim n As Number\nn = CurrentFieldValue\nIf n < 0 Then\nn = -n\nElse\nn = n\nEnd If\nIf n > 1 Then\nFormula = crRed\nElse\nFormula = crGreen\nEnd If")]
    [InlineData(true, "Dim cutoff As Number\nIf Abs(CurrentFieldValue) > cutoff Then\nFormula = crRed\nElse\nFormula = crGreen\nEnd If")]
    [InlineData(true, "Dim n As Number\nDim shade As Number\nn = Abs(CurrentFieldValue)\nIf n > 1 Then\nshade = crRed\nElse\nshade = crGreen\nEnd If\nFormula = shade")]
    public void EditableFontColorCapturesEachNumberBeforeItsNextAssignment(bool basic, string source) {
        const CrystalSavedFieldType type = CrystalSavedFieldType.Number;
        var rule = PrintCondition("Font_Color", 1, source, [], basic ? [14] : []);
        var report = ReadNativeNumericField(type, NativeNumberFormat(type), fontColor: rule);
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add(-2d);
        rows.Rows.Add(0d);
        rows.Rows.Add(DBNull.Value);
        rows.Rows.Add(3d);
        var result = report.Compile(ReportOutputs.Pdf).Prepare(new ReportData {
            Tables = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US")
        }).Run();
        var values = result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>();
        Assert.Equal(new int?[] { 0xff0000, 0x008000, 0, 0xff0000 }, values.Select(item => item.Appearance.TextRgb));

        using var output = new MemoryStream();
        ReportResultExports.SaveRdl(report, output, OfficeLossPolicy.Report);
        var document = XDocument.Load(output);
        var colors = document.Descendants(document.Root!.Name.Namespace + "Color");
        var expression = Assert.Single(colors, element => element.Value.StartsWith("=", StringComparison.Ordinal)).Value;
        Assert.Single(expression.Split(["Fields!Items_Amount.Value"], StringSplitOptions.None).Skip(1));
        Assert.Contains("#000000", expression);
        Assert.Contains("#FF0000", expression);
        Assert.Contains("#008000", expression);
    }

    private static ReportDocument GroupSubtotalWithConditionalFont(string groupField, int summaryOrdinal, byte[]? rule = null) {
        const string measure = "Accounts.Amount";
        const string summary = "Sum of " + measure;
        const int fontSlot = 6;
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] field = [
            .. Record(0x009f, NativeTextGeometry(2500, 300), Reference(summary, 2, 0), new byte[6], Word(0), [2]),
            .. NativeTextProperties(true, unset, left: 0, top: 0),
            .. Record(0x0101, Record(0x0100, Dword(0)), Reference("@Font_Color", 1, fontSlot), UnsetTextReferences(5)),
            .. Record(0x0008, Name("Arial"), new byte[11], Word(400), Dword(200)), .. Record(0x0102),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset),
            .. Record(0x00f9, Record(0x00f8, Word(0), [3], Word(1), Word(1), Word(2), [9, 2], Word(0), [0],
                Name(","), Name("."), Name("$"), new byte[6], Name("<Default Format>")), UnsetTextReferences(14)),
            .. Record(0x00f9), .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb), .. Record(0x00eb), .. Record(0x00a0)
        ];
        return ReadGroupCaption(inHeader: true, footerObject: field, extraProgram: [
            .. Field("Amount", CrystalSavedFieldType.Currency),
            .. CurrencySummary(measure, 1, inGroup: true), .. CurrencySummary(measure, 1, inGroup: false),
            .. rule ?? PrintCondition("Font_Color", 1, $"If Sum ({{{measure}}}, {{{groupField}}}) < 1000 Then crRed Else crBlack",
                [Reference(summary, 2, summaryOrdinal)], 1, 3)
        ]);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RdlFooterVisibilityRetainsDateConditionsInBooleanAliases(bool calendarDay) {
        var type = calendarDay ? CrystalSavedFieldType.Date : CrystalSavedFieldType.DateTime;
        byte[] dateMatch = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("SameTime"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(2), Reference("Items.Start", 0, 2), Reference("Items.End", 0, 3),
            FormulaSource("{Items.Start} = {Items.End}"), [0], new byte[19]), new byte[4]);
        byte[] source = [.. DeclarativeDefinition(extraFields: [.. Field("Start", type),
                .. Field("End", type)], extraFormulas: [.. dateMatch,
                .. TextFormula("ClosingCaption", "'Closing'", "Closing".Length),
                .. PrintCondition("Object_Visibility", 22, "{@SameTime} = True", [Reference("@SameTime", 1, 7)], 1, 9)]),
            .. RecordScopedPageLayout(includePageHeader: false, pageHeight: 2800,
                reportFooterObject: DiscountVisibilityField("@ClosingCaption", 8, 9, numeric: false, left: 0))];
        using var native = BlankSectionReport(source);
        var (definition, _) = CrystalReport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Start", typeof(DateTime));
        rows.Columns.Add("Items.End", typeof(DateTime));
        var timestamp = new DateTime(2026, 8, 15, 11, 30, 0);
        rows.Rows.Add((short)1, "Detail", timestamp, timestamp);
        var options = new ReportData { Tables = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 9d);
        var plan = definition.Compile(ReportOutputs.Pdf);
        Assert.Equal(new[] { "Detail" }, ReadTexts());
        rows.Rows[0]["Items.End"] = timestamp.AddMinutes(1);
        Assert.Equal(calendarDay ? new[] { "Detail" } : new[] { "Detail", "Closing" }, ReadTexts());
        rows.Rows[0]["Items.End"] = timestamp.AddDays(1);
        Assert.Equal(new[] { "Detail", "Closing" }, ReadTexts());

        using var output = new MemoryStream();
        ReportResultExports.SaveRdl(definition, output, OfficeLossPolicy.Report);
        var report = XDocument.Load(output);
        XNamespace ns = report.Root!.Name.Namespace;
        var footer = report.Descendants(ns + "Tablix").Last();
        var caption = Assert.Single(footer.Descendants(ns + "Textbox"));
        string hidden = caption.Element(ns + "Visibility")!.Element(ns + "Hidden")!.Value;
        Assert.Contains("CDate(", hidden);
        Assert.Equal(calendarDay, hidden.Contains(".Date"));
        Assert.Contains("Last(Fields!Items_Start.Value,", hidden);
        Assert.Contains("Last(Fields!Items_End.Value,", hidden);

        IEnumerable<string> ReadTexts() => plan.Prepare(options).Run().Pages.SelectMany(page => page.Items.OfType<PlacedReportText>())
            .Select(item => item.Value);
    }

    [Theory]
    [InlineData(0, 0xff0000, 0x0000ff, "Arial")]
    [InlineData(1, unchecked((int)0xff1f3a5f), 0x5f3a1f, "Tahoma")]
    [InlineData(10, 0xff0000, 0x0000ff, "Arial")]
    public void AttachedCrystalConditionsPreserveVisibilityAndColorInRenderingAndRdl(
        int characterCode, int colorRef, int fallbackColor, string fontName) {
        string code = characterCode.ToString(CultureInfo.InvariantCulture);
        string condition = characterCode == 0 ? "'hide'" : $"Chr({code})";
        string hiddenLabel = characterCode == 0 ? "hide" : ((char)characterCode).ToString();
        string exportedOperand = characterCode == 0 ? "\"hide\"" : $"ChrW({code})";
        byte[] fields = [.. Field("DueDate", CrystalSavedFieldType.DateTime), .. Field("DisplayDate", CrystalSavedFieldType.DateTime)];
        byte[] color = PrintCondition("Font_Color", 1, "If {Items.DueDate} < {?Cutoff} Then crRed Else crGreen",
            [Reference("Items.DueDate", 0, 2), Reference("?Cutoff", 5, 1)], 1);
        byte[] formulas = [
            .. PrintCondition("Object_Visibility", 22, "{Items.Label} = " + condition, [Reference("Items.Label", 0, 1)], 1, 9),
            .. color
        ];
        var limits = new LegacyImportLimits();
        byte[] layout = ConditionalDetailLayout(7, 8, colorRef, fontName);
        byte[] source = [.. DeclarativeDefinition(extraFormulas: formulas, additionalParameter: DateParameter("Cutoff", 1),
            codeType: CrystalSavedFieldType.Number, extraFields: fields), .. layout];
        var nativeFields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var compiled = CrystalReportProgram.Read(source, nativeFields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, nativeFields, compiled, null!, 360, limits, default);
        using var rows = new DataTable();
        foreach (var field in compiled.Dataset.FieldTypes!) rows.Columns.Add(field.Key, field.Value);
        var cutoff = new DateTime(2026, 12, 4);
        rows.Rows.Add(1, "late", cutoff.AddDays(-1).AddHours(23), cutoff.AddDays(1));
        rows.Rows.Add(2, hiddenLabel, cutoff.AddDays(-1), cutoff.AddDays(2));
        rows.Rows.Add(3, "Hide", cutoff, cutoff.AddDays(3));
        rows.Rows.Add(4, "no due date", DBNull.Value, cutoff.AddDays(4));
        rows.Rows.Add(5, DBNull.Value, cutoff, cutoff.AddDays(5));
        var options = new ReportData();
        options.Tables["Records"] = rows;
        options.Parameters.Set("LanguageCode", 11d);
        options.Parameters.Set("Cutoff", cutoff.AddHours(17));

        var report = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive).Prepare(options).Run();
        var texts = Assert.Single(report.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { "12/5/2026", "12/7/2026", "12/8/2026" }, texts.Select(text => text.Value));
        Assert.Equal(new int?[] { 0xff0000, 0x008000, fallbackColor }, texts.Select(text => text.Appearance.TextRgb));
        Assert.All(texts, text => Assert.Equal(fontName, text.Appearance.FontFamily));
        Assert.Equal(50d, texts[1].Rectangle.Top - texts[0].Rectangle.Top);
        using var html = new MemoryStream();
        report.SaveAsFlowHtml(html);
        html.Position = 0;
        var body = XDocument.Load(html).Root!.Element("body")!;
        Assert.DoesNotContain("12/6/2026", body.Value);
        string fallbackHex = "#" + fallbackColor.ToString("X6", CultureInfo.InvariantCulture);
        foreach ((string text, string rgb) in new[] { ("12/5/2026", "#FF0000"), ("12/7/2026", "#008000"), ("12/8/2026", fallbackHex) }) {
            Assert.Contains(body.Descendants(), element => !element.HasElements && element.Value == text
                && ((string?)element.Attribute("style"))?.IndexOf("color:" + rgb, StringComparison.Ordinal) >= 0);
        }

        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_TEXT_LENGTH" &&
            diagnostic.LossKind == OfficeConversionLossKind.Omission);
        XNamespace rdlNs = "http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition";
        var generated = XDocument.Load(rdl);
        var box = Assert.Single(generated.Descendants(rdlNs + "Textbox"));
        Assert.Equal($"=If(IsNothing(Fields!Items_Label.Value), True, If(System.String.CompareOrdinal(CStr(Fields!Items_Label.Value), CStr({exportedOperand})) = 0, True, False))",
            box.Element(rdlNs + "Visibility")?.Element(rdlNs + "Hidden")?.Value);
        Assert.Equal($"=If(IsNothing(Fields!Items_DueDate.Value), \"{fallbackHex}\", If(CDate(Fields!Items_DueDate.Value) < CDate(CDate(Parameters!Cutoff.Value).Date), \"#FF0000\", \"#008000\"))",
            Assert.Single(box.Descendants(rdlNs + "Color")).Value);
        Assert.Equal(fontName, Assert.Single(box.Descendants(rdlNs + "FontFamily")).Value);
        var fixedSlot = box.Parent!.Parent!;
        Assert.Equal(rdlNs + "Rectangle", fixedSlot.Name);
        Assert.Equal("20pt", fixedSlot.Element(rdlNs + "Height")?.Value);
        Assert.Null(fixedSlot.Element(rdlNs + "Visibility"));

        var invalid = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(ConditionalDetailLayout(8, 7),
            nativeFields, compiled, null!, 360, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", invalid.Code);
        Assert.Contains("conditional print property attachment", invalid.Message);

        byte[] mixedVisibility = PrintCondition("Object_Visibility", 22, "{Items.DueDate} = {?Cutoff}",
            [Reference("Items.DueDate", 0, 2), Reference("?Cutoff", 5, 1)], 1);
        byte[] invalidSource = [.. DeclarativeDefinition(extraFormulas: [.. mixedVisibility, .. color],
            additionalParameter: DateParameter("Cutoff", 1), extraFields: fields), .. layout];
        var invalidProgram = CrystalReportProgram.Read(invalidSource, nativeFields, 16, limits, default);
        var mixedTypes = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(layout, nativeFields, invalidProgram, null!, 360, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", mixedTypes.Code);
        Assert.Contains("different types", mixedTypes.Message);
    }

    private static byte[] PrintCondition(string name, byte selector, string source, byte[][] references, params int[] setAttributes) {
        var flags = new byte[18];
        foreach (int index in setAttributes) flags[index] = 1;
        byte[] type = selector == 22 ? [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2] : [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8];
        return Record(0x0077, Record(0x0076, Record(0x0071, Name(name), type), Word(references.Length),
            references.SelectMany(reference => reference).ToArray(), FormulaSource(source), [6, selector], flags), new byte[4]);
    }

    private static byte[] ConditionalDetailLayout(int suppressionSlot, int colorSlot, int colorRef = 0xff0000, string fontName = "Arial",
        int sectionColorSlot = -1, int sectionColorRef = -1, int pageHeight = 12000,
        (string Name, byte Pool, int Ordinal)? displayedField = null, byte[]? dateStyle = null, byte dateTimeOrder = 2,
        byte[]? timeStyle = null, bool compactSection = false, byte[]? detailObject = null) {
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] Unset(int count) => Enumerable.Range(0, count).SelectMany(_ => unset).ToArray();
        byte[] SectionFormat(bool detail = false) => Record(0x00ff,
            Record(0x00fe, [4], Word(0), Word(0), Word(1), Word(1), new byte[14], Dword(detail ? sectionColorRef : -1),
                compactSection ? [0, 1, .. new byte[6], .. Name(string.Empty), .. new byte[6]]
                    : [.. new byte[8], .. Name(string.Empty), .. new byte[7], .. Dword(0)]),
            detail && sectionColorSlot >= 0
                ? [.. Unset(9), .. Reference("@Section_Back_Color", 1, sectionColorSlot), .. Unset(compactSection ? 2 : 4)]
                : Unset(compactSection ? 12 : 14));
        byte[] Geometry() => Record(0x009e, Dword(5000), Dword(400), new byte[8], Name(string.Empty), Dword(-1),
            Record(0x0151), Record(0x0165), Name(string.Empty));
        var (fieldName, pool, ordinal) = displayedField ?? ("Items.DisplayDate", (byte)0, 3);
        byte[] field = [
            .. Record(0x009f, Geometry(), Reference(fieldName, pool, ordinal), new byte[6], Word(ordinal), [pool]),
            .. Record(0x00be, Word(0), Word(0)),
            .. Record(0x00fd, Record(0x00fc, Word(suppressionSlot >= 0 ? 0 : 1), [1, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty)), suppressionSlot >= 0 ? Reference("@Object_Visibility", 1, suppressionSlot) : unset, Unset(13)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1),
                [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), Unset(11)),
            .. Record(0x0101, Record(0x0100, Dword(colorRef)), colorSlot >= 0 ? Reference("@Font_Color", 1, colorSlot) : unset, Unset(5)),
            .. Record(0x0008, Name(fontName), new byte[11], Word(400), Dword(200)),
            .. Record(0x0102), .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef),
            .. Record(0x00f3, Record(0x00f2, dateStyle ?? [1, 1, 1, 1, 2, 1, 2, 1, 0, 0, 0, 1, 0, 0, 0, 0, 2, 45, 0,
                0, 0, 0, 2, 45, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0]), Unset(15)),
            .. (timeStyle is null ? Record(0x00f7) : Record(0x00f7, Record(0x00f6, timeStyle), Unset(9))),
            .. Record(0x00f5, Record(0x00f4, [dateTimeOrder, 0, 0, 0, 3, 32, 32, 0]), Unset(2)),
            .. Record(0x00fb), .. Record(0x00eb), .. Record(0x00a0)
        ];
        return [
            .. Record(0x0066, new byte[3], Dword(360), Dword(360), Dword(360), Dword(360)),
            .. Record(0x018e, Dword(9000), Dword(pageHeight), Unset(4), Word(1)),
            .. Record(0x0086), .. Record(0x009b, [4], Word(0)),
            .. Record(0x008a, Dword(0), Word(1)), .. Record(0x009c), .. SectionFormat(),
            .. Record(0x0095, Record(0x008c, Dword(500), Word(0), Word(1))), .. Record(0x009d), .. SectionFormat(true),
            .. detailObject ?? field, .. Record(0x0096), .. Record(0x008b),
            .. Record(0x008a, Dword(0), Word(0)), .. Record(0x009c), .. SectionFormat(), .. Record(0x008b), .. Record(0x0087)
        ];
    }
}
