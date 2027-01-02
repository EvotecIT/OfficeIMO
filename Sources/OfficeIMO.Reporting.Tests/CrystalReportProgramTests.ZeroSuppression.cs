using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData((byte)CrystalSavedFieldType.Int16, false, "CShort(0)")]
    [InlineData((byte)CrystalSavedFieldType.Int32, true, "0I")]
    [InlineData((byte)CrystalSavedFieldType.Number, false, "0R")]
    [InlineData((byte)CrystalSavedFieldType.Currency, true, "0D")]
    [InlineData((byte)CrystalSavedFieldType.Currency, false, "0D", "Formula = 0 = CurrentFieldValue", true)]
    [InlineData((byte)CrystalSavedFieldType.Int16, true, "CShort(0)", "(CurrentFieldValue = 0.000)")]
    public void NativeZeroSuppressionExportsTypedValuesAndPreservesTheNullFallback(
        byte nativeType, bool hiddenByDefault, string rdlZero, string expression = "CurrentFieldValue = 0", bool basic = false) {
        var type = (CrystalSavedFieldType)nativeType;
        var definition = ReadNativeZeroSuppression(type, hiddenByDefault, expression: expression, basic: basic);
        Type clrType = definition.Datasets.Single().FieldTypes!["Items.Amount"];
        using var rows = new DataTable();
        rows.Columns.Add("Items.Amount", clrType);
        object negative = Convert.ChangeType(-2, clrType, CultureInfo.InvariantCulture);
        object positive = type switch {
            CrystalSavedFieldType.Currency => (object)0.0000000000000000000000000001m,
            CrystalSavedFieldType.Number => 1e-90d,
            _ => Convert.ChangeType(1, clrType, CultureInfo.InvariantCulture)
        };
        rows.Rows.Add(Convert.ChangeType(0, clrType, CultureInfo.InvariantCulture));
        rows.Rows.Add(negative);
        rows.Rows.Add(positive);
        rows.Rows.Add(DBNull.Value);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        var visible = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        var expected = hiddenByDefault ? new object?[] { negative, positive } : [negative, positive, null];
        Assert.Equal(expected, visible.Select(text => text.ScalarValue));
        Assert.Equal(new[] { 43d, 68d, 93d }.Take(expected.Length), visible.Select(text => text.Rectangle.Top));

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        XNamespace ns = "http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition";
        XNamespace designer = "http://schemas.microsoft.com/SQLServer/reporting/reportdesigner";
        var report = XDocument.Load(rdl);
        var binding = Assert.Single(report.Descendants(ns + "Field"));
        Assert.Equal(clrType.FullName, binding.Element(designer + "TypeName")?.Value);
        var box = Assert.Single(report.Descendants(ns + "Textbox"));
        string alias = (string)binding.Attribute("Name")!;
        string boundValue = $"CObj(Fields!{alias}.Value)";
        string expectedValue = hiddenByDefault ? $"If({boundValue}, CObj({rdlZero}))" : boundValue;
        Assert.Equal($"=System.Object.Equals({expectedValue}, CObj({rdlZero}))",
            box.Element(ns + "Visibility")?.Element(ns + "Hidden")?.Value);
        var slot = box.Parent!.Parent!;
        Assert.Equal(ns + "Rectangle", slot.Name);
        Assert.Equal("12.5pt", slot.Element(ns + "Height")?.Value);
        Assert.Null(slot.Element(ns + "Visibility"));
        var reservation = Assert.Single(slot.Element(ns + "ReportItems")!.Elements(ns + "Rectangle"));
        Assert.Equal("true", reservation.Element(ns + "Visibility")?.Element(ns + "Hidden")?.Value);
        Assert.Equal("NoOutput", reservation.Element(ns + "DataElementOutput")?.Value);
        Assert.Equal("12.5pt", reservation.Element(ns + "Height")?.Value);
    }

    [Theory]
    [InlineData("CurrentFieldValue + 2 < 2", false)]
    [InlineData("Dim amount As Number\namount = CurrentFieldValue\nFormula = amount < 0", true)]
    public void CurrentFieldVisibilityEvaluatesIntegerExpressionsAndFallsBackOnNull(string expression, bool basic) {
        var report = ReadNativeZeroSuppression(CrystalSavedFieldType.Int32, hiddenByDefault: true,
            expression: expression, basic: basic);
        using var rows = report.CreateDataTable("Records");
        foreach (object value in new object[] { -1, 0, 3, DBNull.Value }) rows.Rows.Add(value);

        var result = report.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData, OfficeLossPolicy.Fail)
            .Prepare(new ReportData(rows)).Run();
        var visible = Assert.Single(result.Pages).Items.OfType<PlacedReportText>();
        Assert.Equal(new[] { 0, 3 }, visible.Select(item => Assert.IsType<int>(item.ScalarValue)));
        Assert.Equal(4, Assert.Single(result.Tables).Rows.Count);
    }

    [Theory]
    [InlineData("CurrentFieldValue < CCur(0.0002)", false)]
    [InlineData("Dim amount As Currency\namount = CurrentFieldValue\nFormula = amount < CCur(0.0002)", true)]
    public void VisibilityUsesTheCurrencyAmountBeforeDisplayRounding(string expression, bool basic) {
        var report = ReadNativeZeroSuppression(CrystalSavedFieldType.Currency, hiddenByDefault: true,
            expression: expression, basic: basic);
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add(0.0001m);
        rows.Rows.Add(0.0002m);
        rows.Rows.Add(DBNull.Value);

        var result = report.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData, OfficeLossPolicy.Fail)
            .Prepare(new ReportData(rows)).Run();
        var visible = Assert.Single(Assert.Single(result.Pages).Items.OfType<PlacedReportText>());
        Assert.Equal(0.0002m, Assert.IsType<decimal>(visible.ScalarValue));
        var stored = Assert.Single(result.Tables).Rows;
        Assert.Equal(3, stored.Count);
        Assert.Equal(0.0001m, Assert.IsType<decimal>(stored[0][0]));
    }

    [Fact]
    public void EditableVisibilityKeepsTheRoundedThresholdAndTheFieldInDecimal() {
        var report = ReadNativeZeroSuppression(CrystalSavedFieldType.Currency, hiddenByDefault: true,
            expression: "Formula = CurrentFieldValue < 0.00015", basic: true);
        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        var field = Assert.Single(document.Descendants(ns + "Field"));
        var box = Assert.Single(document.Descendants(ns + "Textbox"));
        string hidden = box.Element(ns + "Visibility")!.Element(ns + "Hidden")!.Value;
        Assert.Contains($"Fields!{field.Attribute("Name")!.Value}.Value", hidden, StringComparison.Ordinal);
        Assert.Contains("0.0002D", hidden, StringComparison.Ordinal);
        Assert.DoesNotContain("CDbl(", hidden, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void IntegerSummaryVisibilityTestsTheExactTotalBeforePrinting() {
        var rule = PrintCondition("Object_Visibility", 22, "CurrentFieldValue <= 0", []);
        using var native = BlankSectionReport([
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, extraFormulas: rule),
            .. NativeRecordSummary(0, "Items.Code", 0, (byte)CrystalSavedFieldType.Int32, 8, 0),
            .. RecordScopedPageLayout(includeReportHeader: false, includePageHeader: false, footerName: "Sum of Items.Code",
                footerPool: 2, footerIndex: 0, numericFurniture: true, pageHeight: 8100,
                footerConditions: [.. Reference("@Object_Visibility", 1, 7), .. UnsetTextReferences(13)])
        ]);
        var report = CrystalReport.Load(native);
        var plan = report.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData, OfficeLossPolicy.Fail);

        Assert.Empty(Totals(1, -1));
        Assert.Equal(2147483648m, Assert.Single(Totals(int.MaxValue, 1)));

        decimal[] Totals(int first, int second) {
            using var rows = report.CreateDataTable("Records");
            rows.Rows.Add(first, "A");
            rows.Rows.Add(second, "B");
            var data = new ReportData(rows);
            data.Parameters.Set("LanguageCode", 11d);
            var result = plan.Prepare(data).Run();
            Assert.Equal(2, Assert.Single(result.Tables).Rows.Count);
            return Assert.Single(result.Pages).Items.OfType<PlacedReportText>()
                .Select(text => text.ScalarValue).OfType<decimal>().ToArray();
        }
    }

    [Fact]
    public void VisibilityUsesLiteralTextBeginningWithEqualsInNativeAndEditableOutput() {
        var label = Calculated("ConstantLabel", "'=1'", CrystalSavedFieldType.String, false, false, [], textBytes: 6);
        var rule = PrintCondition("Object_Visibility", 22, "CurrentFieldValue = '=1'", []);
        byte[] properties = [.. Reference("@Object_Visibility", 1, 8), .. UnsetTextReferences(13)];
        using var native = BlankSectionReport([
            .. DeclarativeDefinition(extraFormulas: [.. label, .. rule]),
            .. RecordScopedPageLayout(includeReportHeader: false, includePageHeader: false, includeReportFooter: false,
                displayedDetail: ("@ConstantLabel", 7, false, properties))
        ]);
        var report = CrystalReport.Load(native);
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add((short)1, "A");
        var data = new ReportData(rows);
        data.Parameters.Set("LanguageCode", 11d);
        var result = report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Fail).Prepare(data).Run();
        Assert.Empty(result.Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()));

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        var document = XDocument.Load(rdl);
        var ns = document.Root!.Name.Namespace;
        var box = Assert.Single(document.Descendants(ns + "Textbox"));
        var rawValue = Assert.Single(box.Descendants(ns + "Value"));
        Assert.Equal("Constant", (string?)rawValue.Attribute("EvaluationMode"));
        Assert.Equal("=1", rawValue.Value);
        Assert.Contains("CObj(\"=1\")", box.Element(ns + "Visibility")!.Element(ns + "Hidden")!.Value, StringComparison.Ordinal);
    }

    [Fact]
    public void NativeNumericFormatBlanksOnlyExactZeroAndKeepsTheTypedCellAndFrame() {
        var definition = ReadNativeZeroSuppression(CrystalSavedFieldType.Number, false, formatZero: true);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Amount", typeof(double));
        rows.Rows.Add(0d);
        rows.Rows.Add(0.001d);
        rows.Rows.Add(-12.5d);
        rows.Rows.Add(DBNull.Value);
        var options = new ReportData { Culture = CultureInfo.GetCultureInfo("en-US"), Tables = { ["Records"] = rows } };
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelPages).Prepare(options).Run();
        var texts = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { "", "0.00", "-12.50", "" }, texts.Select(text => text.Value));
        Assert.Equal(new object?[] { 0d, 0.001d, -12.5d, null }, texts.Select(text => text.ScalarValue));
        Assert.Equal(new[] { 18d, 43d, 68d, 93d }, texts.Select(text => text.Rectangle.Top));
        Assert.All(texts, text => Assert.True(text.Appearance.Frame));

        using var xlsx = new MemoryStream();
        result.SaveAsLayoutXlsx(xlsx, OfficeLossPolicy.Report);
        xlsx.Position = 0;
        using var workbook = new ZipArchive(xlsx, ZipArchiveMode.Read);
        using var sheet = workbook.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        using var styles = workbook.GetEntry("xl/styles.xml")!.Open();
        XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var sheetXml = XDocument.Load(sheet);
        var stylesXml = XDocument.Load(styles);
        var zero = Assert.Single(sheetXml.Descendants(spreadsheet + "c"),
            cell => cell.Element(spreadsheet + "v")?.Value == "0" && (string?)cell.Attribute("t") != "s");
        int styleIndex = (int)zero.Attribute("s")!;
        var cellStyle = stylesXml.Root!.Element(spreadsheet + "cellXfs")!.Elements(spreadsheet + "xf").ElementAt(styleIndex);
        int formatId = (int)cellStyle.Attribute("numFmtId")!;
        var format = Assert.Single(stylesXml.Descendants(spreadsheet + "numFmt"),
            element => (int?)element.Attribute("numFmtId") == formatId);
        Assert.Equal("0.00;-0.00;", (string?)format.Attribute("formatCode"));
        Assert.NotEqual(0, (int)cellStyle.Attribute("borderId")!);

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        var report = XDocument.Load(rdl);
        var ns = report.Root!.Name.Namespace;
        var textbox = Assert.Single(report.Descendants(ns + "Textbox"));
        Assert.Null(textbox.Element(ns + "Visibility"));
        string alias = (string)Assert.Single(report.Descendants(ns + "Field")).Attribute("Name")!;
        Assert.Equal($"=Fields!{alias}.Value", Assert.Single(textbox.Descendants(ns + "Value")).Value);
        Assert.Equal($"=If(System.Object.Equals(CObj(Fields!{alias}.Value), CObj(0R)), \"0;0;''\", \"F2\")",
            Assert.Single(textbox.Descendants(ns + "Format")).Value);
    }

    [Theory]
    [InlineData(11, 8, "Formula = RecordNumber Mod 2 = 0", true)]
    [InlineData(14, 13, "Remainder(RecordNumber, 2) = 0", false)]
    public void DetailVisibilityKeepsCountingAcrossPageBreaks(int version, int ordinal, string expression, bool basic) {
        var suppress = PrintCondition("Object_Visibility", 22, expression, [Reference("Record Number", 3, ordinal)],
            basic ? [5, 14] : [5]);
        var report = ReadNativeNumericField(CrystalSavedFieldType.Int16, [], suppress, producerMajor: version, pageHeight: 2300);
        using var rows = report.CreateDataTable("Records");
        for (short n = 1; n <= 6; n++) rows.Rows.Add(n);
        var result = report.Compile(ReportOutputs.Pdf).Prepare(new ReportData(rows)).Run();
        Assert.Collection(result.Pages,
            page => Assert.Equal(new short[] { 1, 3 }, page.Items.OfType<PlacedReportText>().Select(item => (short)item.ScalarValue!)),
            page => {
                var fifth = Assert.Single(page.Items.OfType<PlacedReportText>());
                Assert.Equal((short)5, fifth.ScalarValue);
                Assert.Equal(43d, fifth.Rectangle.Top);
            });
    }

    private static ReportDocument ReadNativeZeroSuppression(CrystalSavedFieldType type, bool hiddenByDefault, bool formatZero = false,
        string expression = "CurrentFieldValue = 0", bool basic = false) {
        var visibility = formatZero ? null : PrintCondition("Object_Visibility", 22, expression, [], basic ? [14] : []);
        return ReadNativeNumericField(type, NativeNumberFormat(type, formatZero), visibility, hiddenByDefault, frame: formatZero);
    }

    private static byte[] NativeNumberFormat(CrystalSavedFieldType type, bool formatZero = false) {
        bool currency = type == CrystalSavedFieldType.Currency;
        return Record(0x00f9, Record(0x00f8, Word(formatZero ? 1 : 0),
            [currency ? (byte)3 : (byte)1], Word(currency ? 1 : 0), Word(1), Word(2), [9, currency ? (byte)2 : (byte)0],
            Word(0), [0], Name(","), Name("."), Name(currency ? "$" : string.Empty), new byte[6], Name("<Default Format>")),
            UnsetTextReferences(14));
    }

    private static ReportDocument ReadNativeNumericField(CrystalSavedFieldType type, byte[] numberFormat,
        byte[]? visibility = null, bool hiddenByDefault = false, bool frame = false, int? producerMajor = null, int pageHeight = 12000,
        byte[]? fontColor = null) {
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] SectionFormat() => Record(0x00ff,
            Record(0x00fe, [4], Word(0), Word(0), Word(1), Word(1), new byte[14], Dword(-1),
                new byte[8], Name(string.Empty), new byte[7], Dword(0)), UnsetTextReferences(14));
        byte[] layout = [
            .. Record(0x0066, new byte[3], Dword(360), Dword(360), Dword(360), Dword(360)),
            .. Record(0x018e, Dword(9000), Dword(pageHeight), UnsetTextReferences(4), Word(1)),
            .. Record(0x0086), .. Record(0x009b, [4], Word(0)),
            .. Record(0x008a, Dword(0), Word(1)), .. Record(0x009c), .. SectionFormat(),
            .. Record(0x0095, Record(0x008c, Dword(500), Word(0), Word(1))), .. Record(0x009d), .. SectionFormat(),
            .. Record(0x009f, NativeTextGeometry(2200, 250), Reference("Items.Amount", 0, 0), new byte[6], Word(0), [0]),
            .. NativeTextProperties(!hiddenByDefault, visibility is null ? unset : Reference("@Object_Visibility", 1, 0),
                left: 80, top: 0, frame: frame), .. NativeTextFont(fontColor is null ? null : visibility is null ? 0 : 1),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset),
            .. (type == CrystalSavedFieldType.Currency ? numberFormat : Record(0x00f9)),
            .. (type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Int32 ? numberFormat : Record(0x00f9)),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5), .. Record(0x00fb), .. Record(0x00eb), .. Record(0x00a0),
            .. Record(0x0096), .. Record(0x008b), .. Record(0x008a, Dword(0), Word(0)), .. Record(0x009c), .. SectionFormat(),
            .. Record(0x008b), .. Record(0x0087)
        ];
        byte[] nativeDefinition = [
            .. (producerMajor is int major ? Record(0x0064, Word(major), Word(0), [0, 0, 0]) : []),
            .. Record(0x016d, new byte[32]), .. Field("Amount", type),
            .. visibility ?? [], .. fontColor ?? [],
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]),
            .. layout
        ];
        var limits = new LegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(nativeDefinition, limits, default);
        var program = CrystalReportProgram.Read(nativeDefinition, fields, 0, limits, default);
        return CrystalLayoutReader.Read(layout, fields, program, null!, 360, limits, default);
    }
}
