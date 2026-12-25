using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Sparklines and Excel 2010 conditional formatting in XLSB files.</summary>
public sealed class ExcelXlsbWorksheetExtensionTests {
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private const string Bar = "{11111111-2222-4333-8444-555555555555}";

    private const string DataBar = "<conditionalFormatting sqref='A1:A5'><cfRule type='dataBar' priority='1'><dataBar><cfvo type='min'/><cfvo type='max'/><color rgb='FF638EC6'/></dataBar>"
        + "<extLst><ext uri='{B025F937-C7B1-47D3-B67F-A62EFF666E3E}'><x14:id>" + Bar + "</x14:id></ext></extLst></cfRule></conditionalFormatting>";

    private const string Rules = "<ext uri='{78C0D931-6437-407D-A8EE-F0AAD7539E65}'><x14:conditionalFormattings>"
        + "<x14:conditionalFormatting><x14:cfRule type='dataBar' id='" + Bar + "'><x14:dataBar minLength='0' maxLength='100' border='1' direction='rightToLeft' negativeBarBorderColorSameAsPositive='0' axisPosition='middle'>"
        + "<x14:cfvo type='autoMin'/><x14:cfvo type='autoMax'/><x14:borderColor rgb='FF638EC6'/><x14:negativeFillColor rgb='FFFF0000'/><x14:negativeBorderColor theme='5'/><x14:axisColor rgb='FF000000'/></x14:dataBar></x14:cfRule><xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting>"
        + "<x14:conditionalFormatting><x14:cfRule type='cellIs' priority='2' stopIfTrue='1' operator='between' id='{AAAAAAAA-0000-4000-8000-000000000001}'><xm:f>Limits!$A$1</xm:f><xm:f>B2+Limits!$A$2</xm:f>"
        + "<x14:dxf><font><b/><color rgb='FF9C0006'/></font><fill><patternFill><bgColor rgb='FFFFC7CE'/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>B2:B5 D2</xm:sqref></x14:conditionalFormatting>"
        + "<x14:conditionalFormatting><x14:cfRule type='iconSet' priority='3' id='{AAAAAAAA-0000-4000-8000-000000000002}'><x14:iconSet iconSet='3Stars' showValue='0' custom='1'><x14:cfvo type='percent'><xm:f>0</xm:f></x14:cfvo><x14:cfvo type='num' gte='0'><xm:f>2.5</xm:f></x14:cfvo>"
        + "<x14:cfvo type='formula'><xm:f>Limits!$A$2</xm:f></x14:cfvo><x14:cfIcon iconSet='NoIcons' iconId='0'/><x14:cfIcon iconSet='3Triangles' iconId='1'/><x14:cfIcon iconSet='5Boxes' iconId='4'/></x14:iconSet></x14:cfRule>"
        + "<x14:cfRule type='colorScale' priority='4' id='{AAAAAAAA-0000-4000-8000-000000000003}'><x14:colorScale><x14:cfvo type='min'/><x14:cfvo type='max'/><x14:color rgb='FFF8696B'/><x14:color theme='4'/></x14:colorScale></x14:cfRule><xm:sqref>C1:C5</xm:sqref></x14:conditionalFormatting>"
        + "</x14:conditionalFormattings></ext>";

    private const string Sparklines = "<ext uri='{05C60535-1F16-4fd2-B633-F4F36F0B64E0}'><x14:sparklineGroups>"
        + "<x14:sparklineGroup manualMax='7.5' manualMin='-1' lineWeight='2.25' dateAxis='1' displayEmptyCellsAs='span' markers='1' high='1' last='1' displayXAxis='1' displayHidden='1' minAxisType='custom' maxAxisType='custom' rightToLeft='1'>"
        + Colors + "<xm:f>Limits!A1:C1</xm:f><x14:sparklines><x14:sparkline><xm:f>Data!A1:C1</xm:f><xm:sqref>F1</xm:sqref></x14:sparkline><x14:sparkline><xm:sqref>F2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>"
        + "<x14:sparklineGroup type='stacked' displayEmptyCellsAs='gap' low='1' first='1' negative='1' minAxisType='group'>" + Colors
        + "<x14:sparklines><x14:sparkline><xm:f>Limits!A1:A2</xm:f><xm:sqref>G1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>";

    private const string Colors = "<x14:colorSeries rgb='FF376092'/><x14:colorNegative rgb='FFD00000'/><x14:colorAxis rgb='FF000000'/><x14:colorMarkers theme='4'/>"
        + "<x14:colorFirst rgb='FFD00001'/><x14:colorLast rgb='FFD00002'/><x14:colorHigh rgb='FFD00003'/><x14:colorLow indexed='12'/>";

    [Fact]
    public void Sparklines_and_Excel_2010_rules_survive_xlsb() {
        byte[] package = CreateWorkbook(Rules + Sparklines);
        using ExcelDocument source = Load(package);
        using ExcelDocument loaded = Load(source.ToBytes(ExcelFileFormat.Xlsb));
        AssertSame(Describe(package), loaded);
        using ExcelDocument spelled = Load(CreateWorkbook(Rules.Replace("showValue='0'", "showValue='false'") + Sparklines));
        using ExcelDocument read = Load(spelled.ToBytes(ExcelFileFormat.Xlsb));
        AssertSame(Describe(package), read);

        // Written by Excel.
        byte[] sample = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "SampleFileExcel.xlsx"));
        using ExcelDocument original = Load(sample);
        using ExcelDocument converted = Load(original.ToBytes(ExcelFileFormat.Xlsb, new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Contains(Describe(sample), static line => line.Contains("x14:cfRule") || line.Contains("cfvo"));
        AssertSame(Describe(sample), converted);
    }

    [Fact]
    public void Extensions_of_a_loaded_xlsb_can_be_changed_one_by_one() {
        using ExcelDocument source = Load(CreateWorkbook(Rules + Sparklines));
        using ExcelDocument document = Load(source.ToBytes(ExcelFileFormat.Xlsb));
        ExcelSheet data = document["Data"];
        OfficeColor color = OfficeColor.Lime;
        data.AddSparklines("A2:C2", "H1", type: ExcelSparklineType.Column, seriesColor: color, axisColor: color, negativeColor: color, markersColor: color,
            highColor: color, lowColor: color, firstColor: color, lastColor: color);
        using ExcelDocument added = Load(document.ToBytes(ExcelFileFormat.Xlsb));
        string[] expected = Describe(document.ToBytes(ExcelFileFormat.Xlsx));
        Assert.Contains(expected, static line => line.EndsWith("sqref H1", StringComparison.Ordinal));
        AssertSame(expected, added);

        // One rule goes, and one with a format that the file doesn't have yet comes.
        added["Data"].ClearConditionalFormatting("B2:D5");
        added["Data"].AddConditionalFormattingRule(new ExcelConditionalFormat {
            Source = ExcelConditionalFormattingSource.Office2010Extension, Range = "E1:E5", Type = ExcelConditionalFormatType.Expression, Priority = 9,
            Formulas = new[] { "Limits!$A$1>E1" }, DifferentialFillColor = OfficeColor.Lime, StopIfTrue = true,
        });
        using ExcelDocument changed = Load(added.ToBytes(ExcelFileFormat.Xlsb));
        expected = Describe(added.ToBytes(ExcelFileFormat.Xlsx));
        Assert.DoesNotContain(expected, static line => line.Contains("cellIs"));
        Assert.Contains(expected, static line => line.EndsWith("Limits!$A$1>E1", StringComparison.Ordinal));
        AssertSame(expected, changed);
    }

    [Fact]
    public void A_format_that_could_not_be_read_completely_is_not_shared_with_a_new_rule() {
        using ExcelDocument source = Load(CreateWorkbook(string.Empty));
        source["Data"].AddConditionalFormattingRule(Rule("E1:E5", 8));
        byte[] workbook = source.ToBytes(ExcelFileFormat.Xlsb);
        const int brtDxf14 = 1171;
        byte[] styles = PackageEntries.ReadBytes(workbook, "xl/styles.bin");
        using var changed = new MemoryStream();
        foreach (XlsbRecord record in XlsbRecordReader.ReadAll(new MemoryStream(styles))) {
            byte[] data = record.Data;
            if (record.Type == brtDxf14) {
                // One more property, of a type without a meaning: header and flags, then the count of properties.
                data = data.Concat(new byte[] { 0x7F, 0, 4, 0 }).ToArray();
                data[8]++;
            }
            XlsbRecordWriter.Write(changed, record.Type, data);
        }

        using ExcelDocument document = Load(PackageEntries.Replace(workbook, "xl/styles.bin", changed.ToArray()));
        document["Limits"].AddConditionalFormattingRule(Rule("F1:F5", 9));
        byte[] saved = PackageEntries.ReadBytes(document.ToBytes(ExcelFileFormat.Xlsb), "xl/styles.bin");
        byte[][] formats = XlsbRecordReader.ReadAll(new MemoryStream(saved)).Where(static record => record.Type == brtDxf14).Select(static record => record.Data).ToArray();
        Assert.Equal(2, formats.Length);
        Assert.Equal(formats[0].Length - 4, formats[1].Length);

        // Writing the rules of the first sheet again would lose the unread property.
        document["Data"].AddConditionalFormattingRule(Rule("F1:F5", 9));
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-conditional-formatting");

        static ExcelConditionalFormat Rule(string range, int priority) => new() {
            Source = ExcelConditionalFormattingSource.Office2010Extension, Range = range, Type = ExcelConditionalFormatType.Expression, Priority = priority,
            Formulas = new[] { "Limits!$A$1>1" }, DifferentialFillColor = OfficeColor.Lime,
        };
    }

    [Fact]
    public void A_rule_that_looks_for_the_text_of_a_cell_becomes_a_formula_rule() {
        const string rule = "<ext uri='{78C0D931-6437-407D-A8EE-F0AAD7539E65}'><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type='containsText' priority='2' operator='containsText' id='{AAAAAAAA-0000-4000-8000-000000000001}'>"
            + "<xm:f>NOT(ISERROR(SEARCH($A$1,B1)))</xm:f><xm:f>$A$1</xm:f></x14:cfRule><xm:sqref>B1:B5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>";
        using ExcelDocument document = Load(CreateWorkbook(rule));
        using ExcelDocument loaded = Load(document.ToBytes(ExcelFileFormat.Xlsb));
        ExcelConditionalFormat read = Assert.Single(loaded["Data"].GetConditionalFormattingRules(), static item => item.Priority == 2);
        Assert.Equal(ExcelConditionalFormatType.Expression, read.Type);
        Assert.Equal("NOT(ISERROR(SEARCH($A$1,B1)))", Assert.Single(read.Formulas));
    }

    [Fact]
    public void Slicers_are_reported_and_leave_the_other_extensions_alone() {
        const string slicers = "<ext uri='{A8765BA9-456A-4dab-B4F3-ACF838C121DE}'><x14:slicerList/></ext>";
        using ExcelDocument document = Load(CreateWorkbook(Rules + Sparklines + slicers));
        Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb));
        using ExcelDocument loaded = Load(document.ToBytes(ExcelFileFormat.Xlsb, new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        AssertSame(Describe(CreateWorkbook(Rules + Sparklines)), loaded);
    }

    private static void AssertSame(string[] expected, ExcelDocument document) {
        string[] actual = Describe(document.ToBytes(ExcelFileFormat.Xlsx));
        Assert.True(expected.SequenceEqual(actual), string.Join(Environment.NewLine, expected.Except(actual).Select(static line => "- " + line).Concat(actual.Except(expected).Select(static line => "+ " + line))));
    }

    private static ExcelDocument Load(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook));

    private static byte[] CreateWorkbook(string extensions) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        for (int row = 1; row <= 5; row++) for (int column = 1; column <= 3; column++) data.Cell(row, column).Value(row * column - 3);
        ExcelSheet limits = document.AddSheet("Limits");
        limits.Cell(1, 1).Value(1); limits.Cell(2, 1).Value(4);
        using var package = new MemoryStream();
        byte[] bytes = document.ToBytes(ExcelFileFormat.Xlsx);
        package.Write(bytes, 0, bytes.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = Worksheets(archive).First();
            string name = entry.FullName;
            XDocument markup = Read(entry);
            entry.Delete();
            XElement added = XElement.Parse($"<x xmlns='{Main}' xmlns:x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main' xmlns:xm='http://schemas.microsoft.com/office/excel/2006/main'>{DataBar}<extLst>{extensions}</extLst></x>");
            markup.Root!.Element(Main + "sheetData")!.AddAfterSelf(added.Element(Main + "conditionalFormatting"));
            markup.Root.Add(added.Element(Main + "extLst"));
            using Stream output = archive.CreateEntry(name).Open();
            markup.Save(output);
        }
        return package.ToArray();
    }

    private static IEnumerable<ZipArchiveEntry> Worksheets(ZipArchive archive) =>
        archive.Entries.Where(static entry => entry.FullName.Contains("/worksheets/") && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).OrderBy(static entry => entry.FullName, StringComparer.Ordinal);

    private static XDocument Read(ZipArchiveEntry entry) {
        using Stream input = entry.Open();
        return XDocument.Load(input);
    }

    /// <summary>The conditional formatting and worksheet extensions, one line for each element.</summary>
    private static string[] Describe(byte[] xlsx) {
        using var package = new ZipArchive(new MemoryStream(xlsx));
        return Worksheets(package).SelectMany(static entry => Read(entry).Root!.Elements().Where(static item => item.Name.LocalName is "conditionalFormatting" or "extLst")
            .SelectMany(static item => item.DescendantsAndSelf()).Select(static node => string.Join("/", node.AncestorsAndSelf().Reverse().Select(static item => item.Name.LocalName))
                + string.Concat(node.Attributes().Where(static attribute => !attribute.IsNamespaceDeclaration && !attribute.Name.NamespaceName.Contains("/revision")).OrderBy(static attribute => attribute.Name.LocalName, StringComparer.Ordinal)
                    .Select(static attribute => " " + attribute.Name.LocalName + "=" + (attribute.Name.LocalName == "uri" ? attribute.Value.ToUpperInvariant() : attribute.Value))) + (node.HasElements ? string.Empty : " " + node.Value.Replace("'", string.Empty)))).ToArray();
    }
}
