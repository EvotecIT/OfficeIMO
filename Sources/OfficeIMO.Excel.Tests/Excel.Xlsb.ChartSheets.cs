using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.IO.Compression;
using System.Text.RegularExpressions;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Chart sheets, the newer chart types and SmartArt written to XLSB files and read back.</summary>
public sealed class ExcelXlsbChartSheetTests {
    // What a chart sheet can hold, in the spelling the reader gives it back.
    private const string Settings =
        "<sheetPr published=\"0\" codeName=\"SalesHost\"><tabColor rgb=\"FFFF0000\"/></sheetPr>" +
        "<sheetViews><sheetView zoomScale=\"75\" workbookViewId=\"0\" zoomToFit=\"1\"/></sheetViews>" +
        "<sheetProtection algorithmName=\"SHA-512\" hashValue=\"AAECAwQFBgcICQoLDA0ODxAREhMUFRYXGBkaGxwdHh8gISIjJCUmJygpKissLS4vMDEyMzQ1Njc4OTo7PD0+Pw==\" saltValue=\"AAECAwQFBgcICQoLDA0ODw==\" spinCount=\"1000\" content=\"1\" objects=\"1\"/>" +
        "<pageMargins left=\"0.5\" right=\"0.5\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>" +
        "<pageSetup paperSize=\"9\" firstPageNumber=\"3\" orientation=\"landscape\" blackAndWhite=\"1\" draft=\"1\" useFirstPageNumber=\"1\" horizontalDpi=\"300\" verticalDpi=\"300\" copies=\"2\"/>" +
        "<headerFooter differentOddEven=\"0\" differentFirst=\"0\" scaleWithDoc=\"1\" alignWithMargins=\"1\"><oddHeader>&amp;CSales</oddHeader><oddFooter>&amp;C&amp;P</oddFooter></headerFooter>";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Chart_sheets_keep_their_settings_and_their_place_between_worksheets(bool fromXlsx) {
        using ExcelDocument document = CreateWorkbook();
        SetSettings(document.ChartSheets[0].Part, Settings);
        byte[] saved = Save(document, fromXlsx);

        using ExcelDocument reloaded = Load(saved);
        Assert.Equal(new[] { "Data", "Sales Chart", "Totals" }, TabNames(reloaded));
        ExcelChartSheet chartSheet = Assert.Single(reloaded.ChartSheets);
        Assert.Equal(Settings, SettingsOf(chartSheet.Part));
        Assert.True(chartSheet.Chart!.TryGetSnapshot(out ExcelChartInfo chart));
        Assert.Equal(new[] { 10D, 20D, 15D }, chart.Data.Series.Single().Values);

        // Names count every tab, and a 3-D range spans the chart sheet between its worksheets.
        Assert.Equal(new[] { ("Everything", (string?)null, "Data!$A$1:$B$4"), ("OnTotals", "2", "Totals!$A$1") }, Names(reloaded));
        Assert.Equal("SUM(Data:Totals!B2)", FormulaOf(reloaded, 1));
        Assert.Equal("Data!B3*2", FormulaOf(reloaded, 2));
    }

    [Fact]
    public void Printer_settings_and_a_printer_defined_paper_size_survive_both_ways_of_loading() {
        byte[] printer = { 1, 2, 3, 4 };
        byte[] saved;
        using (ExcelDocument document = CreateWorkbook()) {
            foreach (ExcelPartRef sheet in new[] { document.ChartSheets[0].Part, ExcelPartRef.Worksheet(document["Totals"]) }) {
                ExcelPartRef part = sheet.AddNewPart(ExcelPartKind.PrinterSettings, "rIdPrinter");
                using (var content = new MemoryStream(printer)) part.Feed(content);
                OfficeXmlNode setup = sheet.Root.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "pageSetup");
                setup.SetAttribute("paperSize", "0");
                setup.SetAttribute(OfficeXmlNamespaces.Relationships, "id", "rIdPrinter");
                sheet.Root.InsertBefore(setup, sheet.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "drawing"));
                sheet.SaveRoot();
            }
            document.ApplicationProperties.Company = "Test";
            saved = Save(document, fromXlsx: false);
        }

        // A signature in the properties makes the loader build the workbook part by part.
        foreach (byte[] file in new[] { saved, WithSignedProperties(saved) }) {
            using ExcelDocument loaded = Load(file);
            foreach (ExcelPartRef sheet in new[] { loaded.ChartSheets[0].Part, ExcelPartRef.Worksheet(loaded["Totals"]) }) {
                Assert.Equal("0", sheet.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "pageSetup").Attribute("paperSize"));
                Assert.Equal(printer, sheet.PartsOfKind(ExcelPartKind.PrinterSettings).Single().ReadAllBytes());
            }
        }
    }

    [Fact]
    public void A_chart_sheet_whose_drawing_cannot_be_written_is_left_out_with_a_report() {
        using ExcelDocument document = CreateWorkbook();
        ExcelPartRef sheet = document.ChartSheets[0].Part;
        string id = new('r', 256);
        ExcelPartRef drawing = sheet.Drawings;
        ExcelPartRef copy = sheet.AddNewPart(ExcelPartKind.Drawings, id);
        using (var content = new MemoryStream(drawing.ReadAllBytes())) copy.Feed(content);
        foreach (var (chartId, chart) in drawing.Parts) copy.AddRelatedPart(chart, chartId);
        sheet.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "drawing").SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
        sheet.DeletePart(drawing);
        sheet.SaveRoot();

        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report });
        using ExcelDocument reloaded = Load(saved);
        Assert.Equal(new[] { "Data", "Totals" }, TabNames(reloaded));
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsb)]
    [InlineData(ExcelFileFormat.Xls)]
    public void A_name_of_a_chart_sheet_is_left_out_and_the_names_of_later_worksheets_stay_on_them(ExcelFileFormat format) {
        // Excel removes all names of a workbook that has a name for a chart sheet.
        using ExcelDocument document = CreateWorkbook();
        OfficeXmlNode names = ExcelPartRef.Workbook(document).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames");
        OfficeXmlNode name = names.Append(names.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "definedName"));
        name.SetAttribute("name", "OnChart");
        name.SetAttribute("localSheetId", "1");
        name.SetInnerText("Data!$B$2");

        Assert.Throws<OfficeConversionException>(() => document.ToBytes(new ExcelSaveOptions { Format = format }));
        OfficeConversionReport? report = null;
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report, OnReport = result => report = result });
        Assert.Contains(report!.Diagnostics, static finding => finding.Message.Contains("chart sheet", StringComparison.Ordinal));
        using ExcelDocument reloaded = Load(saved);
        // XLS files are written without the chart sheet, so Totals moves up.
        string totals = format == ExcelFileFormat.Xlsb ? "2" : "1";
        Assert.Equal(new[] { ("OnTotals", (string?)totals, "Totals!$A$1") }, Names(reloaded).Where(static item => item.Item2 != null));
    }

    [Fact]
    public void Edits_to_loaded_chart_sheets_are_saved_and_the_others_keep_their_bytes() {
        byte[] source;
        using (ExcelDocument document = CreateWorkbook()) {
            AddChartSheet(document, "Second");
            AddChartSheet(document, "Third");
            source = Save(document, fromXlsx: false);
        }

        using ExcelDocument loaded = Load(source);
        SetSettings(loaded.ChartSheets[0].Part, Settings);
        loaded.ChartSheets[0].Chart!.SetTitle("Edited title");
        loaded.ChartSheets[1].Remove();
        AddChartSheet(loaded, "Fourth");
        // Showing a worksheet takes the selection from the chart sheet; two selected tabs would open as a group.
        loaded.ChartSheets[0].Part.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetViews").FirstChild.SetAttribute("tabSelected", "1");
        loaded.ActiveSheet = loaded["Totals"];
        byte[] saved = Save(loaded, fromXlsx: false);

        using ExcelDocument reloaded = Load(saved);
        Assert.Equal(new[] { "Data", "Sales Chart", "Totals", "Third", "Fourth" }, TabNames(reloaded));
        Assert.Equal(Settings, SettingsOf(reloaded.ChartSheets[0].Part));
        Assert.Contains("Edited title", ChartPart(reloaded.ChartSheets[0]).Root.InnerText);
        Assert.All(reloaded.ChartSheets, sheet => Assert.True(sheet.Chart!.TryGetSnapshot(out _)));
        Assert.Equal(Part(source, "xl/chartsheets/sheet3.bin"), Part(saved, "xl/chartsheets/sheet3.bin"));
        using var archive = new ZipArchive(new MemoryStream(saved));
        Assert.Equal(6, archive.Entries.Count(static entry => entry.FullName.StartsWith("xl/chartsheets/", StringComparison.Ordinal)));
        // The drawing and chart of the removed sheet are gone with it.
        Assert.Equal(3, archive.Entries.Count(static entry => entry.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal)));
        Assert.DoesNotContain(archive.Entries, static entry => entry.Name.StartsWith("chart", StringComparison.Ordinal) && System.Text.Encoding.UTF8.GetString(Read(entry)).Contains("Second", StringComparison.Ordinal));
    }

    [Fact]
    public void Newer_charts_are_saved_with_the_same_parts_and_follow_a_renamed_sheet() {
        OfficeChartType[] types = { OfficeChartType.Waterfall, OfficeChartType.Treemap, OfficeChartType.Sunburst, OfficeChartType.Histogram, OfficeChartType.BoxWhisker, OfficeChartType.Funnel };
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = AddData(document);
        var values = new OfficeChartData(new[] { "North", "South", "West" }, new[] { new OfficeSeries("Sales", new[] { 10D, 20D, 15D }) });
        for (int index = 0; index < types.Length; index++) data.AddChart(types[index], values, new ExcelChartOptions { Row = 2 + index * 20, Column = 4 });
        byte[] xlsx = document.ToBytes(), saved = Save(document, fromXlsx: true);
        Assert.Equal(types.Length, Parts(xlsx, "cx").Length);
        Assert.Equal(Parts(xlsx, "cx"), Parts(saved, "cx"));

        // Charts made from data in memory keep it on a sheet of their own.
        using ExcelDocument loaded = Load(saved);
        ExcelSheet source = loaded.Sheets.Single(static sheet => sheet.Name != "Data");
        string oldName = source.Name;
        source.Name = "Renamed";
        using ExcelDocument reloaded = Load(Save(loaded, fromXlsx: false));
        string[] charts = ExcelPartRef.Worksheet(reloaded["Data"]).Drawings.PartsOfKind(ExcelPartKind.ExtendedChart).Select(static part => Text(part.Root)).ToArray();
        Assert.Equal(types.Length, charts.Length);
        Assert.All(charts, chart => Assert.Contains("Renamed", chart));
        Assert.All(charts, chart => Assert.DoesNotContain(oldName, chart));
    }

    [Fact]
    public void SmartArt_keeps_its_parts_in_new_and_edited_files() {
        byte[] source = ExcelSmartArtDrawingTests.CreateWorkbook();
        using ExcelDocument document = Load(source);
        byte[] saved = Save(document, fromXlsx: false);
        using ExcelDocument loaded = Load(saved);
        loaded.Sheets[0].Cell(30, 1).Value("Edited");
        byte[] edited = Save(loaded, fromXlsx: false);

        string[] diagram = Parts(source, "dgm|dsp");
        Assert.NotEmpty(diagram);
        Assert.Equal(diagram, Parts(saved, "dgm|dsp"));
        Assert.Equal(diagram, Parts(edited, "dgm|dsp"));
        using ExcelDocument reloaded = Load(edited);
        Assert.Equal(diagram, Parts(reloaded.ToBytes(), "dgm|dsp"));
    }

    private static ExcelDocument CreateWorkbook() {
        ExcelDocument document = ExcelDocument.Create();
        AddData(document);
        AddChartSheet(document, "Sales Chart");
        ExcelSheet totals = document.AddSheet("Totals");
        totals.Cell(1, 1).Formula("SUM(Data:Totals!B2)");
        totals.Cell(2, 1).Formula("Data!B3*2");
        document.SetNamedRange("Everything", "Data!$A$1:$B$4");
        document.SetNamedRange("OnTotals", "Totals!$A$1", totals);
        return document;
    }

    private static ExcelSheet AddData(ExcelDocument document) {
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Sales");
        string[] regions = { "North", "South", "West" };
        double[] sales = { 10D, 20D, 15D };
        for (int index = 0; index < regions.Length; index++) {
            sheet.Cell(index + 2, 1).Value(regions[index]);
            sheet.Cell(index + 2, 2).Value(sales[index]);
        }
        return sheet;
    }

    private static void AddChartSheet(ExcelDocument document, string name) =>
        document["Data"].AddChart(OfficeChartType.ColumnClustered, "A1:B4", new ExcelChartOptions { ChartSheetName = name, Title = name });

    private static byte[] Save(ExcelDocument document, bool fromXlsx) {
        var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
        if (!fromXlsx) return document.ToBytes(options);
        using ExcelDocument loaded = Load(document.ToBytes());
        return loaded.ToBytes(options);
    }

    private static byte[] WithSignedProperties(byte[] file) {
        using var output = new MemoryStream();
        output.Write(file, 0, file.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("docProps/app.xml")!;
            string markup = System.Text.Encoding.UTF8.GetString(Read(entry));
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("docProps/app.xml").Open());
            writer.Write(Regex.Replace(markup, "</((?:\\w+:)?)Properties>", "<$1DigSig/></$1Properties>"));
        }
        return output.ToArray();
    }

    private static ExcelDocument Load(byte[] file) => ExcelDocument.Load(new MemoryStream(file));

    private static void SetSettings(ExcelPartRef chartSheet, string settings) {
        OfficeXmlNode root = chartSheet.Root;
        foreach (OfficeXmlNode child in root.Children().ToList()) {
            if (child.LocalName != "drawing") child.Remove();
        }
        OfficeXmlNode drawing = root.FirstChild;
        byte[] markup = System.Text.Encoding.UTF8.GetBytes("<chartsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" + settings + "</chartsheet>");
        OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
        var source = new OfficeXmlNode(tree, tree.Root);
        foreach (OfficeXmlNode child in source.Children().ToList()) root.InsertBefore(child, drawing);
        chartSheet.SaveRoot();
    }

    private static string SettingsOf(ExcelPartRef chartSheet) =>
        string.Concat(chartSheet.Root.Children().ToList().Where(static child => child.LocalName != "drawing").Select(static child =>
            Regex.Replace(Text(child), " xmlns(:x)?=\"[^\"]*\"|(?<=</?)x:", string.Empty)));

    private static string FormulaOf(ExcelDocument document, int row) => document["Totals"].GetFormulaText(row, 1)!.Replace("'", string.Empty);

    private static string Text(OfficeXmlNode node) => System.Text.Encoding.UTF8.GetString(node.OuterXml());

    private static ExcelPartRef ChartPart(ExcelChartSheet sheet) => sheet.Part.Drawings.PartsOfKind(ExcelPartKind.Chart).Single();

    private static string[] TabNames(ExcelDocument document) => ExcelPartRef.Workbook(document).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "sheets")
        .Children().ToList().Select(static sheet => sheet.Attribute("name")!).ToArray();

    private static (string, string?, string)[] Names(ExcelDocument document) => ExcelPartRef.Workbook(document).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames")
        .Children().ToList().Select(static name => (name.Attribute("name")!, name.Attribute("localSheetId"), name.InnerText.Replace("'", string.Empty)))
        .OrderBy(static name => name.Item1, StringComparer.Ordinal).ThenBy(static name => name.Item2, StringComparer.Ordinal).ToArray();

    /// <summary>The parts with a root element of the given prefix, without their XML declaration and optional spaces.</summary>
    private static string[] Parts(byte[] file, string prefix) {
        using var archive = new ZipArchive(new MemoryStream(file));
        return archive.Entries.Where(static entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal))
            .Select(static entry => Regex.Replace(System.Text.Encoding.UTF8.GetString(Read(entry)), "^\uFEFF?(<\\?xml[^>]*>)?\\s*| (?=/>)", string.Empty))
            .Where(content => Regex.IsMatch(content, "^<(" + prefix + "):")).OrderBy(static content => content, StringComparer.Ordinal).ToArray();
    }

    private static byte[] Part(byte[] file, string name) {
        using var archive = new ZipArchive(new MemoryStream(file));
        return Read(archive.GetEntry(name)!);
    }

    private static byte[] Read(ZipArchiveEntry entry) {
        using Stream stream = entry.Open();
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }
}
