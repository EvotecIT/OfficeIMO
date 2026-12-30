using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb;
using OfficeIMO.OpenXml.Internal;
using System.IO.Compression;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelXlsbRelatedPartsTests {
    private static string Fixture => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "excel-populated-macro.xlsb");

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Native_chart_and_VBA_graphs_survive_worksheet_edits(bool asynchronous) {
        byte[] original = File.ReadAllBytes(Fixture);
        using var document = ExcelDocument.Load(Fixture);
        Assert.Equal(10, document.Sheets.Count);
        Assert.Equal(4, ExcelPartRef.ChartsheetParts(document).Count());
        Assert.True(document.HasVbaProject);
        Assert.Contains(document.GetVbaProject()!.Modules, item => item.Name == "PreservationNotes");
        document.Sheets[0].Cell(1, 1).Value("Edited inert preservation value");
        using var destination = new MemoryStream();
        if (asynchronous) await document.SaveAsync(destination, ExcelFileFormat.Xlsb);
        else document.Save(destination, ExcelFileFormat.Xlsb);
        byte[] saved = destination.ToArray();
        using var before = new ZipArchive(new MemoryStream(original), ZipArchiveMode.Read);
        using var after = new ZipArchive(new MemoryStream(saved), ZipArchiveMode.Read);
        Assert.Equal(Unedited(before).Select(item => item.FullName).OrderBy(item => item), Unedited(after).Select(item => item.FullName).OrderBy(item => item));
        foreach (var entry in Unedited(before))
            Assert.Equal(Read(entry), Read(after.GetEntry(entry.FullName)!));
        Assert.NotEqual(Read(before.GetEntry("xl/worksheets/sheet1.bin")!), Read(after.GetEntry("xl/worksheets/sheet1.bin")!));
        using var reloaded = ExcelDocument.Load(new MemoryStream(saved));
        Assert.Equal("Edited inert preservation value", reloaded.Sheets[0].Cell(1, 1).GetValue<string>());
        Assert.Equal(4, ExcelPartRef.ChartsheetParts(reloaded).Count());
        Assert.True(reloaded.HasVbaProject);
        Assert.Equal(saved, document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));

        static IEnumerable<ZipArchiveEntry> Unedited(ZipArchive archive) => archive.Entries.Where(item => !Excel.PartsOfAnEditedCellTable.Contains(item.FullName));
    }

    [Fact]
    public void A_changed_chart_sheet_is_written_over_its_native_records() {
        using var document = ExcelDocument.Load(Fixture);
        ChildNamed(ExcelPartRef.ChartsheetParts(document).First().Root, "sheetPr").SetAttribute("codeName", "ChangedHost");
        document.Sheets[0].AddChart(OfficeChartType.Line, "A1:B3", new ExcelChartOptions { ChartSheetName = "Added" });
        using var reloaded = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        Assert.Equal("ChangedHost", ChildNamed(ExcelPartRef.ChartsheetParts(reloaded).First().Root, "sheetPr").Attribute("codeName"));
        // A chart sheet of a macro workbook has a document module, like a worksheet.
        string? added = ChildNamed(reloaded.ChartSheets.Single(sheet => sheet.Name == "Added").Part.Root, "sheetPr").Attribute("codeName");
        Assert.Contains(reloaded.GetVbaProject()!.Modules, module => module.Name == added);
    }

    [Fact]
    public void New_sheets_of_a_macro_workbook_saved_as_XLSB_get_document_modules() {
        byte[] macroWorkbook;
        using (var source = ExcelDocument.Load(Fixture)) macroWorkbook = source.ToBytes();
        using var document = ExcelDocument.Load(new MemoryStream(macroWorkbook));
        int modules = document.GetVbaProject()!.Modules.Count;
        document.AddSheet("Added cells").Cell(1, 1).Value("Added");
        document.Sheets[0].AddChart(OfficeChartType.Line, "A1:B3", new ExcelChartOptions { ChartSheetName = "Added chart" });
        using var reloaded = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        var names = reloaded.GetVbaProject()!.Modules.Select(module => module.Name).ToArray();
        Assert.Equal(modules + 2, names.Length);
        Assert.Contains(ChildNamed(ExcelPartRef.Worksheet(reloaded["Added cells"]).Root, "sheetPr").Attribute("codeName"), names);
        Assert.Contains(ChildNamed(reloaded.ChartSheets.Single(sheet => sheet.Name == "Added chart").Part.Root, "sheetPr").Attribute("codeName"), names);
    }

    [Fact]
    public void A_picture_is_added_while_the_macro_project_is_removed() {
        using var document = ExcelDocument.Load(Fixture);
        var image = new OfficeIMO.Drawing.OfficeRasterImage(4, 2, OfficeIMO.OfficeColor.Transparent);
        image.Fill(OfficeIMO.OfficeColor.Blue);
        document.Sheets[0].AddImage(3, 2, OfficeIMO.Drawing.OfficePngWriter.Encode(image), new ExcelImageOptions { ContentType = "image/png" });
        document.RemoveVbaProject();

        int pictures = document.Sheets[0].Images.Count();
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });

        using var reloaded = ExcelDocument.Load(new MemoryStream(saved));
        Assert.False(reloaded.HasVbaProject);
        Assert.Equal(pictures, reloaded.Sheets[0].Images.Count());
    }

    [Fact]
    public void Worksheet_cell_edits_do_not_take_the_unchanged_copy_path() {
        using var document = ExcelDocument.Load(Fixture);
        ExcelSheet sheet = document.Sheets[0];
        _ = sheet.GetOrCreateSheetData();
        sheet.Cell(1, 1).Value("Edited cell");
        byte[] saved = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        using var reloaded = ExcelDocument.Load(new MemoryStream(saved));
        Assert.Equal("Edited cell", reloaded.Sheets[0].Cell(1, 1).GetValue<string>());
    }

    [Fact]
    public void Direct_workbook_DOM_changes_are_validated_before_source_copy() {
        using var document = ExcelDocument.Load(Fixture);
        ChildNamed(document.WorkbookPartRoot.Root, "workbookPr").SetAttribute("codeName", "ChangedWorkbookHost");
        Assert.Throws<OfficeConversionException>(() => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
    }

    [Fact]
    public void Related_part_graph_obeys_configured_count_and_depth_budgets() {
        byte[] source = File.ReadAllBytes(Fixture);
        Assert.Equal("MaxRelatedParts", Assert.Throws<OfficeLimitExceededException>(() => XlsbWorkbookReader.Load(source, new XlsbImportOptions { MaxRelatedParts = 1 })).LimitName);
        using var extended = new MemoryStream(); extended.Write(source, 0, source.Length);
        using (var package = new ZipArchive(extended, ZipArchiveMode.Update, leaveOpen: true)) {
            using (var writer = new StreamWriter(package.CreateEntry("xl/charts/_rels/chart1.xml.rels").Open()))
                writer.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"custom\" Type=\"https://example.test/chart-metadata\" Target=\"metadata.xml\"/></Relationships>");
            using var metadata = new StreamWriter(package.CreateEntry("xl/charts/metadata.xml").Open()); metadata.Write("<metadata/>");
        }
        Assert.Equal("MaxRelationshipDepth", Assert.Throws<OfficeLimitExceededException>(() => XlsbWorkbookReader.Load(extended.ToArray(), new XlsbImportOptions { MaxRelationshipDepth = 1 })).LimitName);
    }

    [Fact]
    public void Direct_shared_string_DOM_edit_is_written_as_a_cell_change() {
        using var document = ExcelDocument.Load(Fixture);
        ExcelSheet sheet = document.Sheets[0];
        ExcelGridCell cell = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).First(item => item.ValueType == ExcelCellValueType.SharedString);
        string reference = cell.Reference!;
        int index = int.Parse(cell.ValueText!, System.Globalization.CultureInfo.InvariantCulture);
        OfficeXmlNode sharedStrings = Assert.Single(document.WorkbookPartRoot.PartsOfKind(ExcelPartKind.SharedStrings)).Root;
        var items = new List<OfficeXmlNode>();
        foreach (OfficeXmlNode item in sharedStrings.Children()) items.Add(item);
        ChildNamed(items[index], "t").SetInnerText("Edited shared-string content");
        using var reloaded = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb })));
        var (row, column) = ExcelA1.ParseCellRef(reference);
        Assert.True(reloaded.Sheets[0].TryGetCellText(row, column, out string? text));
        Assert.Equal("Edited shared-string content", text);

    }

    [Fact]
    public void Chart_graph_hyperlinks_project_without_activation_and_keep_relationship_ids() {
        using var source = new MemoryStream(); byte[] original = File.ReadAllBytes(Fixture); source.Write(original, 0, original.Length);
        using (var package = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            using var writer = new StreamWriter(package.CreateEntry("xl/charts/_rels/chart1.xml.rels").Open());
            writer.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"chartLink\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" TargetMode=\"External\" Target=\"https://example.test/chart\"/></Relationships>");
        }
        using var document = ExcelDocument.Load(new MemoryStream(source.ToArray()));
        var link = Assert.Single(ExcelPartRef.ChartsheetParts(document)
            .SelectMany(part => part.PartsOfKind(ExcelPartKind.Drawings))
            .SelectMany(part => part.PartsOfKind(ExcelPartKind.Chart))
            .SelectMany(part => part.ReferenceRelationships()),
            relationship => relationship.Type.EndsWith("/hyperlink", StringComparison.Ordinal));
        Assert.Equal("chartLink", link.Id); Assert.Equal("https://example.test/chart", link.Target);
        Assert.Equal(source.ToArray(), document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
    }

    private static OfficeXmlNode ChildNamed(OfficeXmlNode parent, string localName) {
        foreach (OfficeXmlNode child in parent.Children()) {
            if (child.LocalName == localName) return child;
        }
        throw new Xunit.Sdk.XunitException($"<{parent.LocalName}> has no <{localName}> child.");
    }

    private static byte[] Read(ZipArchiveEntry entry) {
        using var input = entry.Open(); using var output = new MemoryStream(); input.CopyTo(output); return output.ToArray();
    }
}
