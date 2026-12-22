using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelWorkbookSheetEntryTests {
    [Fact]
    public void Sheet_entry_without_a_part_stays_in_the_workbook_and_does_not_stop_the_load() {
        // Excel writes an Excel 5.0/95 Visual Basic module sheet as an entry with an empty relationship id.
        using var package = new MemoryStream();
        using (ExcelDocument seed = ExcelDocument.Create()) {
            seed.AddSheet("First").Cell(1, 1).Value(1D);
            seed.AddSheet("Second").Cell(1, 1).Value(2D);
            seed.Save(package);
        }
        XNamespace workbook = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XNamespace relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XDocument markup = XDocument.Parse(ReadWorkbook(package));
        markup.Descendants(workbook + "sheet").First().AddAfterSelf(new XElement(workbook + "sheet", new XAttribute("name", "Module1"),
            new XAttribute("sheetId", "9"), new XAttribute("state", "veryHidden"), new XAttribute(relationships + "id", string.Empty)));
        WriteWorkbook(package, markup.ToString());

        package.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(package);
        Assert.Equal(new[] { ("First", 0), ("Second", 2) }, document.Inspect().Worksheets.Select(sheet => (sheet.Name, sheet.Index)));
        document.Sheets[1].InsertRows(1);
        document.Sheets[1].DeleteRows(1, 1);
        document.Sheets[1].Cell(1, 2).Value(3D);
        using var output = new MemoryStream();
        document.Save(output);

        Assert.Equal(new[] { "First", "Second" }, document.Sheets.Select(sheet => sheet.Name));
        Assert.Equal(new[] { "First", "Module1", "Second" },
            XDocument.Parse(ReadWorkbook(output)).Descendants(workbook + "sheet").Select(sheet => (string)sheet.Attribute("name")!));
        output.Position = 0;
        using ExcelDocument reloaded = ExcelDocument.Load(output);
        Assert.Equal(3D, reloaded.Sheets[1].Cell(1, 2).GetValue<double>());
    }

    private static string ReadWorkbook(MemoryStream package) {
        using var archive = new ZipArchive(new MemoryStream(package.ToArray()), ZipArchiveMode.Read);
        using var reader = new StreamReader(archive.GetEntry("xl/workbook.xml")!.Open());
        return reader.ReadToEnd();
    }

    private static void WriteWorkbook(MemoryStream package, string markup) {
        using var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true);
        archive.GetEntry("xl/workbook.xml")!.Delete();
        using var writer = new StreamWriter(archive.CreateEntry("xl/workbook.xml").Open());
        writer.Write(markup);
    }
}
