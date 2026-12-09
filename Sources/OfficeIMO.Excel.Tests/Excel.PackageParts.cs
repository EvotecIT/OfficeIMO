using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    private const string CustomPartRelationshipType = "https://schemas.example.com/relationships/settings";
    private const string CustomPartContentType = "application/vnd.example.settings+xml";
    private const string BinaryPartRelationshipType = "https://schemas.example.com/relationships/blob";

    [Fact]
    public void PackagePartsAddReplaceAndRemoveSurviveSaveAndReopen() {
        using var stream = new MemoryStream();
        string worksheetUri;
        using (var document = ExcelDocument.Create(stream)) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Ready");
            worksheetUri = document.Parts.GetWorksheetUri(sheet);

            ExcelPackagePartInfo settings = document.Parts.Add(document.Parts.WorkbookUri, CustomPartRelationshipType,
                CustomPartContentType, "<settings xmlns=\"urn:example\"><mode>draft</mode></settings>");
            ExcelPackagePartInfo blob = document.Parts.Add(null, BinaryPartRelationshipType, "application/octet-stream",
                new byte[] { 1, 2, 3 }, "/custom/blob.bin");
            document.Parts.Add(worksheetUri, CustomPartRelationshipType, CustomPartContentType, "<sheetSettings xmlns=\"urn:example\"/>");

            Assert.Equal("/custom/blob.bin", blob.Uri);
            Assert.Contains(document.Parts.GetRelatedParts(document.Parts.WorkbookUri), part => part.Uri == settings.Uri
                && part.RelationshipId == settings.RelationshipId && part.RelationshipType == CustomPartRelationshipType);

            // XML serialized through a StringWriter declares utf-16; the part is stored as UTF-8 and must read back.
            document.Parts.Replace(settings.Uri, "<?xml version=\"1.0\" encoding=\"utf-16\"?><settings xmlns=\"urn:example\"><mode>final</mode></settings>");
            document.Save();
        }

        stream.Position = 0;
        using (var document = ExcelDocument.Load(stream)) {
            ExcelPackagePartInfo settings = Assert.Single(document.Parts.GetRelatedParts(document.Parts.WorkbookUri),
                part => part.RelationshipType == CustomPartRelationshipType);
            Assert.Equal(CustomPartContentType, settings.ContentType);
            Assert.Equal("final", XElement.Parse(document.Parts.ReadXml(settings.Uri)).Value);
            using (var reader = XmlReader.Create(new MemoryStream(document.Parts.ReadBytes(settings.Uri)))) {
                Assert.Equal("final", XElement.Load(reader).Value);
            }

            ExcelPackagePartInfo blob = Assert.Single(document.Parts.GetRelatedParts(null), part => part.Uri == "/custom/blob.bin");
            Assert.Equal(BinaryPartRelationshipType, blob.RelationshipType);
            Assert.Equal(new byte[] { 1, 2, 3 }, document.Parts.ReadBytes(blob.Uri));
            Assert.Single(document.Parts.GetRelatedParts(worksheetUri), part => part.RelationshipType == CustomPartRelationshipType);

            document.Parts.Replace(blob.Uri, new byte[] { 9 });
            document.Parts.Remove(settings.Uri);
            document["Data"].Cell(2, 1).Value("Edited");
            document.Save();
        }

        AssertPackageValidBySdk(stream);

        stream.Position = 0;
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true)) {
            Assert.DoesNotContain(archive.Entries, entry => entry.FullName.StartsWith("xl/", StringComparison.Ordinal)
                && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)
                && Encoding.UTF8.GetString(ReadEntry(entry)).Contains("<mode>", StringComparison.Ordinal));
            string contentTypes = Encoding.UTF8.GetString(ReadEntry(archive.GetEntry("[Content_Types].xml")!));
            Assert.Equal(1, CountOccurrences(contentTypes, CustomPartContentType));
            Assert.DoesNotContain(CustomPartRelationshipType, Encoding.UTF8.GetString(ReadEntry(archive.GetEntry("xl/_rels/workbook.xml.rels")!)));
        }

        stream.Position = 0;
        using (var document = ExcelDocument.Load(stream)) {
            Assert.Equal(new byte[] { 9 }, document.Parts.ReadBytes("/custom/blob.bin"));
            Assert.Equal("Edited", document["Data"].GetCellValueSnapshots(1, 2, 2)[0]!.Text);
        }

        static byte[] ReadEntry(ZipArchiveEntry entry) {
            using Stream content = entry.Open();
            using var buffer = new MemoryStream();
            content.CopyTo(buffer);
            return buffer.ToArray();
        }

        static int CountOccurrences(string text, string value) {
            int count = 0;
            for (int index = text.IndexOf(value, StringComparison.Ordinal); index >= 0; index = text.IndexOf(value, index + 1, StringComparison.Ordinal)) count++;
            return count;
        }
    }

    [Fact]
    public void PackagePartsReadModelPartsWithPendingEditsAndRejectReplacingThem() {
        using var stream = new MemoryStream();
        using (var document = ExcelDocument.Create(stream)) {
            document.AddSheet("Data").Cell(1, 1).Value(1);
            document.Save();
        }

        stream.Position = 0;
        using var loaded = ExcelDocument.Load(stream);
        ExcelSheet sheet = loaded["Data"];
        sheet.Cell(3, 2).Value(42.5);
        string worksheetUri = loaded.Parts.GetWorksheetUri(sheet);

        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XElement cell = XElement.Parse(loaded.Parts.ReadXml(worksheetUri)).Descendants(main + "c")
            .Single(element => (string?)element.Attribute("r") == "B3");
        Assert.Equal("42.5", cell.Element(main + "v")!.Value);

        string stylesUri = loaded.Parts.List().Single(part => part.ContentType.EndsWith("spreadsheetml.styles+xml", StringComparison.Ordinal)).Uri;
        Assert.Throws<InvalidOperationException>(() => loaded.Parts.Replace(worksheetUri, "<worksheet/>"));
        Assert.Throws<InvalidOperationException>(() => loaded.Parts.Replace(stylesUri, "<styleSheet/>"));
        Assert.Throws<InvalidOperationException>(() => loaded.Parts.Remove(loaded.Parts.WorkbookUri));
        Assert.Throws<ArgumentException>(() => loaded.Parts.Add(null, CustomPartRelationshipType, CustomPartContentType, "<unclosed>"));
    }
}
