using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Excel inputs whose valid XML spelling differs from what OfficeIMO writes itself.</summary>
public sealed class ExcelPaddedNumberFormatsAndStrictSharedStringsTests {
    [Fact]
    public void Padded_custom_number_format_id_resolves_to_its_format_code() {
        byte[] xlsx;
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue(12.5).SetNumberFormat("0.000");
            xlsx = document.ToBytes();
        }
        xlsx = RewriteEntry(xlsx, "xl/styles.xml", xml => {
            Assert.Contains("numFmtId=\"164\"", xml);
            return xml.Replace("numFmtId=\"164\"", "numFmtId=\" 164 \"");
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(xlsx));

        Assert.Equal("0.000", reloaded["Data"].Cell(1, 1).GetStyle().NumberFormatCode);
    }

    [Fact]
    public void Text_case_change_keeps_rich_run_formatting_from_strict_shared_strings() {
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(CreateStrictWorkbook()));
        ExcelSheet sheet = document["Data"];

        sheet.Cell(1, 1).TransformTextCase(OfficeTextCase.Uppercase);

        ExcelRichTextRun[] runs = sheet.Cell(1, 1).GetRichText().ToArray();
        Assert.Equal(new[] { "BOLD", " PLAIN" }, runs.Select(run => run.Text));
        Assert.True(runs[0].Bold);
        Assert.False(runs[1].Bold);
    }

    private static byte[] CreateStrictWorkbook() {
        const string main = "http://purl.oclc.org/ooxml/spreadsheetml/main";
        const string relationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";
        const string package = "http://schemas.openxmlformats.org/package/2006/relationships";
        using var output = new MemoryStream();
        using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            Add("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                + "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
                + "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>"
                + "</Types>");
            Add("_rels/.rels", $"<Relationships xmlns=\"{package}\">"
                + $"<Relationship Id=\"rId1\" Type=\"{relationships}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Add("xl/workbook.xml", $"<workbook xmlns=\"{main}\" xmlns:r=\"{relationships}\" conformance=\"strict\">"
                + "<sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            Add("xl/_rels/workbook.xml.rels", $"<Relationships xmlns=\"{package}\">"
                + $"<Relationship Id=\"rId1\" Type=\"{relationships}/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                + $"<Relationship Id=\"rId2\" Type=\"{relationships}/sharedStrings\" Target=\"sharedStrings.xml\"/></Relationships>");
            Add("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{main}\"><sheetData>"
                + "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row></sheetData></worksheet>");
            Add("xl/sharedStrings.xml", $"<sst xmlns=\"{main}\" count=\"1\" uniqueCount=\"1\"><si>"
                + "<r><rPr><b/></rPr><t>bold</t></r><r><t xml:space=\"preserve\"> plain</t></r></si></sst>");

            void Add(string name, string xml) {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(xml);
            }
        }
        return output.ToArray();
    }

    private static byte[] RewriteEntry(byte[] package, string name, Func<string, string> rewrite) {
        using var output = new MemoryStream();
        output.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry(name)!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write(rewrite(xml));
        }
        return output.ToArray();
    }
}
