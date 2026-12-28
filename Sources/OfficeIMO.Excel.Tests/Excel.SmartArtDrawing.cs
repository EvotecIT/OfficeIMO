using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Exports a worksheet that holds a SmartArt diagram with the drawing Office stored for it.</summary>
public sealed class ExcelSmartArtDrawingTests {
    private static readonly OfficeColor Accent = OfficeColor.FromRgb(0x15, 0x60, 0x82);
    private static readonly string[] Steps = { "Discover", "Represent", "Round-trip", "Validate" };

    [Fact]
    public void StoredDrawing_IsDrawnAtItsAnchorWithTextInThePdf() {
        using ExcelDocument document = Load(CreateWorkbook());

        OfficeImageExportResult png = document.Sheets[0].Range("A1:N20").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png });
        Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
        Assert.True(OfficeRasterImageDecoder.TryDecode(png.Bytes, out OfficeRasterImage? image));
        // The diagram starts below two rows of 20 pixels. Its boxes span 3 to 151 and 649 to 797 pixels.
        Assert.Equal(Accent, image!.GetPixel(12, 160));
        Assert.Equal(Accent, image.GetPixel(785, 160));
        Assert.NotEqual(Accent, image.GetPixel(160, 160));

        var result = document.ConvertToPdfWithEvidence(Canvas());
        Assert.DoesNotContain(result.Warnings, warning => warning.Code is "worksheet-smart-art" or "worksheet-drawing-object");
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        var letters = pdf.GetPage(1).Letters;
        double[] starts = { Start("Disc"), Start("Repr"), Start("Roun"), Start("Vali") };
        // The boxes are 161.4 points apart; centred text of different widths moves each start by less than half a box.
        for (int index = 1; index < starts.Length; index++) Assert.InRange(starts[index] - starts[index - 1], 110D, 215D);

        double Start(string text) {
            int at = string.Concat(letters.Select(letter => letter.Value)).IndexOf(text, StringComparison.Ordinal);
            Assert.True(at >= 0, text);
            return letters[at].StartBaseLine.X;
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DiagramWithoutACurrentStoredDrawing_IsReported(bool outdated) {
        byte[] workbook = outdated
            ? CreateWorkbook(data: xml => xml.Replace("<a:t>Discover<", "<a:t>Explore<", StringComparison.Ordinal))
            : CreateWorkbook(storesDrawing: false);
        using ExcelDocument document = Load(workbook);

        var result = document.ConvertToPdfWithEvidence(Canvas());
        Assert.Contains(result.Warnings, warning => warning.Code == "worksheet-smart-art" && warning.Message.Contains("Process", StringComparison.Ordinal));
        OfficeImageExportResult svg = document.Sheets[0].Range("A1:N20").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.Contains(svg.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
        Assert.DoesNotContain("Represent", System.Text.Encoding.UTF8.GetString(svg.Bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void UnknownShapeInTheStoredDrawing_IsReportedAndTheOthersAreDrawn() {
        using ExcelDocument document = Load(CreateWorkbook(drawing: xml =>
            new Regex("prst=\"rightArrow\"").Replace(xml, "prst=\"unknownArrow\"", 1)));

        var result = document.ConvertToPdfWithEvidence(Canvas());
        Assert.Single(result.Warnings, warning => warning.Code == "worksheet-smart-art");
        OfficeImageExportResult svg = document.Sheets[0].Range("A1:N20").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.Single(svg.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
        string markup = System.Text.Encoding.UTF8.GetString(svg.Bytes);
        Assert.All(Steps, step => Assert.Contains(step, markup, StringComparison.Ordinal));
    }

    private static ExcelPdfExportOptions Canvas() => new() { WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas };

    private static ExcelDocument Load(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook, writable: false));

    // The diagram and its drawing were written by PowerPoint. Excel stores the same parts below a worksheet drawing.
    private static byte[] CreateWorkbook(bool storesDrawing = true, Func<string, string>? data = null, Func<string, string>? drawing = null) {
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string packageRelationships = "xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"";
        var parts = new (string Name, string Type, string ContentType)[] {
            ("data", relationships + "/diagramData", "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"),
            ("layout", relationships + "/diagramLayout", "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml"),
            ("quickStyle", relationships + "/diagramQuickStyle", "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"),
            ("colors", relationships + "/diagramColors", "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"),
            ("drawing", "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing", "application/vnd.ms-office.drawingml.diagramDrawing+xml")
        };
        if (!storesDrawing) parts = parts.Take(4).ToArray();
        using ZipArchive source = ZipFile.OpenRead(Path.Combine(RepositoryTestPaths.Find(), "Assets", "PowerPointTemplates", "PowerPointAdvancedRoadmap.pptx"));
        using var output = new MemoryStream();
        using (var target = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            Write("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                + "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
                + "<Override PartName=\"/xl/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>"
                + "<Override PartName=\"/xl/drawings/drawing1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>"
                + string.Concat(parts.Select(part => $"<Override PartName=\"/xl/diagrams/{part.Name}1.xml\" ContentType=\"{part.ContentType}\"/>")) + "</Types>");
            Write("_rels/.rels", $"<Relationships {packageRelationships}><Relationship Id=\"rId1\" Type=\"{relationships}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
            Write("xl/workbook.xml", $"<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"{relationships}\"><sheets><sheet name=\"Plan\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
            Write("xl/_rels/workbook.xml.rels", $"<Relationships {packageRelationships}><Relationship Id=\"rId1\" Type=\"{relationships}/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{relationships}/theme\" Target=\"theme/theme1.xml\"/></Relationships>");
            Write("xl/theme/theme1.xml", Read("ppt/theme/theme1.xml"));
            Write("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"{relationships}\"><sheetData/><pageSetup orientation=\"landscape\"/><drawing r:id=\"rId1\"/></worksheet>");
            Write("xl/worksheets/_rels/sheet1.xml.rels", $"<Relationships {packageRelationships}><Relationship Id=\"rId1\" Type=\"{relationships}/drawing\" Target=\"../drawings/drawing1.xml\"/></Relationships>");
            Write("xl/drawings/drawing1.xml", "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><xdr:oneCellAnchor>"
                + "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx=\"7620000\" cy=\"2667000\"/>"
                + "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Process\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
                + "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\"><dgm:relIds xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" "
                + $"xmlns:r=\"{relationships}\" r:dm=\"data\" r:lo=\"layout\" r:qs=\"quickStyle\" r:cs=\"colors\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>");
            Write("xl/drawings/_rels/drawing1.xml.rels", $"<Relationships {packageRelationships}>"
                + string.Concat(parts.Select(part => $"<Relationship Id=\"{part.Name}\" Type=\"{part.Type}\" Target=\"../diagrams/{part.Name}1.xml\"/>")) + "</Relationships>");
            foreach (var part in parts) {
                string xml = Read(source.Entries.Single(entry => Regex.IsMatch(entry.FullName, $"^ppt/diagrams/{part.Name}[0-9]*\\.xml$")).FullName);
                if (part.Name == "data") {
                    xml = Regex.Replace(xml, "relId=\"[^\"]*\"", "relId=\"drawing\"");
                    xml = data?.Invoke(xml) ?? xml;
                }
                if (part.Name == "drawing") xml = drawing?.Invoke(xml) ?? xml;
                Write($"xl/diagrams/{part.Name}1.xml", xml);
            }

            void Write(string name, string xml) {
                using var writer = new StreamWriter(target.CreateEntry(name).Open());
                writer.Write(xml);
            }
        }
        return output.ToArray();

        string Read(string name) {
            using var reader = new StreamReader(source.GetEntry(name)!.Open());
            return reader.ReadToEnd();
        }
    }
}
