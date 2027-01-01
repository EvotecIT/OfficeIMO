using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Excel.Pdf;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    private static readonly byte[] OmissionProbePng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    [Fact]
    public void SaveAsPdf_CountsOnlyTheNotesInsideThePrintArea() {
        using var document = CreateOmissionProbeWorkbook(sheet => {
            sheet.PageSetup.PrintArea = "A1:B2,D4:D5";
            // Two notes are printed. The others share only a row, only a column, or a row and a column of different areas.
            foreach (string cell in new[] { "B2", "D5", "D1", "A5", "B4" }) sheet.AddComment(cell, "Note");
        });

        OfficeDiagnostic diagnostic = Assert.Single(ConvertOmissionProbe(document).Diagnostics, item => item.Code == OfficeDiagnosticCodes.CommentsOmitted);

        Assert.StartsWith("2 cell(s)", diagnostic.Message);
    }

    [Fact]
    public void SaveAsPdf_ReportsCellsWithNotesAndThreadedCommentsAsOmittedOnce() {
        using var document = CreateOmissionProbeWorkbook(sheet => {
            sheet.AddComment(1, 1, "Legacy note");
            sheet.ReplyToThreadedComment(sheet.AddThreadedComment("B1", "Thread").Id, "Second message on the same cell");
        });

        OfficeConversionReport report = ConvertOmissionProbe(document);

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.CommentsOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.StartsWith("2 ", diagnostic.Message, StringComparison.Ordinal);
        Assert.True(report.HasLoss);
    }

    [Fact]
    public void SaveAsPdf_ReportsSparklinesAsOmitted() {
        using var document = CreateOmissionProbeWorkbook(sheet => sheet.AddSparklines("A1:C1", "D1"));

        OfficeConversionReport report = ConvertOmissionProbe(document);

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.SparklinesOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.StartsWith("1 ", diagnostic.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ReportsOnlyOmissionsInsideThePrintArea() {
        using var document = CreateOmissionProbeWorkbook(sheet => {
            sheet.AddSparklines("A1:C1", "D1");
            sheet.AddSparklines("A1:C1", "F5");
            sheet.PageSetup.PrintArea = "A1:D2";
        });

        OfficeConversionReport report = ConvertOmissionProbe(document);

        // The sparkline at F5 is outside the print area, so it was never part of the export.
        Assert.StartsWith("1 ", Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.SparklinesOmitted).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ReportsInCellPicturesAsOmitted() {
        using var document = CreateOmissionProbeWorkbook(sheet => sheet.SetInCellImage(2, 2, OmissionProbePng, altText: "Badge"));

        byte[] pdf = document.ToPdf(null, out OfficeConversionReport report).ToBytes();

        using (PdfPigDocument read = PdfPigDocument.Open(new MemoryStream(pdf))) {
            Assert.Empty(read.GetPage(1).GetImages());
        }
        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == "worksheet-image");
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
    }

    [Fact]
    public void SaveAsPdf_ReportsEmbeddedObjectsAndFormControlsAsOmitted() {
        byte[] package;
        using (var source = CreateOmissionProbeWorkbook(_ => { })) {
            using var stream = new MemoryStream();
            source.Save(stream);
            package = stream.ToArray();
        }
        package = RewriteOmissionProbeWorksheet(package, xml => xml.Replace("</worksheet>",
            "<oleObjects><oleObject progId=\"Package\" shapeId=\"1025\"/><oleObject progId=\"Package\" shapeId=\"1026\"/></oleObjects>" +
            "<controls><control shapeId=\"1027\" r:id=\"rIdControl1\" name=\"Button 1\" " +
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"/></controls></worksheet>"));

        using var document = ExcelDocument.Load(new MemoryStream(package));
        OfficeConversionReport report = ConvertOmissionProbe(document);

        OfficeDiagnostic objects = Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.EmbeddedObjectsOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, objects.LossKind);
        Assert.StartsWith("2 ", objects.Message, StringComparison.Ordinal);
        OfficeDiagnostic controls = Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.FormControlsOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, controls.LossKind);
        Assert.StartsWith("1 ", controls.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_CountsObjectsWrittenInBothAlternateContentBranchesOnce() {
        byte[] package;
        using (var source = CreateOmissionProbeWorkbook(_ => { })) {
            using var stream = new MemoryStream();
            source.Save(stream);
            package = stream.ToArray();
        }
        const string mc = "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" " +
            "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"";
        // Excel writes each object and control in a Choice and again in its Fallback.
        package = RewriteOmissionProbeWorksheet(package, xml => xml.Replace("</worksheet>",
            "<oleObjects><mc:AlternateContent " + mc + "><mc:Choice Requires=\"x14\"><oleObject progId=\"Package\" shapeId=\"1025\"><objectPr defaultSize=\"0\"/></oleObject></mc:Choice>" +
            "<mc:Fallback><oleObject progId=\"Package\" shapeId=\"1025\"/></mc:Fallback></mc:AlternateContent></oleObjects>" +
            "<controls><mc:AlternateContent " + mc + "><mc:Choice Requires=\"x14\"><control shapeId=\"1027\" name=\"Button 1\"><controlPr defaultSize=\"0\"/></control></mc:Choice>" +
            "<mc:Fallback><control shapeId=\"1027\" name=\"Button 1\"/></mc:Fallback></mc:AlternateContent></controls></worksheet>"));

        using var document = ExcelDocument.Load(new MemoryStream(package));
        OfficeConversionReport report = ConvertOmissionProbe(document);

        Assert.StartsWith("1 ", Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.EmbeddedObjectsOmitted).Message, StringComparison.Ordinal);
        Assert.StartsWith("1 ", Assert.Single(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.FormControlsOmitted).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_PlainWorksheetReportsNoContentOmissions() {
        using var document = CreateOmissionProbeWorkbook(_ => { });

        OfficeConversionReport report = ConvertOmissionProbe(document);

        Assert.DoesNotContain(report.Diagnostics, item => item.LossKind == OfficeConversionLossKind.Omission);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_DrawsAnOffice2016ChartWithoutItsStandIn(bool storesStandIn, bool aroundAnchor) {
        const string words = "Needs a newer version";
        byte[] package;
        using (ExcelDocument source = CreateOmissionProbeWorkbook(sheet => sheet.AddChart(OfficeChartType.Funnel,
            new OfficeChartData(new[] { "East", "West" }, new[] { new OfficeSeries("Sales", new[] { 1d, 2d }) }),
            new ExcelChartOptions { Row = 3, Column = 3, Title = "Funnel" }))) package = source.ToBytes();
        if (storesStandIn) package = AddStandIn(package, words, aroundAnchor);

        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(package));
        byte[] pdf = document.ToPdf(null, out OfficeConversionReport report).ToBytes();
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.DoesNotContain(report.Diagnostics, item => item.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains("West", text, StringComparison.Ordinal);
        Assert.DoesNotContain(words, text, StringComparison.Ordinal);
        Assert.DoesNotContain(words, System.Text.Encoding.UTF8.GetString(document.Sheets[0].ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes), StringComparison.Ordinal);
    }

    // Excel stores a shape for older versions beside each Office 2016 chart.
    private static byte[] AddStandIn(byte[] package, string words, bool aroundAnchor) {
        using var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = Assert.Single(archive.Entries, item => item.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal));
            XDocument drawing;
            using (Stream input = entry.Open()) drawing = XDocument.Load(input);
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006", xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
                a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XElement frame = Assert.Single(drawing.Descendants(xdr + "graphicFrame"));
            var shape = new XElement(xdr + "sp",
                new XElement(xdr + "nvSpPr", new XElement(xdr + "cNvPr", new XAttribute("id", 0), new XAttribute("name", "")), new XElement(xdr + "cNvSpPr")),
                new XElement(xdr + "spPr", new XElement(a + "xfrm", new XElement(a + "off", new XAttribute("x", 1219200), new XAttribute("y", 381000)),
                        new XElement(a + "ext", new XAttribute("cx", 4572000), new XAttribute("cy", 2743200))),
                    new XElement(a + "prstGeom", new XAttribute("prst", "rect"), new XElement(a + "avLst")),
                    new XElement(a + "solidFill", new XElement(a + "prstClr", new XAttribute("val", "white")))),
                new XElement(xdr + "txBody", new XElement(a + "bodyPr"), new XElement(a + "p", new XElement(a + "r", new XElement(a + "t", words)))));
            XElement original = aroundAnchor ? frame.Parent! : frame;
            var other = new XElement(original);
            if (aroundAnchor) other.Element(xdr + "graphicFrame")!.ReplaceWith(shape);
            original.ReplaceWith(new XElement(mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", mc),
                new XElement(mc + "Choice", new XAttribute(XNamespace.Xmlns + "cx2", "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex"),
                    new XAttribute("Requires", "cx2"), new XElement(original)),
                new XElement(mc + "Fallback", aroundAnchor ? other : shape)));
            entry.Delete();
            using Stream output = archive.CreateEntry("xl/drawings/drawing1.xml").Open();
            drawing.Save(output);
        }
        return stream.ToArray();
    }

    private static ExcelDocument CreateOmissionProbeWorkbook(Action<ExcelSheet> build) {
        ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(1);
        sheet.Cell(1, 2).Value(2);
        sheet.Cell(1, 3).Value(3);
        build(sheet);
        return document;
    }

    private static OfficeConversionReport ConvertOmissionProbe(ExcelDocument document) {
        document.ToPdf(null, out OfficeConversionReport report).ToBytes();
        return report;
    }

    private static byte[] RewriteOmissionProbeWorksheet(byte[] package, Func<string, string> rewrite) {
        using var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.Entries.Single(item => item.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal));
            string name = entry.FullName, text;
            using (var reader = new StreamReader(entry.Open())) text = reader.ReadToEnd();
            string rewritten = rewrite(text);
            Assert.NotEqual(text, rewritten);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
            writer.Write(rewritten);
        }
        return stream.ToArray();
    }
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PicturesOfEmbeddedObjectsAreDrawnInEveryOutput(bool pictureBesideObject) {
        byte[] package;
        using (var source = CreateOmissionProbeWorkbook(sheet => sheet.AddComment(1, 1, "Note"))) {
            using var stream = new MemoryStream();
            source.Save(stream);
            package = stream.ToArray();
        }
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        package = RewriteOmissionProbeWorksheet(package, xml => {
            Assert.Contains("<legacyDrawing", xml);
            return xml.Replace("</worksheet>", "<oleObjects>" + (pictureBesideObject
                ? "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">" +
                  "<mc:Choice Requires=\"x14\"><oleObject progId=\"Package\" shapeId=\"1030\"><objectPr defaultSize=\"0\" r:id=\"rIdPicture\" xmlns:r=\"" + r + "\"><anchor>" +
                  "<from xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></from>" +
                  "<to xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></to>" +
                  "</anchor></objectPr></oleObject></mc:Choice><mc:Fallback><oleObject progId=\"Package\" shapeId=\"1030\"/></mc:Fallback></mc:AlternateContent>"
                : "<oleObject progId=\"Package\" shapeId=\"1030\"/>") + "</oleObjects></worksheet>");
        });
        using (var stream = new MemoryStream()) {
            stream.Write(package, 0, package.Length);
            using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
                using (Stream image = archive.CreateEntry("xl/media/object.png").Open()) image.Write(OmissionProbePng, 0, OmissionProbePng.Length);
                RewriteOmissionProbeEntry(archive, "[Content_Types].xml", text => text.Contains("Extension=\"png\"") ? text
                    : text.Replace("</Types>", "<Default Extension=\"png\" ContentType=\"image/png\"/></Types>"));
                string drawing = archive.Entries.Single(item => item.FullName.EndsWith(".vml", StringComparison.Ordinal)).FullName;
                string relation = "<Relationship Id=\"rIdPicture\" Type=\"" + r + "/image\" Target=\"/xl/media/object.png\"/>";
                if (pictureBesideObject) {
                    string relations = archive.Entries.Single(item => item.FullName.StartsWith("xl/worksheets/_rels/sheet", StringComparison.Ordinal)).FullName;
                    RewriteOmissionProbeEntry(archive, relations, text => text.Replace("</Relationships>", relation + "</Relationships>"));
                } else {
                    RewriteOmissionProbeEntry(archive, drawing, text => text.Replace("</xml>",
                        "<v:shape id=\"_x0000_s1030\" xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">" +
                        "<v:imagedata o:relid=\"rIdPicture\"/><x:ClientData ObjectType=\"Pict\"><x:Anchor>1, 0, 4, 0, 3, 0, 8, 0</x:Anchor></x:ClientData></v:shape>" +
                        // The anchor of another shape says nothing about the object.
                        "<v:oval id=\"_x0000_s1031\" xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><x:ClientData ObjectType=\"Pict\"><x:Anchor>0, 0, 0, 0, 1, 0, 1, 0</x:Anchor></x:ClientData></v:oval></xml>"));
                    int slash = drawing.LastIndexOf('/');
                    using var writer = new StreamWriter(archive.CreateEntry(drawing.Substring(0, slash) + "/_rels" + drawing.Substring(slash) + ".rels").Open());
                    writer.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + relation + "</Relationships>");
                }
            }
            package = stream.ToArray();
        }

        using var document = ExcelDocument.Load(new MemoryStream(package));
        byte[] pdf = document.ToPdf(null, out OfficeConversionReport report).ToBytes();
        using (PdfPigDocument read = PdfPigDocument.Open(new MemoryStream(pdf))) {
            var bounds = Assert.Single(read.GetPage(1).GetImages()).BoundingBox;
            Assert.Equal(4D * 15D * PrintedRowScale, bounds.Height, 1);
        }
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.EmbeddedObjectsOmitted);

        // Four rows of 20 pixels; the sheet has cells only in the first row, so the picture also extends the image.
        ExcelVisualImage drawn = Assert.Single(document.Sheets[0].CreateVisualSnapshot().Images);
        Assert.Equal(80D, drawn.Y, 0);
        Assert.Equal(80D, drawn.Height, 0);
        Assert.Contains("Embedded objects", document.ToHtml(), StringComparison.Ordinal);
    }

    [Fact]
    public void OverlappingObjectPicturesKeepTheirOrderAndHiddenOnesNeedTheirRowsShown() {
        byte[] package;
        using (var source = CreateOmissionProbeWorkbook(sheet => sheet.Cell(12, 1).Value(1))) {
            using var stream = new MemoryStream();
            source.Save(stream);
            package = stream.ToArray();
        }
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        // Excel 2010 and later wrap every object on its own.
        string Object(string name, int id, int fromRow, int toRow, long offset = 0) =>
            "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><mc:Choice Requires=\"x14\">" +
            $"<oleObject progId=\"{name}\" shapeId=\"{id}\"><objectPr defaultSize=\"0\" r:id=\"rIdPicture\" xmlns:r=\"{r}\"><anchor>" +
            $"<from xmlns:xdr=\"{xdr}\"><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{fromRow}</xdr:row><xdr:rowOff>{offset}</xdr:rowOff></from>" +
            $"<to xmlns:xdr=\"{xdr}\"><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{toRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor></objectPr></oleObject>" +
            $"</mc:Choice><mc:Fallback><oleObject progId=\"{name}\" shapeId=\"{id}\"/></mc:Fallback></mc:AlternateContent>";
        package = RewriteOmissionProbeWorksheet(package, xml => xml.Replace("<row r=\"12\"", "<row r=\"11\" hidden=\"1\"/><row r=\"12\"")
            .Replace("</worksheet>", "<oleObjects>" + Object("Below", 1030, 3, 6) + Object("Above", 1031, 4, 8) + Object("Hidden", 1032, 10, 11) + Object("Across", 1033, 9, 12) + Object("Far", 1034, 3, 6, long.MaxValue) + "</oleObjects></worksheet>"));
        using (var stream = new MemoryStream()) {
            stream.Write(package, 0, package.Length);
            using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
                using (Stream image = archive.CreateEntry("xl/media/object.png").Open()) image.Write(OmissionProbePng, 0, OmissionProbePng.Length);
                RewriteOmissionProbeEntry(archive, "[Content_Types].xml", text => text.Contains("Extension=\"png\"") ? text
                    : text.Replace("</Types>", "<Default Extension=\"png\" ContentType=\"image/png\"/></Types>"));
                using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/_rels/" + archive.Entries.Single(item => item.FullName.StartsWith("xl/worksheets/sheet", StringComparison.Ordinal)).Name + ".rels").Open());
                writer.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rIdPicture\" Type=\"" + r + "/image\" Target=\"/xl/media/object.png\"/></Relationships>");
            }
            package = stream.ToArray();
        }

        using var document = ExcelDocument.Load(new MemoryStream(package));
        Assert.Equal(new[] { "Below", "Above", "Across" }, document.Sheets[0].CreateVisualSnapshot().Images.Select(image => image.Name));
        // One with no place on the sheet is left out alone.
        Assert.Equal("Data!Far", document.Sheets[0].CreateVisualSnapshot().Diagnostics.Single(item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported).Location);
        ExcelVisualImage hidden = document.Sheets[0].CreateVisualSnapshot(new ExcelImageExportOptions { HiddenContent = ExcelHiddenContent.RowsAndColumns })
            .Images.Single(image => image.Name == "Hidden");
        Assert.Equal(20D, hidden.Height, 0);

        // An object that starts in hidden rows covers the visible rows it reaches, in the sheet and in a range below them.
        document.Sheets[0].RowHidden(10, true);
        ExcelRangeVisualInfo sheetImage = document.Sheets[0].CreateVisualSnapshot(), rangeImage = document.Sheets[0].Range("A12:D14").CreateVisualSnapshot();
        Assert.Equal(new[] { "Below", "Above", "Across" }, sheetImage.Images.Select(image => image.Name));
        Assert.Equal((0D, 20D), (Math.Round(rangeImage.Images.Single().Y), Math.Round(rangeImage.Images.Single().Height)));
        Assert.Equal(new[] { "Hidden" }, Omitted(sheetImage));
        Assert.Empty(Omitted(rangeImage));
        Assert.Equal(new[] { 45D, 60D, 15D }, PdfHeights(ExcelPdfWorksheetFeatures.All));
        document.Sheets[0].RowHidden(10, false);

        // Rows are 15 points high. The PDF measures the objects with the rows it shows.
        Assert.Equal(new[] { 45D, 60D, 30D }, PdfHeights(ExcelPdfWorksheetFeatures.All));
        Assert.Equal(new[] { 45D, 60D, 15D, 45D }, PdfHeights(ExcelPdfWorksheetFeatures.All & ~ExcelPdfWorksheetFeatures.HiddenRowsAndColumns));
        // The page lists the cells of hidden rows, and their objects with them.
        Assert.Contains(">Hidden</span>", document.ToHtml(), StringComparison.Ordinal);

        static string[] Omitted(ExcelRangeVisualInfo image) => image.Diagnostics.Where(item => item.Code == ExcelImageExportDiagnosticCodes.ImageAnchorHidden)
            .Select(item => item.Location!.Split('!')[1]).ToArray();
        double[] PdfHeights(ExcelPdfWorksheetFeatures features) {
            using PdfPigDocument read = PdfPigDocument.Open(new MemoryStream(document.ToPdf(new ExcelPdfExportOptions { WorksheetFeatures = features }).ToBytes()));
            return read.GetPages().SelectMany(page => page.GetImages()).Select(image => Math.Round(image.BoundingBox.Height / PrintedRowScale)).ToArray();
        }
    }

    private static void RewriteOmissionProbeEntry(ZipArchive archive, string name, Func<string, string> rewrite) {
        ZipArchiveEntry entry = archive.GetEntry(name)!;
        string text;
        using (var reader = new StreamReader(entry.Open())) text = reader.ReadToEnd();
        entry.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
        writer.Write(rewrite(text));
    }
}
