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
    public void DiagramWithoutACurrentStoredDrawing_IsLaidOutByItsDefinition(bool outdated) {
        using ExcelDocument document = Load(outdated
            ? CreateWorkbook(data: xml => xml.Replace("<a:t>Discover<", "<a:t>Explore<"))
            : CreateWorkbook(storesDrawing: false));

        OfficeImageExportResult png = document.Sheets[0].Range("A1:N20").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png });
        Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
        Assert.True(OfficeRasterImageDecoder.TryDecode(png.Bytes, out OfficeRasterImage? image));
        // The same places as in the stored drawing.
        Assert.Equal(Accent, image!.GetPixel(12, 160));
        Assert.Equal(Accent, image.GetPixel(785, 160));
        Assert.NotEqual(Accent, image.GetPixel(160, 160));
        var result = document.ConvertToPdfWithEvidence(Canvas());
        Assert.DoesNotContain(result.Warnings, warning => warning.Code is "worksheet-smart-art" or "worksheet-drawing-object");
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        Assert.Contains(outdated ? "Explore" : "Discover", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)), StringComparison.Ordinal);
    }

    [Fact]
    public void PictureInADiagramWithoutACurrentStoredDrawing_IsDrawn() {
        using var workbook = new MemoryStream();
        byte[] outdated = CreateWorkbook(data: xml => xml.Replace("<a:t>Discover<", "<a:t>Explore<"));
        workbook.Write(outdated, 0, outdated.Length);
        using (var package = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(workbook, true))
            DiagramPicture.AddToFirstBox(package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.DiagramDataParts.Single());
        using ExcelDocument document = Load(workbook.ToArray());

        OfficeImageExportResult png = Export(document, OfficeImageExportFormat.Png);

        Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
        Assert.True(OfficeRasterImageDecoder.TryDecode(png.Bytes, out OfficeRasterImage? image));
        Assert.Equal(DiagramPicture.Color, image!.GetPixel(12, 160));
        Assert.Equal(Accent, image.GetPixel(785, 160));
    }

    // Office writes only the text colour of the quick style into the stored drawing, here white, and shows that of the colours.
    [Theory]
    [InlineData("repeat", "FF0000", "0000FF")]
    [InlineData("span", "FF0000", "AA0055")]
    public void StoredDrawing_TakesItsTextColorsFromTheColorsOfTheDiagram(string method, string first, string second) {
        using ExcelDocument document = Load(CreateWorkbook(colors: xml => Regex.Replace(xml, "(<dgm:styleLbl name=\"node1\">.*?)<dgm:txFillClrLst[^>]*/>",
            $"$1<dgm:txFillClrLst meth=\"{method}\"><a:srgbClr val=\"FF0000\"/><a:srgbClr val=\"0000FF\"/></dgm:txFillClrLst>", RegexOptions.Singleline)));

        var result = document.ConvertToPdfWithEvidence(Canvas());

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        var letters = pdf.GetPage(1).Letters;
        string text = string.Concat(letters.Select(letter => letter.Value));
        Assert.Equal((first, second), (ColorOf("Disc"), ColorOf("Repr")));

        string ColorOf(string word) {
            (double red, double green, double blue) = letters[text.IndexOf(word, StringComparison.Ordinal)].Color.ToRGBValues();
            return OfficeColor.FromRgb((byte)Math.Round(red * 255D), (byte)Math.Round(green * 255D), (byte)Math.Round(blue * 255D)).ToRgbHex();
        }
    }

    [Fact]
    public void DiagramWithAnUnknownAlgorithm_IsReported() {
        using ExcelDocument document = Load(CreateWorkbook(storesDrawing: false, layout: xml => xml.Replace("type=\"lin\"", "type=\"later\"")));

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
        Assert.All(Steps, step => Assert.Contains(step, SvgText(svg), StringComparison.Ordinal));
        ExcelFeatureReport report = document.InspectFeatures();
        Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));
        Assert.Contains(report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport), detail => detail.Contains("shape geometry is not supported", StringComparison.Ordinal));
    }

    [Fact]
    public void ShapeOutsideTheFrameAndListLevelFormat_AreDrawnAsStored() {
        // The first box moves 40 pixels to the left of the frame, which starts in the second column.
        using ExcelDocument document = Load(CreateWorkbook(column: 1, drawing: xml => {
            string moved = Replace(xml, "<a:off x=\"[0-9]+\"", "<a:off x=\"-381000\"");
            string plain = Regex.Replace(moved, "<a:pPr.*?</a:pPr>", string.Empty, RegexOptions.Singleline);
            return Regex.Replace(plain, "(<a:rPr[^>]*?) sz=\"[0-9]+\"", "$1").Replace("<a:lstStyle/>",
                "<a:lstStyle><a:lvl1pPr><a:buChar char=\"\u25A0\"/><a:defRPr sz=\"900\"><a:solidFill><a:srgbClr val=\"FFC000\"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>");
        }));

        OfficeImageExportResult png = Export(document, OfficeImageExportFormat.Png);
        Assert.True(OfficeRasterImageDecoder.TryDecode(png.Bytes, out OfficeRasterImage? image));
        // The second column starts at 64 pixels, so the box starts at 24.
        Assert.Equal(Accent, image!.GetPixel(34, 160));
        OfficeImageExportResult svg = Export(document, OfficeImageExportFormat.Svg);
        Assert.Contains("\u25A0Discover", SvgText(svg), StringComparison.Ordinal);
        string markup = System.Text.Encoding.UTF8.GetString(svg.Bytes);
        Assert.Contains("#FFC000", markup, StringComparison.OrdinalIgnoreCase);
        // Nine points are twelve pixels.
        Assert.Contains("font-size=\"12\"", markup, StringComparison.Ordinal);
        Assert.DoesNotContain("font-size=\"24\"", markup, StringComparison.Ordinal);
    }

    [Fact]
    public void PathWithoutASize_IsInTheLengthsOfItsShape() {
        // Office writes the connectors of a diagram like this. The path covers the right half of the first box, which spans 0 to 154 and 134 to 226 pixels.
        const long middle = 77L * 9525L, right = 154L * 9525L, bottom = 92L * 9525L;
        using ExcelDocument document = Load(CreateWorkbook(drawing: xml =>
            new Regex("<a:prstGeom prst=\"roundRect\">.*?</a:prstGeom><a:solidFill>.*?</a:solidFill>", RegexOptions.Singleline).Replace(xml,
                $"<a:custGeom><a:avLst/><a:gdLst/><a:pathLst><a:path><a:moveTo><a:pt x=\"{middle}\" y=\"0\"/></a:moveTo><a:lnTo><a:pt x=\"{right}\" y=\"0\"/></a:lnTo>"
                + $"<a:lnTo><a:pt x=\"{right}\" y=\"{bottom}\"/></a:lnTo><a:lnTo><a:pt x=\"{middle}\" y=\"{bottom}\"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>"
                + "<a:solidFill><a:srgbClr val=\"00B050\"/></a:solidFill>", 1)));

        OfficeImageExportResult png = Export(document, OfficeImageExportFormat.Png);

        Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
        Assert.True(OfficeRasterImageDecoder.TryDecode(png.Bytes, out OfficeRasterImage? image));
        OfficeColor green = OfficeColor.FromRgb(0x00, 0xB0, 0x50);
        Assert.Equal(green, image!.GetPixel(147, 180));
        Assert.Equal(green, image.GetPixel(84, 140));
        Assert.NotEqual(green, image.GetPixel(30, 180));
    }

    [Theory]
    [InlineData(0, 200, 180, 290)]
    [InlineData(-50, 50, 150, 100)]
    public void PatternOfAPathThatLeavesItsShape_IsDrawnToTheEndOfThePath(int start, int end, int inside, int outside) {
        // The path covers the right half of the first box, which spans 0 to 154 and 134 to 226 pixels, and leaves it below or above.
        using ExcelDocument document = Load(CreateWorkbook(drawing: xml =>
            new Regex("<a:prstGeom prst=\"roundRect\">.*?</a:prstGeom><a:solidFill>.*?</a:solidFill>", RegexOptions.Singleline).Replace(xml,
                "<a:custGeom><a:avLst/><a:gdLst/><a:pathLst><a:path w=\"100\" h=\"100\"><a:moveTo><a:pt x=\"50\" y=\"" + start + "\"/></a:moveTo><a:lnTo><a:pt x=\"100\" y=\"" + start + "\"/></a:lnTo>"
                + "<a:lnTo><a:pt x=\"100\" y=\"" + end + "\"/></a:lnTo><a:lnTo><a:pt x=\"50\" y=\"" + end + "\"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>"
                + "<a:pattFill prst=\"pct50\"><a:fgClr><a:srgbClr val=\"00B050\"/></a:fgClr><a:bgClr><a:srgbClr val=\"00B050\"/></a:bgClr></a:pattFill>", 1)));

        OfficeImageExportResult png = Export(document, OfficeImageExportFormat.Png);
        Assert.True(OfficeRasterImageDecoder.TryDecode(png.Bytes, out OfficeRasterImage? image));
        OfficeColor green = OfficeColor.FromRgb(0x00, 0xB0, 0x50);
        foreach (int y in new[] { inside, outside }) {
            Assert.Equal(green, image!.GetPixel(140, y));
            Assert.NotEqual(green, image.GetPixel(30, y));
        }
        Assert.DoesNotContain(document.ConvertToPdfWithEvidence(Canvas()).Warnings, warning => warning.Code == "worksheet-smart-art");
    }

    [Fact]
    public void HiddenTextAndNumberedParagraph_AreNotDrawnAsPlainText() {
        // The list level hides the text of the first box and numbers it.
        using ExcelDocument document = Load(CreateWorkbook(drawing: xml => {
            string plain = Regex.Replace(xml, "<a:pPr.*?</a:pPr>", string.Empty, RegexOptions.Singleline);
            return Replace(plain, "<a:lstStyle/>", "<a:lstStyle><a:lvl1pPr><a:buAutoNum type=\"arabicPeriod\"/><a:defRPr><a:noFill/></a:defRPr></a:lvl1pPr></a:lstStyle>");
        }));

        OfficeImageExportResult png = Export(document, OfficeImageExportFormat.Png);
        Assert.Single(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
        Assert.True(OfficeRasterImageDecoder.TryDecode(png.Bytes, out OfficeRasterImage? image));
        // Nothing but the fill shows in the middle of the first box, where its text is.
        for (int y = 150; y < 210; y++) {
            for (int x = 20; x < 134; x++) Assert.Equal(Accent, image!.GetPixel(x, y));
        }
        Assert.Single(document.ConvertToPdfWithEvidence(Canvas()).Warnings, warning => warning.Code == "worksheet-smart-art");
    }

    [Fact]
    public void StoredTextScaleAndHiddenShape_AreKept() {
        using ExcelDocument document = Load(CreateWorkbook(drawing: xml => {
            string scaled = Regex.Replace(xml, "<a:normAutofit[^>]*/>|<a:noAutofit/>", "<a:normAutofit fontScale=\"50000\" lnSpcReduction=\"20000\"/>");
            return Regex.Replace(scaled, "<dsp:sp [^>]*>(?:(?!</dsp:sp>).)*<a:t>Represent</a:t>", shape => Replace(shape.Value, "<dsp:cNvPr ", "<dsp:cNvPr hidden=\"1\" "), RegexOptions.Singleline);
        }));

        OfficeImageExportResult svg = Export(document, OfficeImageExportFormat.Svg);
        string markup = System.Text.Encoding.UTF8.GetString(svg.Bytes);
        // The text is stored in 22 points, which are 29.333 pixels.
        Assert.Contains("font-size=\"14.667\"", markup, StringComparison.Ordinal);
        Assert.DoesNotContain("font-size=\"29.333\"", markup, StringComparison.Ordinal);
        Assert.Contains("Discover", SvgText(svg), StringComparison.Ordinal);
        Assert.DoesNotContain("Represent", SvgText(svg), StringComparison.Ordinal);
    }

    [Fact]
    public void TurnedFrame_TurnsTheDiagram() {
        using ExcelDocument document = Load(CreateWorkbook(rotation: 10800000, drawing: xml => Replace(xml, "prst=\"roundRect\"", "prst=\"ellipse\"")));

        Assert.True(OfficeRasterImageDecoder.TryDecode(Export(document, OfficeImageExportFormat.Png).Bytes, out OfficeRasterImage? image));
        // The first box, now an ellipse without corners, is the last one after half a turn.
        Assert.Equal(Accent, image!.GetPixel(8, 142));
        Assert.NotEqual(Accent, image.GetPixel(791, 142));
        Assert.Equal(Accent, image.GetPixel(785, 180));
    }

    [Theory]
    [InlineData("x=\"99999999999999999999\"", 0)]
    [InlineData("picture", 4)]
    [InlineData("text", 3)]
    public void DamagedPartOfTheStoredDrawing_IsReportedWithoutFailingTheExport(string damage, int drawnSteps) {
        string text = damage == "text" ? new string('x', 100_001) : "Discover";
        using ExcelDocument document = Load(CreateWorkbook(
            data: xml => xml.Replace("<a:t>Discover<", "<a:t>" + text + "<"),
            drawing: xml => {
                xml = xml.Replace("<a:t>Discover<", "<a:t>" + text + "<");
                return damage switch {
                    "text" => xml,
                    // The part of the picture is empty. The text of the box is a shape of its own.
                    "picture" => new Regex("(<dsp:spPr>.*?</a:prstGeom>)<a:solidFill>.*?</a:solidFill>", RegexOptions.Singleline).Replace(xml,
                        "$1<a:blipFill><a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"picture\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>", 1),
                    _ => Replace(xml, "<a:off x=\"[0-9]+\"", "<a:off " + damage)
                };
            }));

        OfficeImageExportResult svg = Export(document, OfficeImageExportFormat.Svg);
        Assert.Single(svg.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported);
        Assert.Equal(drawnSteps, Steps.Count(step => SvgText(svg).Contains(step)));
        var result = document.ConvertToPdfWithEvidence(Canvas());
        Assert.Single(result.Warnings, warning => warning.Code == "worksheet-smart-art");
    }

    private static string Replace(string xml, string pattern, string replacement) => new Regex(pattern).Replace(xml, replacement, 1);

    private static OfficeImageExportResult Export(ExcelDocument document, OfficeImageExportFormat format) =>
        document.Sheets[0].Range("A1:N20").ToImage(new ExcelImageExportOptions { Format = format });

    // Words break where the fonts of the machine make them, so only the text without its lines is the same everywhere.
    private static string SvgText(OfficeImageExportResult svg) => Regex.Replace(System.Text.Encoding.UTF8.GetString(svg.Bytes), "<[^>]*>|\\s", string.Empty);

    private static ExcelPdfExportOptions Canvas() => new() { WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas };

    private static ExcelDocument Load(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook, writable: false));

    // The diagram and its drawing were written by PowerPoint. Excel stores the same parts below a worksheet drawing.
    internal static byte[] CreateWorkbook(bool storesDrawing = true, Func<string, string>? data = null, Func<string, string>? drawing = null, Func<string, string>? layout = null, Func<string, string>? colors = null, int column = 0, int rotation = 0) {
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
            Write("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/>"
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
                + $"<xdr:from><xdr:col>{column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx=\"7620000\" cy=\"2667000\"/>"
                + $"<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Process\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm rot=\"{rotation}\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
                + "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\"><dgm:relIds xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" "
                + $"xmlns:r=\"{relationships}\" r:dm=\"data\" r:lo=\"layout\" r:qs=\"quickStyle\" r:cs=\"colors\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>");
            Write("xl/drawings/_rels/drawing1.xml.rels", $"<Relationships {packageRelationships}>"
                + string.Concat(parts.Select(part => $"<Relationship Id=\"{part.Name}\" Type=\"{part.Type}\" Target=\"../diagrams/{part.Name}1.xml\"/>")) + "</Relationships>");
            Write("xl/diagrams/_rels/drawing1.xml.rels", $"<Relationships {packageRelationships}><Relationship Id=\"picture\" Type=\"{relationships}/image\" Target=\"../media/image1.png\"/></Relationships>");
            Write("xl/media/image1.png", string.Empty);
            foreach (var part in parts) {
                string xml = Read(source.Entries.Single(entry => Regex.IsMatch(entry.FullName, $"^ppt/diagrams/{part.Name}[0-9]*\\.xml$")).FullName);
                if (part.Name == "data") {
                    xml = Regex.Replace(xml, "relId=\"[^\"]*\"", "relId=\"drawing\"");
                    xml = data?.Invoke(xml) ?? xml;
                }
                if (part.Name == "layout") xml = layout?.Invoke(xml) ?? xml;
                if (part.Name == "colors") xml = colors?.Invoke(xml) ?? xml;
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
