using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartFillsTests {
    private const string Stops = "<a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FFFFFF\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0E2841\"/></a:gs></a:gsLst>";
    private const string Circle = "<a:gradFill>" + Stops + "<a:path path=\"circle\"><a:fillToRect l=\"50000\" t=\"50000\" r=\"50000\" b=\"50000\"/></a:path></a:gradFill>";
    private const string Picture = "<a:blipFill><a:blip xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rIdFill\"/><a:srcRect l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><a:stretch><a:fillRect l=\"0\"/></a:stretch></a:blipFill>";

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, false, Circle, "<radialGradient")]
    [InlineData(OfficeChartType.ColumnClustered, false, Picture, "data:image/png")]
    [InlineData(OfficeChartType.Line, true, Circle, "<radialGradient")]
    [InlineData(OfficeChartType.Line, true, Picture, "data:image/png")]
    public void ChartsDrawStoredGradientsAndPictures(OfficeChartType kind, bool marker, string fill, string expected) {
        using var stream = new MemoryStream();
        using (PowerPointDocument document = PowerPointDocument.Create()) {
            document.AddSlide().AddChart(kind, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("S", new[] { 1D, 2D }) }));
            document.Save(stream);
        }
        using (var package = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry part = Assert.Single(package.Entries, entry => entry.FullName.Contains("/charts/chart") && entry.FullName.EndsWith(".xml"));
            string paint = "<c:spPr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" + fill + "</c:spPr>";
            string xml = Read(part);
            int series = xml.IndexOf("<c:ser>", StringComparison.Ordinal), name = xml.IndexOf("</c:tx>", series, StringComparison.Ordinal) + "</c:tx>".Length;
            int data = xml.IndexOf("<c:cat>", name, StringComparison.Ordinal);
            Write(package, part.FullName, xml.Remove(name, data - name).Insert(name, marker ? "<c:marker><c:symbol val=\"square\"/><c:size val=\"20\"/>" + paint + "</c:marker>"
                : paint + "<c:invertIfNegative val=\"0\"/>"));
            string folder = part.FullName.Substring(0, part.FullName.LastIndexOf('/')), relationships = folder + "/_rels/" + part.Name + ".rels";
            const string image = "<Relationship Id=\"rIdFill\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/fill.png\"/></Relationships>";
            Write(package, relationships, package.GetEntry(relationships) is { } existing ? Read(existing).Replace("</Relationships>", image)
                : "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + image);
            Write(package, "[Content_Types].xml", Read(package.GetEntry("[Content_Types].xml")!).Replace("</Types>", "<Override PartName=\"/ppt/media/fill.png\" ContentType=\"image/png\"/></Types>"));
            using Stream picture = package.CreateEntry("ppt/media/fill.png").Open();
            byte[] bytes = OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4), OfficeImageExportFormat.Png);
            picture.Write(bytes, 0, bytes.Length);
        }
        stream.Position = 0;
        using PowerPointDocument loaded = PowerPointDocument.Load(stream);

        OfficeImageExportResult result = Assert.Single(loaded.Slides[0].Charts).ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });

        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code is OfficeDiagnosticCodes.ChartApproximation or OfficeDiagnosticCodes.UnsupportedChart);
        Assert.Contains(expected, Encoding.UTF8.GetString(result.Bytes));
    }

    [Fact]
    public void TheChartAreaDrawsItsPatternInTheDefaultStyle() {
        using var stream = new MemoryStream();
        using (PowerPointDocument document = PowerPointDocument.Create()) {
            document.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("S", new[] { 1D }) }));
            document.Save(stream);
        }
        using (var package = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry part = Assert.Single(package.Entries, entry => entry.FullName.Contains("/charts/chart") && entry.FullName.EndsWith(".xml"));
            string xml = Read(part);
            int end = xml.IndexOf("</c:chart>", StringComparison.Ordinal) + "</c:chart>".Length;
            int old = xml.IndexOf("<c:spPr>", end, StringComparison.Ordinal);
            if (old >= 0) xml = xml.Remove(old, xml.IndexOf("</c:spPr>", old, StringComparison.Ordinal) + "</c:spPr>".Length - old);
            Write(package, part.FullName, xml.Insert(end, "<c:spPr><a:pattFill xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" prst=\"cross\"><a:fgClr><a:srgbClr val=\"C00000\"/></a:fgClr>" +
                "<a:bgClr><a:srgbClr val=\"FFFFFF\"/></a:bgClr></a:pattFill></c:spPr>"));
        }
        stream.Position = 0;
        using PowerPointDocument loaded = PowerPointDocument.Load(stream);

        OfficeImageExportResult result = Assert.Single(loaded.Slides[0].Charts).ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });

        Assert.Contains("data:image/png", Encoding.UTF8.GetString(result.Bytes));
    }

    private static string Read(ZipArchiveEntry entry) {
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    private static void Write(ZipArchive package, string name, string text) {
        package.GetEntry(name)?.Delete();
        using var writer = new StreamWriter(package.CreateEntry(name).Open());
        writer.Write(text);
    }
}
