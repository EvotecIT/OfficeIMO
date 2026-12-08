using System.Buffers.Binary;
using System.Data;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Word;
using OfficeIMO.Rtf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string HeaderPictureLink = "https://example.test/locations%20map";
    private const string FooterPictureLink = "https://example.test/contact?branch=3&area=2";
    private const string HeaderPictureHint = "Open the location map";
    private const string FooterPictureHint = "Contact the warehouse";

    [Fact]
    public void NativeRepositoryPicturesKeepTheirEmbeddedBitmapsAndIndependentClickTargets() {
        using var native = NativeRepositoryPictures();
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, "First shipment");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml | ReportOutputs.FixedHtml
            | ReportOutputs.Docx | ReportOutputs.Rtf | ReportOutputs.LayoutXlsx).Prepare(options).Run();
        var images = Assert.Single(result.Pages).Items.OfType<PlacedReportImage>().ToArray();
        Assert.Collection(images,
            header => { Assert.Equal(new ReportRectangle(30, 12, 30, 12), header.Rectangle); Assert.Equal(EmbeddedBitmap(), header.Bytes); },
            footer => { Assert.Equal(new ReportRectangle(15, 75, 60, 15), footer.Rectangle); Assert.Equal(RepositoryFooterBitmap(), footer.Bytes); });

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var reopened = PdfDocument.Load(pdf.ToArray());
        var links = Assert.Single(reopened.Pages).GetLinkAnnotations();
        Assert.Equal(new (string?, string?)[] { (HeaderPictureLink, HeaderPictureHint), (FooterPictureLink, FooterPictureHint) },
            links.OrderByDescending(link => link.Y1).Select(link => (link.Uri, link.Contents)));

        using var flow = new MemoryStream();
        result.SaveAsFlowHtml(flow);
        flow.Position = 0;
        var anchors = XDocument.Load(flow).Descendants("a").ToArray();
        Assert.Equal(new[] { HeaderPictureLink, FooterPictureLink }, anchors.Select(a => a.Attribute("href")?.Value));
        Assert.Equal(new[] { HeaderPictureHint, FooterPictureHint }, anchors.Select(a => a.Element("img")?.Attribute("alt")?.Value));
        Assert.Equal("width:30pt;aspect-ratio:30 / 12;object-fit:fill", anchors[0].Element("img")?.Attribute("style")?.Value);
        using var fixedView = new MemoryStream();
        result.SaveAsFixedHtml(fixedView);
        fixedView.Position = 0;
        var fixedLinks = XDocument.Load(fixedView).Descendants("a").ToArray();
        Assert.Equal(new[] { HeaderPictureLink, FooterPictureLink }, fixedLinks.Select(a => a.Attribute("href")?.Value));
        Assert.Equal(new[] { HeaderPictureHint, FooterPictureHint }, fixedLinks.Select(a => a.Element("img")?.Attribute("alt")?.Value));

        using var workbook = new MemoryStream();
        result.SaveAsLayoutXlsx(workbook, OfficeConversionLossPolicy.Allow, CancellationToken.None);
        AssertDrawingLinks(workbook, "xl/drawings/drawing1.xml", "xl/drawings/_rels/drawing1.xml.rels");
        using var docx = new MemoryStream();
        result.SaveAsDocx(docx, OfficeConversionLossPolicy.Allow);
        docx.Position = 0;
        using (var word = OfficeIMO.Word.WordDocument.Load(docx)) {
            var pictureLinks = word.HyperLinks;
            Assert.Equal(new[] { HeaderPictureLink, FooterPictureLink }, pictureLinks.Select(link => link.Uri?.OriginalString));
            Assert.Equal(new[] { HeaderPictureHint, FooterPictureHint }, pictureLinks.Select(link => link.Tooltip));
            Assert.All(pictureLinks, link => Assert.NotNull(Assert.Single(link.Runs).Image));
        }
        using var rtf = new MemoryStream();
        result.SaveAsRtf(rtf, OfficeConversionLossPolicy.Allow);
        rtf.Position = 0;
        var fields = RtfDocument.Load(rtf).Document.Blocks.OfType<RtfParagraph>().SelectMany(paragraph => paragraph.Inlines)
            .OfType<RtfField>().ToArray();
        Assert.Equal(new[] { HeaderPictureLink, FooterPictureLink }, fields.Select(field => field.Hyperlink?.OriginalString));
        Assert.Equal(new[] { HeaderPictureHint, FooterPictureHint }, fields.Select(field => field.HyperlinkField?.ScreenTip));
        Assert.All(fields, field => Assert.Single(field.Result.Inlines.OfType<RtfImage>()));

        using var editable = new MemoryStream();
        var strict = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, editable));
        Assert.Equal(2, strict.Report.Diagnostics.Count(issue => issue.Code == "RDL_EXPORT_CRYSTAL_REPOSITORY_IMAGE"));
        Assert.Equal(0, editable.Length);
        RdlReport.Save(definition, editable, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(editable);
        var ns = xml.Root!.Name.Namespace;
        Assert.Equal(new[] { "=\"" + HeaderPictureLink + "\"", "=\"" + FooterPictureLink + "\"" },
            xml.Descendants(ns + "Image").Select(picture => Assert.Single(picture.Descendants(ns + "Hyperlink")).Value));
        Assert.Equal("REPORT_PNG_HYPERLINK", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Png)).Code);
    }

    [Theory]
    [InlineData(true, false, false, "Repository-linked object")]
    [InlineData(false, true, false, "referenced print resource")]
    [InlineData(false, false, true, "embedded report picture")]
    public void NativeRepositoryPicturesRequireTheCorrectReferenceAndAnEmbeddedBitmap(
        bool wrongHeaderFlag, bool missingFooterImage, bool truncateFooterImage, string diagnostic) {
        using var native = NativeRepositoryPictures(wrongHeaderFlag, missingFooterImage, truncateFooterImage);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 200);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains(diagnostic, failure.Message);
        Assert.Equal(ReportOutputs.TabularXlsx, definition.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    private static void AssertDrawingLinks(Stream artifact, string drawingPart, string relationshipPart) {
        artifact.Position = 0;
        using var package = new ZipArchive(artifact, ZipArchiveMode.Read, leaveOpen: true);
        using var drawingStream = package.GetEntry(drawingPart)!.Open();
        using var relationStream = package.GetEntry(relationshipPart)!.Open();
        var drawing = XDocument.Load(drawingStream);
        var relationships = XDocument.Load(relationStream);
        XNamespace drawingNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var clicks = drawing.Descendants(drawingNs + "hlinkClick").ToArray();
        Assert.Equal(new[] { HeaderPictureHint, FooterPictureHint }, clicks.Select(click => click.Attribute("tooltip")?.Value));
        Assert.Equal(new[] { HeaderPictureLink, FooterPictureLink }, clicks.Select(click =>
            Assert.Single(relationships.Root!.Elements(), relationship => (string?)relationship.Attribute("Id") ==
                (string?)click.Attribute(relNs + "id") && (string?)relationship.Attribute("TargetMode") == "External").Attribute("Target")?.Value));
    }

    private static MemoryStream NativeRepositoryPictures(bool wrongHeaderFlag = false, bool missingFooterImage = false,
        bool truncateFooterImage = false) {
        const string enterprise = "eor://fixtures.example.test/AX8eZe698gcvjm7PAdUR1ab";
        const string osca = "osca:iiop://fixtures.example.test;SCHEMA=\"mor://Crystal Repository/{63b4645b-c36d-4cce-b978-d9664d61f150};VERSION=1\"";
        byte[] header = NativeRepositoryPicture(enterprise, wrongHeaderFlag ? 1 : 0, HeaderPictureLink, HeaderPictureHint,
            ordinal: 1, left: 400, top: 40, width: 600, height: 240, scaleX: 500, scaleY: 800);
        byte[] footer = NativeRepositoryPicture(osca, 1, FooterPictureLink, FooterPictureHint,
            ordinal: 2, left: 100, top: 0, width: 1200, height: 300, scaleX: 1000, scaleY: 1000);
        byte[] content = [.. Record(0x0064, Word(11), new byte[5], Name("Numbered shipments")),
            .. DeclarativeDefinition(includeSavedDataSelection: false),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                reportHeaderBands: [(600, header, false)], pageFooterObject: footer)];
        byte[] footerBitmap = RepositoryFooterBitmap();
        if (truncateFooterImage) {
            int pixelOffset = BinaryPrimitives.ReadInt32LittleEndian(footerBitmap.AsSpan(10, 4));
            footerBitmap = footerBitmap.Take(pixelOffset).ToArray();
        }
        return BlankSectionReport(content, [new OfficeCompoundStream("Embedding 1/CONTENTS", EmbeddedBitmap()),
            .. missingFooterImage ? [] : new[] { new OfficeCompoundStream("Embedding 2/CONTENTS", footerBitmap) }]);
    }

    private static byte[] RepositoryFooterBitmap() =>
        OfficeRasterImageEncoder.Encode(new OfficeRasterImage(80, 20, new OfficeColor(25, 82, 147)), OfficeImageExportFormat.Bmp);

    private static byte[] NativeRepositoryPicture(string repository, int flag, string link, string hint, int ordinal, int left,
        int top, int width, int height, int scaleX, int scaleY) => [
        .. Record(0x00af, Record(0x00ae, Record(0x009e, Dword(width), Dword(height), new byte[8], Name("Warehouse picture"),
            Dword(-1), Record(0x0151), Record(0x0165), Name(repository), Dword(flag), Dword(0), Dword(1), [0], Dword(-1), Dword(-1)),
            Dword(0)), Dword(0)),
        .. Record(0x00be, Word(left), Word(top)),
        .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), new byte[4], Name(string.Empty), Name(link),
            Word(0), Name(string.Empty), Dword(1), Name(hint), new byte[7]), UnsetTextReferences(14)),
        .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1), Dword(20), [1], new byte[11]), UnsetTextReferences(11)),
        .. Record(0x0009, new byte[8], Dword(scaleX), Dword(scaleY), new byte[16]),
        .. Record(0x00bd, Dword(ordinal), [0, 0, 0, 0, 0, 1]), .. Record(0x00b0)
    ];
}
