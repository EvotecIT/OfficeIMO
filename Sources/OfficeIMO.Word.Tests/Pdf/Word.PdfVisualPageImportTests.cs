using OfficeIMO.Pdf.Word;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;
using OfficeWordDocument = OfficeIMO.Word.WordDocument;

namespace OfficeIMO.Tests;

public sealed class PdfVisualPageImportTests {
    [Theory]
    [InlineData(0)] [InlineData(1)] [InlineData(2)]
    public void ForegroundImageCoversOverlappingLaterContent(int contentKind) {
        var raster = new OfficeIMO.Drawing.OfficeRasterImage(240, 320, OfficeIMO.OfficeColor.White);
        byte[] png = OfficeIMO.Drawing.OfficeRasterImageEncoder.Encode(raster, OfficeIMO.Drawing.OfficeImageExportFormat.Png);
        using OfficeWordDocument word = OfficeWordDocument.Create();
        word.Sections[0].PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(240D); word.Sections[0].PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(320D);
        using var stream = new MemoryStream(png);
        var image = word.AddParagraph().AddImage(stream, "foreground.png", OfficeIMO.OfficeLength.Pixels(320), OfficeIMO.OfficeLength.Pixels(426.6666666667), options: new OfficeIMO.Word.WordImageOptions { Wrapping = OfficeIMO.Word.WordImageTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = OfficeIMO.Word.WordHorizontalRelativePosition.Page;
        image.VerticalPositionRelativeFrom = OfficeIMO.Word.WordVerticalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(0); image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(0);
        if (contentKind == 1) word.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Covered content";
        else if (contentKind == 2) {
            byte[] colored = OfficeIMO.Drawing.OfficeRasterImageEncoder.Encode(new OfficeIMO.Drawing.OfficeRasterImage(20,20,OfficeIMO.OfficeColor.Black), OfficeIMO.Drawing.OfficeImageExportFormat.Png);
            using var coloredStream = new MemoryStream(colored);
            word.AddParagraph().AddImage(coloredStream, "later.png", OfficeIMO.OfficeLength.Pixels(20), OfficeIMO.OfficeLength.Pixels(20));
            word.AddParagraph("Covered content");
        }
        else word.AddParagraph("Covered content");
        var pdf = word.ToPdf();
        Assert.Contains("Covered", pdf.Reader.Text());
        var rendered = pdf.Render.Pages(new PdfCore.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = PdfCore.PdfPageSelection.From(1).ToPageSelector() });
        Assert.True(OfficePngReader.TryDecode(rendered[0].Bytes, out var actual));
        Assert.True(actual!.GetPixels().All(value => value == 255), "Opaque white foreground must cover later text and table strokes.");
    }

    [Fact]
    public void VisualPagesPreserveSelectedPageOrderGeometryAndRenderedImages() {
        PdfCore.PdfDocument source = Create();
        var options = new PdfWordExportOptions {
            Mode = WordPdfImportMode.VisualPages, PageImages = { Scale = 0.75 },
            ReadOptions = new PdfCore.PdfLoadOptions { PageSelection = PdfCore.PdfPageSelection.From(2, 1) }
        };
        PdfWordConversionResult result = source.ConvertToWordWithEvidence(options);
        using OfficeWordDocument document = result.Value;
        Assert.True(result.HasLoss);
        Assert.Contains(result.Report.Warnings, warning => warning.Code == "visual-pages-not-editable");
        using var stream = new MemoryStream(document.ToBytes());
        using WordprocessingDocument package = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator().Validate(package));
        var sizes = package.MainDocumentPart!.Document.Descendants<PageSize>().ToArray();
        Assert.Equal(2, sizes.Length);
        Assert.Equal(6400U, sizes[0].Width!.Value);
        Assert.Equal(4800U, sizes[0].Height!.Value);
        Assert.Equal(4800U, sizes[1].Width!.Value);
        Assert.Equal(6400U, sizes[1].Height!.Value);
        byte[][] images = package.MainDocumentPart.ImageParts.Select(part => {
            using Stream content = part.GetStream(); using var bytes = new MemoryStream();
            content.CopyTo(bytes); return bytes.ToArray();
        }).ToArray();
        Assert.Equal(2, images.Length);
        var expected = source.Render.Pages(new PdfCore.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = options.ReadOptions.PageSelection.ToPageSelector() });
        Assert.All(expected, page => Assert.Contains(images, bytes => bytes.SequenceEqual(page.Bytes!)));
        Assert.Empty(package.MainDocumentPart.Document.Descendants<Text>());
    }

    [Fact]
    public void VisualPagesScopeOutlineWarningsToSelectedPages() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions { CreateOutlineFromHeadings = true })
            .Paragraph(paragraph => paragraph.AddText("Selected first page"))
            .PageBreak()
            .H1("Excluded second-page outline")
            .ToBytes();
        PdfCore.PdfDocument source = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(pdf));
        PdfCore.PdfDocumentInfo sourceInfo = source.Inspect();
        Assert.Single(sourceInfo.Outlines);
        Assert.Equal(2, sourceInfo.Outlines[0].PageNumber);
        var options = PdfWordExportOptions.CreateVisualPages();
        options.PageImages.Scale = 0.75;
        options.ReadOptions = new PdfCore.PdfLoadOptions {
            PageSelection = PdfCore.PdfPageSelection.From(1)
        };

        PdfWordConversionResult result = source.ConvertToWordWithEvidence(options);

        using (result.Value) {
            Assert.DoesNotContain(result.Report.Warnings, static warning =>
                warning.Code == "pdf-outline-hierarchy-not-reconstructed");
        }
    }

    [Theory]
    [InlineData(false)] [InlineData(true)]
    public async Task StreamSaveOverloadsHonorVisualPageModeAndLeaveStreamOpen(bool asynchronous) {
        PdfCore.PdfDocument source = Create();
        var options = PdfWordExportOptions.CreateVisualPages(); options.PageImages.Scale = 0.75;
        using var output = new MemoryStream();
        if (asynchronous) await source.SaveAsWordAsync(output, options); else source.SaveAsWord(output, options);
        Assert.True(output.CanWrite);
        output.Position = 0;
        using WordprocessingDocument package = WordprocessingDocument.Open(output, false);
        Assert.Equal(2, package.MainDocumentPart!.ImageParts.Count());
        Assert.Empty(new OpenXmlValidator().Validate(package));
    }

    [Fact]
    public void VisualWordRoundTripRetainsPageCountSizesAndFullPageImagePlacement() {
        PdfCore.PdfDocument source = Create();
        using OfficeWordDocument word = source.ToWord(new PdfWordExportOptions { Mode = WordPdfImportMode.VisualPages, PageImages = { Scale = 0.75 } });
        using var serialized = new MemoryStream(word.ToBytes());
        using OfficeWordDocument reopened = OfficeWordDocument.Load(serialized);
        PdfCore.PdfDocument result = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(reopened.ToPdf().ToBytes()));
        Assert.Equal(2, result.Inspect().PageCount);
        var placements = result.Images.Placements().OrderBy(image => image.PageNumber).ToArray();
        Assert.Equal(2, placements.Length);
        for (int index = 0; index < placements.Length; index++) {
            var sourceDrawing = source.Render.Drawing(index + 1);
            var resultDrawing = result.Render.Drawing(index + 1);
            Assert.Equal(sourceDrawing.Width, resultDrawing.Width, 3);
            Assert.Equal(sourceDrawing.Height, resultDrawing.Height, 3);
            Assert.Equal(0, placements[index].X, 3);
            Assert.Equal(0, placements[index].Y, 3);
            Assert.Equal(sourceDrawing.Width, placements[index].Width, 3);
            Assert.Equal(sourceDrawing.Height, placements[index].Height, 3);
            var renderOptions = new PdfCore.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = PdfCore.PdfPageSelection.From(index + 1).ToPageSelector() };
            Assert.True(OfficePngReader.TryDecode(source.Render.Pages(renderOptions)[0].Bytes, out var expected));
            Assert.True(OfficePngReader.TryDecode(result.Render.Pages(renderOptions)[0].Bytes, out var actual));
            Assert.Equal(expected!.GetPixels(), actual!.GetPixels());
        }
    }

    [Fact]
    public void PageAnchoredImageUsesPhysicalOffsetsWithoutConsumingItsHeightInFlow() {
        byte[] png = Create().Render.Pages(new PdfCore.PdfImageExportOptions { Scale = 36 / 96D, PageSelector = PdfCore.PdfPageSelection.From(1).ToPageSelector() })[0].Bytes!;
        using OfficeWordDocument word = OfficeWordDocument.Create();
        word.Sections[0].PageSetup.Size.Width = global::OfficeIMO.OfficeLength.Points(240D);
        word.Sections[0].PageSetup.Size.Height = global::OfficeIMO.OfficeLength.Points(320D);
        using var source = new MemoryStream(png);
        var image = word.AddParagraph().AddImage(source, "page.png", OfficeIMO.OfficeLength.Pixels(60), OfficeIMO.OfficeLength.Pixels(80), options: new OfficeIMO.Word.WordImageOptions { Wrapping = OfficeIMO.Word.WordImageTextWrapping.InFrontOfText });
        image.HorizontalPositionRelativeFrom = OfficeIMO.Word.WordHorizontalRelativePosition.Page;
        image.VerticalPositionRelativeFrom = OfficeIMO.Word.WordVerticalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(30 * 12700);
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(40 * 12700);
        word.AddParagraph("Flow text stays present");
        var result = word.ConvertToPdfWithEvidence();
        var pdf = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Value.ToBytes()));
        var placement = Assert.Single(pdf.Images.Placements());
        Assert.Equal(30, placement.X, 3);
        Assert.Equal(220, placement.Y, 3);
        Assert.Equal(45, placement.Width, 3);
        Assert.Equal(60, placement.Height, 3);
        Assert.Contains("Flow text stays present", pdf.Reader.Text().Replace("\r", string.Empty).Replace("\n", " "));
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "native-anchored-image-flowed");

        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(-20 * 12700);
        var fallback = word.ConvertToPdfWithEvidence();
        Assert.NotEmpty(fallback.ToBytes());
        Assert.Contains(fallback.Warnings, warning => warning.Code == "native-anchored-image-clipped");
        var clipped = Assert.Single(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(fallback.ToBytes())).Images.Placements());
        Assert.Equal(-20D, clipped.X, 3);
    }

    [Fact]
    public void VisualPagesRequireOriginalPdfInsteadOfSilentlyUsingSemanticReconstruction() {
        PdfCore.PdfDocument source = Create();
        Assert.Throws<NotSupportedException>(() => (source.Read().ConvertToWordWithEvidence(PdfWordExportOptions.CreateVisualPages())).Value);
        Assert.Throws<ArgumentOutOfRangeException>(() => source.ToWord(new PdfWordExportOptions { Mode = (WordPdfImportMode)99 }));
    }

    [Theory]
    [InlineData(WordPdfImportMode.EditableContent)] [InlineData(WordPdfImportMode.VisualPages)]
    public void PageLimitAppliesToEveryImportMode(WordPdfImportMode mode) {
        PdfCore.PdfDocument source = Create();

        Assert.Throws<InvalidOperationException>(() => source.ToWord(new PdfWordExportOptions { Mode = mode, MaxPages = 1 }));
        using OfficeWordDocument word = source.ToWord(new PdfWordExportOptions {
            Mode = mode, MaxPages = 1,
            ReadOptions = new PdfCore.PdfLoadOptions { PageSelection = PdfCore.PdfPageSelection.From(2) }
        });
        Assert.Single(word.Sections);
    }

    [Fact]
    public void EditableImportClampsTheFigureDensityInsteadOfRejectingIt() {
        PdfCore.PdfDocument source = Create();
        var options = new PdfWordExportOptions { PageImages = { Scale = 4 } };

        using (OfficeWordDocument editable = source.ToWord(options)) Assert.NotEmpty(editable.Paragraphs);
        options.Mode = WordPdfImportMode.VisualPages;
        options.PageImages.Scale = 0.5;
        using OfficeWordDocument word = source.ToWord(options);
        Assert.Equal(2, word.Sections.Count);
    }

    [Fact]
    public void SavesHonorFileConflictAndTheOutputByteLimit() {
        PdfCore.PdfDocument source = Create();
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pdf-word-" + Guid.NewGuid().ToString("N") + ".docx");
        try {
            File.WriteAllBytes(path, new byte[] { 1, 2, 3 });
            Assert.Throws<OfficeConversionException>(() =>
                source.SaveAsWord(path, new PdfWordExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
            Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(path));

            using var output = new MemoryStream();
            Assert.Throws<OfficeConversionException>(() =>
                source.SaveAsWord(output, new PdfWordExportOptions { MaxOutputBytes = 1024 }));
            Assert.Equal(0, output.Length);

            using var reused = new MemoryStream();
            reused.Write(new byte[1_000_000], 0, 1_000_000);
            source.SaveAsWord(reused);
            Assert.Equal(0, reused.Position);
            Assert.True(reused.Length < 1_000_000);

            string docPath = Path.ChangeExtension(path, ".doc");
            try {
                source.SaveAsWord(docPath);
                Assert.Equal(new byte[] { 0xD0, 0xCF, 0x11, 0xE0 }, File.ReadAllBytes(docPath).Take(4).ToArray());
            } finally {
                File.Delete(docPath);
            }
        } finally {
            File.Delete(path);
        }
    }

    private static PdfCore.PdfDocument Create() => PdfCore.PdfDocument.Create(compose => {
        compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(240), global::OfficeIMO.OfficeLength.Points(320)).Content(content => content.Item(item => item.Paragraph(text => text.AddText("First page")))));
        compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(320), global::OfficeIMO.OfficeLength.Points(240)).Content(content => content.Item(item => item.Paragraph(text => text.AddText("Second page")))));
    });
}
