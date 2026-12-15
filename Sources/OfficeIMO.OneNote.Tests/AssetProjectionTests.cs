using OfficeIMO.Drawing;
using OfficeIMO.OneNote.Html;
using OfficeIMO.OneNote.Markdown;
using OfficeIMO.OneNote.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.OneNote.Tests;

public sealed class AssetProjectionTests {
    [Fact]
    public void HtmlEmbedsImagesAndDrawsPositionedInkAsOneDrawingByDefault() {
        OneNoteSection section = LoadFixture();
        OneNotePage page = section.Pages[0];
        Assert.Equal(62, page.DirectContent.OfType<OneNoteInk>().Count());

        string html = section.ToHtml(new OneNoteHtmlExportOptions { HtmlOptions = { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } } }, out OfficeConversionReport report);

        Assert.Contains("<img src=\"data:image/jpeg;base64,/9j/", html);
        Assert.Equal(1, Count(html, "<img class=\"officeimo-onenote-ink\" src=\"data:image/svg+xml;base64,"));
        Assert.Contains("alt=\"Ink: Hello World\"", html);
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER");
    }

    [Fact]
    public void HtmlCanKeepPlaceholdersAndMarkdownEmbedsOnRequest() {
        OneNoteSection section = LoadFixture();

        string html = section.ToHtml(new OneNoteHtmlExportOptions { ProjectionOptions = { ImageExportMode = OfficeImageExportMode.Placeholder }, HtmlOptions = { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } } }, out OfficeConversionReport htmlReport);
        string plain = section.ToMarkdown().ToMarkdown();
        string embedded = section.ToMarkdown(new OneNoteMarkdownExportOptions { ImageExportMode = OfficeImageExportMode.Embedded }, out OfficeConversionReport markdownReport).ToMarkdown();

        Assert.Contains("<span class=\"officeimo-onenote-ink-placeholder\">[Ink: Hello World]</span>", html);
        Assert.Contains(htmlReport.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER");
        Assert.Contains("\\[Ink: Hello World\\]", plain);
        Assert.Contains("](data:image/jpeg;base64,/9j/", embedded);
        Assert.Contains("![Ink: Hello World](data:image/svg+xml;base64,", embedded);
        Assert.DoesNotContain(markdownReport.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_MARKDOWN_ASSET_PLACEHOLDER");
    }

    [Fact]
    public void SemanticPdfCarriesPicturesAndInkByDefault() {
        PdfDocumentConversionResult result = LoadFixture().ConvertToPdfWithEvidence(new OneNotePdfExportOptions(), default);
        PdfDocument loaded = PdfDocument.Load(new MemoryStream(result.ToBytes()));

        Assert.Single(loaded.Images.Extract());
        Assert.DoesNotContain("[Ink", loaded.ExtractText(), StringComparison.Ordinal);
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "unsupported-image");
    }

    [Fact]
    public void AssetResolverPlacesInkDrawings() {
        var placed = new List<OneNoteBinaryElement>();
        string markdown = LoadFixture().ToMarkdown(new OneNoteMarkdownExportOptions {
            AssetUriResolver = element => {
                placed.Add(element);
                return element is OneNoteInk ? "ink-" + placed.Count + ".svg" : null;
            }
        }).ToMarkdown();

        OneNoteInk drawing = Assert.Single(placed.OfType<OneNoteInk>().Distinct());
        Assert.Equal(62, drawing.Strokes.Count);
        Assert.Matches(@"!\[Ink: Hello World\]\(ink-\d+\.svg\)", markdown);
    }

    [Fact]
    public void MergedInkFollowsStrokeEditsBetweenExports() {
        OneNoteSection section = LoadFixture();
        OfficeInkStroke stroke = section.Pages[0].DirectContent.OfType<OneNoteInk>().First().Strokes[0];

        OneNoteInk first = ResolveDrawing(section);
        Assert.Same(first, ResolveDrawing(section));

        stroke.Color = OfficeColor.FromRgb(0x12, 0x34, 0x56);
        OneNoteInk edited = ResolveDrawing(section);

        Assert.NotSame(first, edited);
        Assert.Contains("#123456", edited.ToSvg(), StringComparison.OrdinalIgnoreCase);
    }

    private static OneNoteInk ResolveDrawing(OneNoteSection section) {
        OneNoteInk? drawing = null;
        section.ToMarkdown(new OneNoteMarkdownExportOptions {
            AssetUriResolver = element => {
                if (element is OneNoteInk ink) drawing = ink;
                return "drawing.svg";
            }
        }).ToMarkdown();
        return Assert.IsType<OneNoteInk>(drawing);
    }

    [Fact]
    public void InkSvgIsCroppedToStrokeBoundsInPoints() {
        var ink = new OneNoteInk();
        var stroke = new OfficeInkStroke { Width = 0.1, Height = 0.1, Color = OfficeColor.FromRgb(0x33, 0x66, 0x99) };
        stroke.AddPoint(1, 1).AddPoint(3, 1);
        ink.Ink.Add(stroke);

        string svg = ink.ToSvg();

        Assert.Contains("width=\"77.6pt\" height=\"5.6pt\"", svg);
        Assert.Contains("stroke=\"#336699\"", svg);
    }

    private static int Count(string value, string fragment) {
        int count = 0;
        for (int index = value.IndexOf(fragment, StringComparison.Ordinal); index >= 0; index = value.IndexOf(fragment, index + fragment.Length, StringComparison.Ordinal)) count++;
        return count;
    }

    private static OneNoteSection LoadFixture() => OneNoteSection.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "handwriting_recognition.one"));
}
