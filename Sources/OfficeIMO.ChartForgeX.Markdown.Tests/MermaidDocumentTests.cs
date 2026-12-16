using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using global::ChartForgeX.Diagnostics;
using global::ChartForgeX.Markup;
using global::ChartForgeX.Raster;
using global::ChartForgeX.Themes;
using OfficeIMO.ChartForgeX.Markdown;
using OfficeIMO.Markdown;
using OfficeIMO.Drawing;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.MarkdownRenderer;
using StaticMarkdownRenderer = OfficeIMO.MarkdownRenderer.MarkdownRenderer;
using OfficeIMO.Markup;
using OfficeIMO.Markup.PowerPoint;
using OfficeIMO.Markup.Word;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.ChartForgeX.Markdown.Tests;

public sealed class MermaidDocumentTests {
    private const string Fence = "```mermaid title=\"Approval flow\"\nflowchart LR\nA[Request] --> B[Approved]\n```";

    [Fact]
    public void NestedFencesBecomeImagesWhileCaptionsAndFailedSourceRemain() {
        string source = "# Report\n\n> ```mermaid title=\"Approval flow\"\n> flowchart LR\n> A --> B\n> ```\n\n```csharp\nthrow;\n```\n\n```mermaid\nnot-a-diagram\n```";
        var document = MarkdownDocument.Parse(source);
        var fences = document.DescendantObjectsOfType<CodeBlock>().ToArray();
        fences[0].Caption = "Request approval";
        var failed = fences.Single(block => block.Content == "not-a-diagram");
        var diagnostics = new List<MarkupDiagnostic>();

        MermaidMarkdownAdapter.Materialize(document, diagnostic: diagnostics.Add);

        var image = Assert.Single(document.DescendantObjectsOfType<ImageBlock>());
        Assert.Equal("Request approval", image.Caption);
        Assert.Equal("Approval flow", image.PlainAltText);
        Assert.Same(failed, document.DescendantObjectsOfType<CodeBlock>().Single(block => block.Language == "mermaid"));
        Assert.Contains(document.DescendantObjectsOfType<CodeBlock>(), block => block.Language == "csharp");
        var error = Assert.Single(diagnostics, item => item.Severity == VisualDiagnosticSeverity.Error);
        Assert.True(error.Line >= failed.SourceSpan!.Value.StartLine);
    }

    [Fact]
    public void WordAndPdfEmbedTheRenderedImageAndPreserveCaption() {
        var document = MarkdownDocument.Parse("# Report\n\n" + Fence);
        document.DescendantObjectsOfType<CodeBlock>().Single().Caption = "Request approval";
        MermaidMarkdownAdapter.Materialize(document, OfficeImageExportFormat.Png);
        var image = Assert.Single(document.DescendantObjectsOfType<ImageBlock>());
        var png = Convert.FromBase64String(image.Path.Substring(image.Path.IndexOf(',') + 1));

        using var word = document.ToWord(new MarkdownWordExportOptions { ImageLayout = { FitMode = WordMarkdownImageFitMode.ContextContentWidth } });
        AssertWordImageFitsContent(word);
        using var stream = new MemoryStream();
        word.Save(stream);
        stream.Position = 0;
        using var package = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var media = Assert.Single(package.Entries, entry => entry.FullName.EndsWith(".png", StringComparison.OrdinalIgnoreCase));
        using var mediaStream = media.Open();
        using var copy = new MemoryStream();
        mediaStream.CopyTo(copy);
        Assert.Equal(png, copy.ToArray());
        using var xmlReader = new StreamReader(package.GetEntry("word/document.xml")!.Open());
        var xml = XDocument.Parse(xmlReader.ReadToEnd());
        Assert.Contains("Request approval", xml.Root!.Value);
        Assert.Contains(xml.Descendants().Attributes("descr"), value => value.Value == image.PlainAltText);

        using var convertedPdf = document.ToPdf();
        byte[] pdf = convertedPdf.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        var text = Encoding.ASCII.GetString(pdf);
        Assert.StartsWith("%PDF-", text);
        Assert.Contains("/Subtype /Image", text);
        Assert.DoesNotContain("flowchart LR", text);
    }

    [Fact]
    public void DarkMermaidTimelineAndInvalidSequenceSurviveWordSerialization() {
        const string source = "# Report\n\n" +
            "```mermaid\n---\ntitle: Delivery timeline\nconfig:\n  theme: dark\n---\ntimeline\n2026 : Rollout\n```\n\n" +
            "```mermaid\nsequenceDiagram\nAlice->>Bob: Request\nloop Retry\nBob-->>Alice: Response\n```";
        var diagnostics = new List<MarkupDiagnostic>();
        var document = MarkdownDocument.Parse(source);
        MermaidMarkdownAdapter.Materialize(document, OfficeImageExportFormat.Png, diagnostics.Add);

        var error = Assert.Single(diagnostics, item => item.Severity == VisualDiagnosticSeverity.Error);
        Assert.Equal(16, error.Line);

        using var word = document.ToWord(new MarkdownWordExportOptions { ImageLayout = { FitMode = WordMarkdownImageFitMode.ContextContentWidth } });
        using var stream = new MemoryStream();
        word.Save(stream);
        stream.Position = 0;
        using var package = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);

        using var picture = Assert.Single(package.Entries, entry => entry.FullName.EndsWith(".png", StringComparison.OrdinalIgnoreCase)).Open();
        using var pictureBytes = new MemoryStream();
        picture.CopyTo(pictureBytes);
        var pixels = RasterImageDecoder.Decode(pictureBytes.ToArray()).Pixels;
        var darkSurface = VisualTheme.Graphite().Resolve(global::ChartForgeX.ThemeMode.Dark).ElevatedSurface;
        int darkSurfacePixels = Enumerable.Range(0, pixels.Length / 4).Count(index =>
            pixels[index * 4] == darkSurface.R && pixels[index * 4 + 1] == darkSurface.G &&
            pixels[index * 4 + 2] == darkSurface.B && pixels[index * 4 + 3] == 255);
        Assert.True(darkSurfacePixels > pixels.Length / 8, "The dark surface should cover most of the saved timeline image.");

        using var xmlReader = new StreamReader(package.GetEntry("word/document.xml")!.Open());
        var xml = XDocument.Parse(xmlReader.ReadToEnd());
        Assert.Contains(xml.Descendants().Attributes("descr"), value => value.Value == "Delivery timeline");
        Assert.Contains("loop Retry", xml.Root!.Value);
        Assert.Contains("Bob-->>Alice: Response", xml.Root.Value);
    }

    [Fact]
    public void DefaultSvgGivesWordAVectorPictureWithPngFallbackAndPdfVectorContent() {
        var document = MarkdownDocument.Parse("# Report\n\n" + Fence);
        MermaidMarkdownAdapter.Materialize(document);
        var image = Assert.Single(document.DescendantObjectsOfType<ImageBlock>());
        Assert.StartsWith("data:image/svg+xml;base64,", image.Path, StringComparison.Ordinal);

        using var word = document.ToWord(new MarkdownWordExportOptions { ImageLayout = { FitMode = WordMarkdownImageFitMode.ContextContentWidth } });
        using var stream = new MemoryStream();
        word.Save(stream);
        stream.Position = 0;
        using var package = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        Assert.Contains(package.Entries, entry => entry.FullName.EndsWith(".svg", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(package.Entries, entry => entry.FullName.EndsWith(".png", StringComparison.OrdinalIgnoreCase));

        using var pdfStream = new MemoryStream();
        var report = document.SaveAsPdf(pdfStream);
        byte[] pdf = pdfStream.ToArray();
        Assert.DoesNotContain("/Subtype /Image", Encoding.ASCII.GetString(pdf));
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == "unsupported-image");
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, false)]
    [InlineData(true, true)]
    public void WordMarkupEmbedsTransformedImagesAndHonorsResourcePolicy(bool allowed, bool oversized) {
        var reader = MarkdownLoadOptions.CreateOfficeIMOProfile();
        reader.DocumentTransforms.Add(MermaidMarkdownAdapter.CreateTransform());
        var parsed = OfficeMarkupParser.Parse(Fence + "\n_Request approval_", new OfficeMarkupParserOptions {
            Profile = OfficeMarkupProfile.Document,
            MarkdownOptions = reader
        });
        using var word = parsed.Document.ToWord(new MarkupWordExportOptions {
            AllowDataUriImages = allowed,
            MaxDataUriImageBytes = oversized ? 1 : 16L * 1024 * 1024
        });
        if (allowed && !oversized) {
            AssertWordImageFitsContent(word);
            Assert.Contains(word.Paragraphs, paragraph => paragraph.Text == "Request approval");
        } else {
            Assert.Empty(word.Images);
            Assert.Contains(word.Paragraphs, paragraph => paragraph.Text.Contains("Approval flow"));
            Assert.DoesNotContain(word.Paragraphs, paragraph => paragraph.Text.Contains("data:image"));
        }
    }

    [Fact]
    public void StaticHtmlIsDeterministicAndIsolatesRepeatedSvgDocuments() {
        var diagnostics = new List<MarkupDiagnostic>();
        var options = new MarkdownRendererOptions();
        MermaidMarkdownAdapter.ConfigureHtml(options, diagnostics.Add);
        MermaidMarkdownAdapter.ConfigureHtml(options, diagnostics.Add);
        string source = "# Report\n\n" + Fence + "\n_Approval caption_\n\n" + Fence + "\n\n```mermaid\nnot-a-diagram\n```";

        string html = StaticMarkdownRenderer.RenderBodyHtml(source, options);

        Assert.False(options.Mermaid.Enabled);
        var matches = Regex.Matches(html, "src=\"data:image/svg\\+xml;base64,([^\"]+)\"");
        Assert.Equal(2, matches.Count);
        foreach (Match match in matches) {
            string svg = Encoding.UTF8.GetString(Convert.FromBase64String(match.Groups[1].Value));
            var root = XDocument.Parse(svg).Root!;
            Assert.Equal("svg", root.Name.LocalName);
            Assert.DoesNotContain(root.Descendants(), element => element.Name.LocalName == "script");
        }
        Assert.Contains("alt=\"Approval flow\"", html);
        Assert.Contains("<div class=\"caption\">Approval caption</div>", html);
        Assert.Contains("language-mermaid", html);
        Assert.DoesNotContain("<script", html);
        var error = Assert.Single(diagnostics, item => item.Severity == VisualDiagnosticSeverity.Error);
        int invalidLine = source.Substring(0, source.IndexOf("not-a-diagram", StringComparison.Ordinal)).Count(character => character == '\n') + 1;
        Assert.Equal(invalidLine, error.Line);
        Assert.Equal(html, StaticMarkdownRenderer.RenderBodyHtml(source, options));
    }

    [Theory]
    [InlineData("# Report\n\n", "")]
    [InlineData("@slide title=\"Report\"\n\n", "")]
    [InlineData("~~~~officeimo-slide\ntitle=\"Report\"\n\n", "\n~~~~")]
    public void PowerPointUsesTheReaderTransformInsidePresentationAuthoring(string prefix, string suffix) {
        var reader = MarkdownLoadOptions.CreateOfficeIMOProfile();
        reader.DocumentTransforms.Add(MermaidMarkdownAdapter.CreateTransform());
        var parsed = OfficeMarkupParser.Parse(prefix + Fence + "\n_Request approval_" + suffix, new OfficeMarkupParserOptions {
            Profile = OfficeMarkupProfile.Presentation,
            MarkdownOptions = reader
        });
        var image = Assert.Single(parsed.Document.DescendantsAndSelf().OfType<OfficeMarkupImageBlock>());
        Assert.Equal("Request approval", image.Caption);
        using var presentation = parsed.Document.ToPowerPoint();
        var picture = Assert.Single(presentation.Slides.SelectMany(slide => slide.Shapes).OfType<PowerPointImage>());
        Assert.Equal(image.Alt, picture.AltText);
        Assert.Equal("Approval flow", picture.AltText);
        var png = Convert.FromBase64String(image.Source.Substring(image.Source.IndexOf(',') + 1));
        Assert.Equal(png, picture.ToBytes());
        Assert.True(OfficeImageReader.TryValidateContent(png, null, out var info));
        Assert.Equal(info.Width / (double)info.Height, picture.Width.ToInches() / picture.Height.ToInches(), precision: 4);
        var caption = Assert.Single(presentation.Slides.SelectMany(slide => slide.TextBoxes), text => text.Text == "Request approval");
        Assert.True(caption.Top.ToInches() >= picture.Top.ToInches() + picture.Height.ToInches());
        using var stream = new MemoryStream();
        presentation.Save(stream);
        stream.Position = 0;
        using var package = new ZipArchive(stream, ZipArchiveMode.Read);
        // The diagram is stored once; an SVG diagram also carries its PNG fallback picture.
        var media = package.Entries.Where(entry => entry.FullName.StartsWith("ppt/media/", StringComparison.Ordinal)).ToArray();
        Assert.Single(media, entry => {
            using var source = entry.Open();
            using var buffer = new MemoryStream();
            source.CopyTo(buffer);
            return buffer.ToArray().SequenceEqual(png);
        });
        Assert.InRange(media.Length, 1, 2);
    }

    [Fact]
    public void PowerPointImageCaptionFollowsExplicitPlacement() {
        var rendered = MermaidMarkdownAdapter.Materialize(MarkdownDocument.Parse(Fence))
            .DescendantObjectsOfType<ImageBlock>().Single();
        var markup = new OfficeMarkupDocument(OfficeMarkupProfile.Presentation);
        markup.Blocks.Add(new OfficeMarkupImageBlock(rendered.Path, rendered.PlainAltText) {
            Caption = "Request approval",
            Placement = new OfficeMarkupPlacement { X = "3", Y = "2", Width = "4", Height = "1" }
        });
        using var presentation = markup.ToPowerPoint();
        var caption = Assert.Single(presentation.Slides.SelectMany(slide => slide.TextBoxes), text => text.Text == "Request approval");
        Assert.Equal(3, caption.Left.ToInches(), precision: 4);
        Assert.Equal(3.12, caption.Top.ToInches(), precision: 4);
        Assert.Equal(4, caption.Width.ToInches(), precision: 4);
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(true, true, false)]
    [InlineData(true, false, true)]
    public void PowerPointRejectsDisabledOversizedAndMismatchedEmbeddedImages(bool allowed, bool oversized, bool mismatched) {
        var document = MermaidMarkdownAdapter.Materialize(MarkdownDocument.Parse(Fence));
        var rendered = document.DescendantObjectsOfType<ImageBlock>().Single();
        var markup = new OfficeMarkupDocument(OfficeMarkupProfile.Presentation);
        markup.Blocks.Add(new OfficeMarkupImageBlock(mismatched
            ? rendered.Path.Replace("image/svg+xml", "image/png") : rendered.Path, "Diagram"));
        using var presentation = markup.ToPowerPoint(new MarkupPowerPointExportOptions {
            IncludeDataUriImages = allowed,
            MaxDataUriImageBytes = oversized ? 1 : 16L * 1024 * 1024
        });
        Assert.Empty(presentation.Slides.SelectMany(slide => slide.Shapes).OfType<PowerPointImage>());
        using var stream = new MemoryStream();
        presentation.Save(stream);
        stream.Position = 0;
        using var package = new ZipArchive(stream, ZipArchiveMode.Read);
        Assert.DoesNotContain(package.Entries, entry => entry.FullName.StartsWith("ppt/media/", StringComparison.Ordinal));
        using var slideReader = new StreamReader(package.Entries.Single(entry => entry.FullName.StartsWith("ppt/slides/", StringComparison.Ordinal) && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).Open());
        string slideXml = slideReader.ReadToEnd();
        Assert.Contains("Diagram", slideXml);
        Assert.DoesNotContain("data:image", slideXml);
    }

    [Theory]
    [InlineData("EvotecLogo.png", "image/png")]
    [InlineData("Kulek.jpg", "image/jpeg")]
    public void EmbeddedImagesRequireCompleteMatchingContentWithinTheExactByteBudget(string file, string mime) {
        byte[] bytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Images", file));
        string uri = "data:" + mime + ";base64," + Convert.ToBase64String(bytes);
        Assert.True(OfficeImageReader.TryReadBase64DataUri(uri, bytes.Length, out var decoded, out _));
        Assert.Equal(bytes, decoded);
        Assert.False(OfficeImageReader.TryReadBase64DataUri(uri, bytes.Length - 1, out _, out _));
        string wrongMime = mime == "image/png" ? "image/jpeg" : "image/png";
        Assert.False(OfficeImageReader.TryReadBase64DataUri(uri.Replace(mime, wrongMime), bytes.Length, out _, out _));
        Assert.False(OfficeImageReader.TryReadBase64DataUri("data:" + mime + ";base64," + Convert.ToBase64String(bytes.Take(24).ToArray()), bytes.Length, out _, out _));
        var markup = new OfficeMarkupDocument(OfficeMarkupProfile.Presentation);
        markup.Blocks.Add(new OfficeMarkupImageBlock(uri, "Embedded image"));
        using var presentation = markup.ToPowerPoint();
        Assert.Equal(bytes, Assert.Single(presentation.Slides.SelectMany(slide => slide.Shapes).OfType<PowerPointImage>()).ToBytes());
        markup.Profile = OfficeMarkupProfile.Document;
        using var word = markup.ToWord();
        AssertWordImageFitsContent(word);
    }

    private static void AssertWordImageFitsContent(OfficeIMO.Word.WordDocument document) {
        var image = Assert.Single(document.Images);
        var section = document.Sections.First();
        double available = ((double)checked((uint?)(section.PageSetup.Size.Width?.ToTwips()))!.Value - (double)checked((uint)(section.PageSetup.Margins.Left.GetValueOrDefault().ToTwips())) - (double)checked((uint)(section.PageSetup.Margins.Right.GetValueOrDefault().ToTwips()))) / 15;
        Assert.InRange(image.Width!.Value.ToPixels(), 1, available + 0.001);
    }

    [Fact]
    public void PowerPointSourceFallbackRetainsTheAuthoredDiagram() {
        var markup = new OfficeMarkupDocument(OfficeMarkupProfile.Presentation);
        markup.Blocks.Add(new OfficeMarkupDiagramBlock("mermaid", "flowchart LR\nA --> B"));
        using var presentation = markup.ToPowerPoint(new MarkupPowerPointExportOptions { MermaidDiagramsAsImages = false });
        using var stream = new MemoryStream();
        presentation.Save(stream);
        stream.Position = 0;
        using var package = new ZipArchive(stream, ZipArchiveMode.Read);
        using var reader = new StreamReader(package.Entries.Single(entry => entry.FullName.StartsWith("ppt/slides/", StringComparison.Ordinal) && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).Open());
        Assert.Contains("A --> B", XDocument.Parse(reader.ReadToEnd()).Root!.Value);
    }
}
