using OfficeIMO.PowerPoint;
using OfficeIMO.Reader;
using OfficeIMO.Reader.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

[Collection("ReaderRegistryNonParallel")]
public sealed class ReaderPowerPointExtractionTests {
    [Theory]
    [InlineData("pptx", false)]
    [InlineData("ppt", true)]
    [InlineData("pot", true)]
    [InlineData("pps", true)]
    public void RichExtractionHasPptxAndPptPathStreamParity(
        string extension, bool binary) {
        string path = Path.Combine(Path.GetTempPath(),
            Guid.NewGuid().ToString("N") + "." + extension);
        try {
            byte[] bytes = CreateRichPresentation(binary);
            File.WriteAllBytes(path, bytes);

            OfficeDocumentReadResult pathResult =
                OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(path);
            using var stream = new MemoryStream(bytes, writable: false);
            OfficeDocumentReadResult streamResult =
                OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(stream,
                    "reader-contract." + extension);
            ReaderDetectionResult pathDetection =
                OfficeIMO.Reader.Tests.ReaderTestReaders.All.Detect(path);
            ReaderDetectionResult streamDetection =
                OfficeIMO.Reader.Tests.ReaderTestReaders.All.Detect(bytes,
                    "reader-contract." + extension);

            AssertPowerPointRichExtraction(pathResult);
            AssertPowerPointRichExtraction(streamResult);
            Assert.Equal(pathResult.Markdown, streamResult.Markdown);
            Assert.Equal(ReaderInputKind.PowerPoint, pathDetection.Kind);
            Assert.Equal(ReaderInputKind.PowerPoint, streamDetection.Kind);
            Assert.Contains("officeimo.powerpoint.shape-model",
                pathResult.CapabilitiesUsed);
            Assert.Contains("officeimo.powerpoint.shape-model",
                streamResult.CapabilitiesUsed);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void ExtensionlessBinaryPowerPointUsesCompoundContentDetection() {
        byte[] bytes = CreateRichPresentation(binary: true);
        string path = Path.Combine(Path.GetTempPath(),
            Guid.NewGuid().ToString("N"));
        try {
            File.WriteAllBytes(path, bytes);
            ReaderDetectionResult byteDetection =
                OfficeIMO.Reader.Tests.ReaderTestReaders.All.Detect(bytes);
            ReaderDetectionResult pathDetection =
                OfficeIMO.Reader.Tests.ReaderTestReaders.All.Detect(path);
            using var stream = new MemoryStream(bytes, writable: false);
            OfficeDocumentReadResult streamResult =
                OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(stream);
            OfficeDocumentReadResult pathResult =
                OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(path);

            foreach (ReaderDetectionResult detection in new[] {
                         byteDetection, pathDetection
                     }) {
                Assert.Equal(ReaderInputKind.PowerPoint, detection.Kind);
                Assert.Equal(ReaderInputKind.PowerPoint,
                    detection.ContentKind);
                Assert.Equal("application/vnd.ms-powerpoint",
                    detection.MediaType);
                Assert.Contains("container:ole-powerpoint-presentation",
                    detection.Evidence);
            }
            AssertPowerPointRichExtraction(streamResult);
            AssertPowerPointRichExtraction(pathResult);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task AsyncCompoundDetectionHonorsCancellationAfterPrefixRead() {
        byte[] bytes = CreateRichPresentation(binary: true);
        using var cancellation = new CancellationTokenSource();
        using var stream = new CancelAfterAsyncReadStream(bytes,
            cancellation.Cancel);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.DetectAsync(stream,
                "extensionless-upload", cancellationToken:
                cancellation.Token));

        Assert.True(stream.ReadCount >= 1);
        Assert.Equal(0, stream.Position);
    }

    [Fact]
    public void RichExtractionRecursesThroughGroupsInDrawingOrder() {
        byte[] bytes;
        using (PowerPointDocument presentation =
               PowerPointDocument.Create()) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("Before group");
            PowerPointTextBox groupedText =
                slide.AddTextBox("Grouped paragraph");
            PowerPointTable groupedTable = slide.AddTable(2,1);
            groupedTable.GetCell(0, 0).Text = "Header";
            groupedTable.GetCell(1, 0).Text = "Grouped cell";
            slide.GroupShapes(new PowerPointShape[] {
                groupedText,
                groupedTable
            }, "Content group");
            slide.AddTextBox("After group");
            bytes = presentation.ToBytes();
        }

        OfficeDocumentReadResult result =
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(
                new MemoryStream(bytes, writable: false),
                "grouped-content.pptx");

        int before = result.Blocks.ToList().FindIndex(block =>
            block.Text == "Before group");
        int groupedTextIndex = result.Blocks.ToList().FindIndex(block =>
            block.Text == "Grouped paragraph");
        int groupedTableIndex = result.Blocks.ToList().FindIndex(block =>
            block.Kind == "table"
            && block.Text.Contains("Grouped cell", StringComparison.Ordinal));
        int after = result.Blocks.ToList().FindIndex(block =>
            block.Text == "After group");
        Assert.True(before < groupedTextIndex
            && groupedTextIndex < groupedTableIndex
            && groupedTableIndex < after);
        Assert.Contains("Grouped paragraph", result.Markdown ?? string.Empty,
            StringComparison.Ordinal);
        Assert.Contains("Grouped cell", result.Markdown ?? string.Empty,
            StringComparison.Ordinal);
        Assert.Contains(result.Tables, table => table.Rows
            .SelectMany(static row => row)
            .Contains("Grouped cell", StringComparer.Ordinal));
    }

    [Fact]
    public void RichExtractionCitesSlideCoordinatesForShapesInsideMovedRotatedGroups() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox target = slide.AddTextBox("Quarterly totals",
            OfficeLength.Points(20), OfficeLength.Points(30), OfficeLength.Points(20), OfficeLength.Points(10));
        target.Paragraphs[0].Runs[0].Hyperlink("https://example.test/totals");
        PowerPointTextBox innerFrame = slide.AddTextBox("Inner frame",
            OfficeLength.Points(10), OfficeLength.Points(20), OfficeLength.Points(50), OfficeLength.Points(30));
        PowerPointGroupShape inner = slide.GroupShapes(new PowerPointShape[] { target, innerFrame });
        inner.Bounds = new OfficeRect(OfficeLength.Points(40), OfficeLength.Points(50),
            OfficeLength.Points(100), OfficeLength.Points(60));

        PowerPointTextBox outerFrame = slide.AddTextBox("Outer frame",
            OfficeLength.Points(30), OfficeLength.Points(40), OfficeLength.Points(120), OfficeLength.Points(80));
        PowerPointGroupShape outer = slide.GroupShapes(new PowerPointShape[] { inner, outerFrame });
        outer.Bounds = new OfficeRect(OfficeLength.Points(200), OfficeLength.Points(100),
            OfficeLength.Points(240), OfficeLength.Points(240));
        outer.HorizontalFlip = true;
        outer.Rotation = 90D;

        using var stream = new MemoryStream(presentation.ToBytes(), writable: false);
        OfficeDocumentReadResult result = OfficeIMO.Reader.Tests.ReaderTestReaders.PowerPoint().ReadDocument(stream, "group-bounds.pptx");
        OfficeDocumentBlock block = Assert.Single(result.Blocks, block => block.Text == "Quarterly totals");
        OfficeDocumentLink link = Assert.Single(result.Links, link => link.Uri == "https://example.test/totals");
        Assert.Equal(1, block.Location?.Slide);
        Assert.Equal(1, link.Location?.Slide);
        // The inner transform places the target at (60, 70) with size (40, 20). The outer scale and offset
        // produce (260, 190, 80, 60), then flip and rotate around the slide-space group center (320, 220).
        foreach (OfficeDocumentRegion? region in new[] { block.Region, link.Region }) {
            Assert.NotNull(region);
            Assert.Equal(290D, region.X, 6);
            Assert.Equal(200D, region.Y, 6);
            Assert.Equal(60D, region.Width, 6);
            Assert.Equal(80D, region.Height, 6);
        }
    }

    [Theory]
    [InlineData(ReaderProjection.Full)]
    [InlineData(ReaderProjection.TextAndMetadata)]
    [InlineData(ReaderProjection.Text)]
    public void ExcludingHiddenSlidesPreservesOriginalSlideNumbersAcrossProjections(ReaderProjection projection) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointSlide first = presentation.AddSlide();
        first.AddTextBox("First public slide");
        PowerPointSlide hidden = presentation.AddSlide();
        hidden.AddTextBox("Hidden board slide");
        hidden.Notes.Text = "Hidden board notes";
        hidden.Hidden = true;
        byte[] png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNgYAAAAAMAASsJTYQAAAAASUVORK5CYII=");
        using var imageStream = new MemoryStream(png, writable: false);
        hidden.AddImage(imageStream);
        PowerPointSlide last = presentation.AddSlide();
        last.AddTextBox("Last public slide");
        var formatOptions = new ReaderPowerPointOptions { IncludeHiddenSlides = false, IncludeSpeakerNotes = false, IncludeHiddenShapes = false };
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddPowerPointHandler(formatOptions).Build();

        using var stream = new MemoryStream(presentation.ToBytes(), writable: false);
        OfficeDocumentReadResult result = reader.ReadDocument(stream, "visible-slides.pptx", new ReaderOptions { Projection = projection });

        Assert.Equal(new int?[] { 1, 3 }, result.Chunks.Select(chunk => chunk.Location.Slide).Distinct());
        Assert.Contains("First public slide", result.GetText(), StringComparison.Ordinal);
        Assert.Contains("Last public slide", result.GetText(), StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden board", result.GetText(), StringComparison.Ordinal);
        if (projection == ReaderProjection.Text) {
            Assert.Contains("officeimo.reader.powerpoint.streamed-text", result.CapabilitiesUsed);
        } else {
            Assert.Equal(new int?[] { 1, 3 }, result.Pages.Select(page => page.Number));
            Assert.Empty(result.Assets);
        }

        if (projection == ReaderProjection.Full) {
            OfficeDocumentReadResult inspected = reader.ReadDocument(stream, "visible-slides.pptx", new ReaderOptions {
                Inspection = new ReaderInspectionOptions { IncludeVisibility = true, IncludePackageContent = false }
            });
            Assert.Contains(inspected.Metadata, entry => entry.Category == OfficeDocumentInspectionCategories.Visibility
                && entry.Location?.Slide == 2 && entry.Value == "hidden");
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InternalRunHyperlinksBecomeMarkdownSlideLinks(bool binary) {
        byte[] bytes;
        using (PowerPointDocument presentation =
               PowerPointDocument.Create()) {
            PowerPointSlide source = presentation.AddSlide();
            PowerPointSlide target = presentation.AddSlide();
            PowerPointTextBox link = source.AddTextBox("Open ");
            link.Paragraphs[0].AddText("destination")
                .Hyperlink(target, "Jump to destination");
            target.AddTitle("Destination",
                left: global::OfficeIMO.OfficeLength.Emus(540000),
                top: global::OfficeIMO.OfficeLength.Emus(360000),
                width: global::OfficeIMO.OfficeLength.Emus(7200000),
                height: global::OfficeIMO.OfficeLength.Emus(700000));
            bytes = binary
                ? presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt })
                : presentation.ToBytes();
        }

        OfficeDocumentReadResult result =
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(
                new MemoryStream(bytes, writable: false),
                binary ? "internal-link.ppt" : "internal-link.pptx");

        Assert.Contains("[destination](<#slide-2>)",
            result.Markdown ?? string.Empty, StringComparison.Ordinal);
        Assert.Contains(result.Links, link => link.Uri == "#slide-2"
            && link.Text == "destination");
    }

    [Fact]
    public void TableContractKeepsPptxAndPptSemanticParity() {
        byte[] pptxBytes;
        byte[] pptBytes;
        using (PowerPointDocument presentation =
               PowerPointDocument.Create()) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("Before table");
            PowerPointTable table = slide.AddTable(2,2);
            table.FirstRow = true;
            table.CellBorders(PowerPointTableCellBorders.All, OfficeColor.Parse("BFBFBF"),
                width: global::OfficeIMO.OfficeLength.Points(0.5D));
            table.GetCell(0, 0).Text = "Region";
            table.GetCell(0, 1).Text = "Revenue";
            table.GetCell(1, 0).Text = "North";
            table.GetCell(1, 0).Paragraphs[0].Runs[0].Hyperlink(
                "https://example.test/north");
            table.GetCell(1, 1).Text = "120";
            slide.AddTextBox("After table");

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            pptxBytes = presentation.ToBytes();
            pptBytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        }

        OfficeDocumentReadResult pptxResult =
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(
                new MemoryStream(pptxBytes, writable: false),
                "reader-table.pptx");
        OfficeDocumentReadResult pptResult =
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(
                new MemoryStream(pptBytes, writable: false),
                "reader-table.ppt");

        foreach (OfficeDocumentReadResult result in new[] {
                     pptxResult, pptResult
                 }) {
            ReaderTable semanticTable = Assert.Single(result.Tables);
            Assert.Equal(new[] { "Region", "Revenue" },
                semanticTable.Columns);
            Assert.Single(semanticTable.Rows);
            Assert.Equal(new[] { "North", "120" },
                semanticTable.Rows[0]);
            Assert.Contains("[North](<https://example.test/north>)",
                result.Markdown ?? string.Empty, StringComparison.Ordinal);
            Assert.Contains(result.Links, link =>
                link.Uri == "https://example.test/north"
                && link.Text == "North");
        }

        int pptxBefore = pptxResult.Blocks.ToList().FindIndex(block =>
            block.Text == "Before table");
        int pptxTable = pptxResult.Blocks.ToList().FindIndex(block =>
            block.Kind == "table");
        int pptxAfter = pptxResult.Blocks.ToList().FindIndex(block =>
            block.Text == "After table");
        Assert.True(pptxBefore < pptxTable && pptxTable < pptxAfter);

        int pptBefore = pptResult.Blocks.ToList().FindIndex(block =>
            block.Text == "Before table");
        int pptTable = pptResult.Blocks.ToList().FindIndex(block =>
            block.Kind == "table");
        int pptAfter = pptResult.Blocks.ToList().FindIndex(block =>
            block.Text == "After table");
        Assert.True(pptBefore < pptTable && pptTable < pptAfter);
    }

    [Fact]
    public void RichNumberingRestartsAtPlainAndParentBoundaries() {
        byte[] bytes;
        using (PowerPointDocument presentation =
               PowerPointDocument.Create()) {
            PowerPointTextBox text = presentation.AddSlide()
                .AddTextBox(string.Empty);
            text.SetNumberedList(new[] { "Before one", "Before two" });
            text.AddParagraph("Plain boundary").ClearBullet();
            PowerPointParagraph restarted = text.AddParagraph("After one");
            restarted.Numbered(
                PowerPointNumberingScheme.ArabicPeriod);
            PowerPointParagraph parentOne = text.AddParagraph("Parent one");
            parentOne.Numbered(
                PowerPointNumberingScheme.ArabicPeriod);
            PowerPointParagraph childOne = text.AddParagraph("Child one");
            childOne.Numbered(
                PowerPointNumberingScheme.ArabicPeriod);
            childOne.Level = 1;
            PowerPointParagraph parentTwo = text.AddParagraph("Parent two");
            parentTwo.Numbered(
                PowerPointNumberingScheme.ArabicPeriod);
            PowerPointParagraph childTwo = text.AddParagraph("Child restart");
            childTwo.Numbered(
                PowerPointNumberingScheme.ArabicPeriod);
            childTwo.Level = 1;
            presentation.Slides[0].AddTextBox(string.Empty).SetNumberedList(new[] { "Starts later", "Goes on" }, 3);
            bytes = presentation.ToBytes();
        }

        OfficeDocumentReadResult result =
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(
                new MemoryStream(bytes, writable: false),
                "numbering-boundaries.pptx");

        Assert.Equal("2.", MarkerFor("Before two"));
        Assert.Null(BlockFor("Plain boundary").Marker);
        Assert.Equal("1.", MarkerFor("After one"));
        Assert.Equal("2.", MarkerFor("Parent one"));
        Assert.Equal("1.", MarkerFor("Child one"));
        Assert.Equal("3.", MarkerFor("Parent two"));
        Assert.Equal("1.", MarkerFor("Child restart"));
        Assert.Equal("3.", MarkerFor("Starts later"));
        Assert.Equal("4.", MarkerFor("Goes on"));

        OfficeDocumentBlock BlockFor(string text) => Assert.Single(
            result.Blocks, block => block.Text == text);
        string? MarkerFor(string text) => BlockFor(text).Marker;
    }

    [Fact]
    public void RichTitleHeadingDoesNotExposeItsParagraphBullet() {
        byte[] bytes;
        using (PowerPointDocument presentation =
               PowerPointDocument.Create()) {
            PowerPointTextBox title = presentation.AddSlide()
                .AddTitle("Bulleted title");
            title.Paragraphs[0].Bullet();
            bytes = presentation.ToBytes();
        }

        OfficeDocumentReadResult result =
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.ReadDocument(
                new MemoryStream(bytes, writable: false),
                "bulleted-title.pptx");

        OfficeDocumentBlock heading = Assert.Single(result.Blocks,
            block => block.Kind == "heading"
                && block.Text == "Bulleted title");
        Assert.Null(heading.Marker);
        Assert.Contains("### Bulleted title", result.Markdown
            ?? string.Empty, StringComparison.Ordinal);
    }

    private static byte[] CreateRichPresentation(bool binary) {
        using PowerPointDocument presentation =
            PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        // Reader parity needs a title placeholder within the base binary text-style contract.
        slide.AddTitle("Reader extraction contract",
            left: global::OfficeIMO.OfficeLength.Emus(540000),
            top: global::OfficeIMO.OfficeLength.Emus(360000),
            width: global::OfficeIMO.OfficeLength.Emus(7200000),
            height: global::OfficeIMO.OfficeLength.Emus(700000));
        PowerPointTextBox list = slide.AddTextBox(string.Empty);
        list.SetBullets(new[] { "Parent bullet" });
        list.AddList(new[] { "Nested bullet" }, level: 1);
        PowerPointTextBox numbered = slide.AddTextBox(string.Empty);
        numbered.SetNumberedList(new[] { "Third item", "Fourth item" },
            PowerPointNumberingScheme.AlphaLowerCharacterParenR,
            start: 3);
        PowerPointTextBox link = slide.AddTextBox("Read ");
        link.Paragraphs[0].AddText("the guide")
            .Hyperlink("https://example.test/guide");
        slide.Notes.Text = "Speaker reminder";
        var preflight = presentation.AnalyzeLegacyPptWrite();
        Assert.True(preflight.CanWrite,
            string.Join(Environment.NewLine, preflight.Findings));
        return binary
            ? presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt })
            : presentation.ToBytes();
    }

    private static void AssertPowerPointRichExtraction(
        OfficeDocumentReadResult result) {
        Assert.Equal(ReaderInputKind.PowerPoint, result.Kind);
        Assert.Contains("### Reader extraction contract",
            result.Markdown ?? string.Empty, StringComparison.Ordinal);
        Assert.Contains("- • Parent bullet", result.Markdown ?? string.Empty,
            StringComparison.Ordinal);
        Assert.Contains("    - • Nested bullet",
            result.Markdown ?? string.Empty, StringComparison.Ordinal);
        Assert.Contains("3. c) Third item", result.Markdown ?? string.Empty,
            StringComparison.Ordinal);
        Assert.Contains("4. d) Fourth item", result.Markdown ?? string.Empty,
            StringComparison.Ordinal);
        Assert.Contains("Read [the guide](<https://example.test/guide>)",
            result.Markdown ?? string.Empty, StringComparison.Ordinal);
        Assert.Contains("Speaker reminder", result.Markdown ?? string.Empty,
            StringComparison.Ordinal);

        OfficeDocumentBlock heading = Assert.Single(result.Blocks,
            block => block.Kind == "heading"
                && block.Text == "Reader extraction contract");
        Assert.Equal(1, heading.Level);
        OfficeDocumentBlock nested = Assert.Single(result.Blocks,
            block => block.Kind == "list-item"
                && block.Text == "Nested bullet");
        Assert.Equal(1, nested.Level);
        Assert.NotNull(nested.Marker);
        OfficeDocumentBlock numbered = Assert.Single(result.Blocks,
            block => block.Kind == "list-item"
                && block.Text == "Third item");
        Assert.Equal("c)", numbered.Marker);
        Assert.Contains(result.Links, link =>
            link.Uri == "https://example.test/guide"
            && link.Text == "the guide");
        Assert.Contains(result.Blocks, block =>
            block.Kind == "speaker-notes"
            && block.Text.Contains("Speaker reminder",
                StringComparison.Ordinal));
    }

    private sealed class CancelAfterAsyncReadStream : MemoryStream {
        private readonly Action _cancel;
        private bool _cancelled;

        public CancelAfterAsyncReadStream(byte[] bytes, Action cancel)
            : base(bytes, writable: false) {
            _cancel = cancel;
        }

        public int ReadCount { get; private set; }

        public override Task<int> ReadAsync(byte[] buffer, int offset,
            int count, CancellationToken cancellationToken) {
            int read = base.Read(buffer, offset, count);
            ReadCount++;
            if (!_cancelled) {
                _cancelled = true;
                _cancel();
            }
            return Task.FromResult(read);
        }
    }
}
