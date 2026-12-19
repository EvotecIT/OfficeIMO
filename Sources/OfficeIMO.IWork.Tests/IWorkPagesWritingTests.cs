using System.Globalization;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.IWork;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.IWork.Tests;

public sealed class IWorkPagesWritingTests {
    [Fact]
    public void Creation_matches_the_independently_decoded_package_edited_and_reopened_by_Pages() {
        byte[] bytes = Example().ToBytes();
        Assert.Equal(File.ReadAllBytes(Fixture("pages-created-v15.4.pages")), bytes);
        Assert.Equal(bytes, Example().ToBytes());
        IWorkPagesProjection projection = IWorkDocument.Load(new MemoryStream(bytes)).ReadPages();
        Assert.True(projection.HasEditableContent);
        Assert.Empty(projection.Diagnostics);
        Assert.Empty(projection.SourceDeclarationIssues);
        Assert.Empty(projection.SourceReferenceIssues);
        Assert.Equal(84, projection.Paragraphs.Count); // Native terminating LF also projects an empty trailing paragraph.
        Assert.Equal("", projection.Paragraphs[2]);
        VerifyRichRuns(projection, " plain reset");
        using var result = IWorkDocument.Load(new MemoryStream(bytes), IWorkDocumentKind.Pages).ConvertToWord(new() { Mode = IWorkConversionMode.EditableOnly });
        result.RequireCompleteEditableReconstruction();
        using var output = new MemoryStream(); result.Value.Save(output); output.Position = 0;
        using var saved = WordprocessingDocument.Open(output, false);
        Assert.Empty(new OpenXmlValidator().Validate(saved));
        Assert.Equal(projection.Paragraphs, saved.MainDocumentPart!.Document!.Body!.Elements<W.Paragraph>().Select(Text));
        W.Run[] runs = saved.MainDocumentPart!.Document!.Body!.Elements<W.Paragraph>().ElementAt(1).Elements<W.Run>()
            .Where(run => Text(run).Length > 0).ToArray();
        Assert.Equal(new[] { "Bold 😀", " plain reset", " — Zażółć café" }, runs.Select(Text));
        Assert.True(Enabled(runs[0].RunProperties!.Bold)); Assert.True(Enabled(runs[0].RunProperties!.Italic));
        Assert.Equal(W.UnderlineValues.Single, runs[0].RunProperties!.Underline!.Val!.Value);
        Assert.True(Enabled(runs[0].RunProperties!.Strike));
        Assert.False(Enabled(runs[1].RunProperties!.Bold)); Assert.False(Enabled(runs[1].RunProperties!.Italic));
        Assert.False(Enabled(runs[1].RunProperties!.Strike));
        Assert.Equal("24", runs[1].RunProperties!.FontSize!.Val!.Value);
        Assert.Equal("000000", runs[1].RunProperties!.Color!.Val!.Value);
    }

    [Fact]
    public void Native_saved_creation_retains_the_edit_and_matches_Apple_DOCX_content_and_page_settings() {
        string path = Fixture("pages-created-edited-v15.4.pages");
        IWorkPagesProjection projection = IWorkDocument.Load(path).ReadPages();
        Assert.Empty(projection.SourceDeclarationIssues); Assert.Empty(projection.SourceReferenceIssues);
        Assert.Empty(projection.Diagnostics);
        VerifyRichRuns(projection, " plain edited");
        using var result = IWorkDocument.Load(path, IWorkDocumentKind.Pages).ConvertToWord(new() { Mode = IWorkConversionMode.EditableOnly });
        result.RequireCompleteEditableReconstruction();
        using var output = new MemoryStream(); result.Value.Save(output); output.Position = 0;
        using var saved = WordprocessingDocument.Open(output, false);
        using var apple = WordprocessingDocument.Open(Fixture("pages-created-v15.4.docx"), false);
        Assert.Empty(new OpenXmlValidator().Validate(saved));
        W.Body body = saved.MainDocumentPart!.Document!.Body!, reference = apple.MainDocumentPart!.Document!.Body!;
        // Apple exports the authored paragraphs; OfficeIMO also retains the source's final LF paragraph.
        Assert.Equal(reference.Elements<W.Paragraph>().Select(Text), body.Elements<W.Paragraph>().Take(83).Select(Text));
        Assert.Equal("", Text(body.Elements<W.Paragraph>().Last()));
        W.SectionProperties section = body.Elements<W.SectionProperties>().Single();
        W.SectionProperties native = reference.Elements<W.SectionProperties>().Single();
        Assert.Equal(native.GetFirstChild<W.PageSize>()!.Width!.Value, section.GetFirstChild<W.PageSize>()!.Width!.Value);
        Assert.Equal(native.GetFirstChild<W.PageSize>()!.Height!.Value, section.GetFirstChild<W.PageSize>()!.Height!.Value);
        var actualMargin = section.GetFirstChild<W.PageMargin>()!; var nativeMargin = native.GetFirstChild<W.PageMargin>()!;
        Assert.Equal(nativeMargin.Top!.Value, actualMargin.Top!.Value); Assert.Equal(nativeMargin.Bottom!.Value, actualMargin.Bottom!.Value);
        Assert.Equal(nativeMargin.Left!.Value, actualMargin.Left!.Value); Assert.Equal(nativeMargin.Right!.Value, actualMargin.Right!.Value);
    }

    [Fact]
    public void Landscape_creation_matches_the_package_opened_and_exported_by_Pages() {
        var document = IWorkPagesDocument.Create(new IWorkPagesCreateOptions { Width = OfficeLength.Points(792), Height = OfficeLength.Points(612), LeftMargin = OfficeLength.Points(36), RightMargin = OfficeLength.Points(54), TopMargin = OfficeLength.Points(45), BottomMargin = OfficeLength.Points(63) });
        document.AddParagraph("Landscape page settings", fontSize: OfficeLength.Points(24));
        Assert.Equal(File.ReadAllBytes(Fixture("pages-created-landscape-v15.4.pages")), document.ToBytes());
    }

    [Theory]
    [InlineData(612f, 792f, false)]
    [InlineData(792f, 612f, true)]
    public void Custom_page_dimensions_and_margins_survive_native_readback_and_saved_Word(float width, float height, bool landscape) {
        var document = IWorkPagesDocument.Create(new IWorkPagesCreateOptions { Width = OfficeLength.Points(width), Height = OfficeLength.Points(height), LeftMargin = OfficeLength.Points(36), RightMargin = OfficeLength.Points(54), TopMargin = OfficeLength.Points(45), BottomMargin = OfficeLength.Points(63) });
        document.AddParagraph("Page settings");
        byte[] bytes = document.ToBytes();
        IWorkPageLayout layout = IWorkDocument.Load(new MemoryStream(bytes)).ReadPages().PageLayout!;
        Assert.Equal(width, layout.WidthPoints); Assert.Equal(height, layout.HeightPoints);
        Assert.Equal(landscape, layout.IsLandscape);
        Assert.Equal(36, layout.LeftMarginPoints); Assert.Equal(54, layout.RightMarginPoints);
        Assert.Equal(45, layout.TopMarginPoints); Assert.Equal(63, layout.BottomMarginPoints);
        using var result = IWorkDocument.Load(new MemoryStream(bytes), IWorkDocumentKind.Pages).ConvertToWord();
        result.RequireCompleteEditableReconstruction();
        using var saved = new MemoryStream(); result.Value.Save(saved); saved.Position = 0;
        using var package = WordprocessingDocument.Open(saved, false);
        var section = package.MainDocumentPart!.Document!.Body!.Elements<W.SectionProperties>().Single();
        Assert.Equal((uint)width * 20, section.GetFirstChild<W.PageSize>()!.Width!.Value);
        Assert.Equal((uint)height * 20, section.GetFirstChild<W.PageSize>()!.Height!.Value);
        Assert.Equal(landscape ? W.PageOrientationValues.Landscape : W.PageOrientationValues.Portrait,
            section.GetFirstChild<W.PageSize>()!.Orient!.Value);
    }

    [Fact]
    public void Paragraphs_snapshot_runs_and_keep_editable_blank_paragraph_metrics() {
        var document = IWorkPagesDocument.Create();
        var input = new List<IWorkTextRunData> { new("", fontSize: OfficeLength.Points(80)), new("visible", fontSize: OfficeLength.Points(14)), new("") };
        IWorkPagesParagraphData paragraph = document.AddRichParagraph(input); input.Clear();
        Assert.Single(paragraph.Runs); Assert.Equal("visible", paragraph.Text);
        Assert.Throws<NotSupportedException>(() => ((IList<IWorkTextRunData>)paragraph.Runs).Clear());
        document.AddParagraph("", "Times New Roman", OfficeLength.Points(20));
        IWorkPagesProjection projection = IWorkDocument.Load(new MemoryStream(document.ToBytes())).ReadPages();
        Assert.Equal(new[] { "visible", "", "" }, projection.Paragraphs);
        Assert.Equal(14, projection.Body!.Paragraphs[0].Runs[0].Style!.FontSizePoints);
        Assert.Equal(20, projection.Body.Paragraphs[1].Style.TextStyle.FontSizePoints);
        Assert.Equal("Times New Roman", projection.Body.Paragraphs[1].Style.TextStyle.FontFamily);
    }

    [Theory]
    [InlineData("paragraphs")]
    [InlineData("runs")]
    [InlineData("characters")]
    [InlineData("bytes")]
    public void Encoding_budgets_reject_before_mutating_a_file_or_caller_stream(string budget) {
        var document = IWorkPagesDocument.Create();
        document.AddRichParagraph(new[] { new IWorkTextRunData("A😀", fontSize: OfficeLength.Points(12)), new IWorkTextRunData("B", fontSize: OfficeLength.Points(12)) });
        document.AddParagraph("");
        var limits = new IWorkPagesSaveOptions();
        switch (budget) {
            case "paragraphs": limits.MaxParagraphs = 1; break;
            case "runs": limits.MaxTextRuns = 2; break;
            case "characters": limits.MaxTextCharacters = 5; break; // 4 UTF-16 units plus both terminators require 6.
            case "bytes": limits.MaxOutputBytes = 128; break;
        }
        using var stream = new MemoryStream(new byte[] { 9, 8, 7 });
        // Only the package size is MaxOutputBytes. The others limit the structure of the document.
        void Refuse(Action save) {
            if (budget == "bytes") Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(save).LimitName);
            else Assert.Throws<OfficeIMO.OfficeLimitExceededException>(save);
        }
        Refuse(() => document.Save(stream, limits)); Assert.Equal(new byte[] { 9, 8, 7 }, stream.ToArray());
        string folder = TemporaryFolder();
        try {
            string path = Path.Combine(folder, "existing.pages"); File.WriteAllBytes(path, new byte[] { 9, 8, 7 });
            Refuse(() => document.Save(path, options: limits));
            Assert.Equal(new byte[] { 9, 8, 7 }, File.ReadAllBytes(path)); Assert.Single(Directory.GetFiles(folder));
        } finally { Directory.Delete(folder, recursive: true); }
        if (budget == "characters") {
            limits.MaxTextCharacters = 6;
            Assert.Equal("A😀B\n\n", IWorkDocument.Load(new MemoryStream(document.ToBytes(limits))).ReadPages().Body!.PlainText);
        }
    }

    [Fact]
    public void Saves_obey_stream_replacement_conflict_policy_cancellation_and_caller_ownership() {
        var document = IWorkPagesDocument.Create(); document.AddParagraph("save"); byte[] bytes = document.ToBytes();
        using var stream = new MemoryStream(); stream.WriteByte(9); document.Save(stream);
        Assert.True(stream.CanWrite); Assert.Equal(bytes, stream.ToArray());
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        byte[] before = stream.ToArray();
        Assert.Throws<OperationCanceledException>(() => document.Save(stream, cancellationToken: cancelled.Token));
        Assert.Equal(before, stream.ToArray());
        string folder = TemporaryFolder();
        try {
            string path = Path.Combine(folder, "created.pages"); document.Save(path);
            Assert.Throws<IOException>(() => document.Save(path, new IWorkPagesSaveOptions { FileConflict = OfficeFileConflictPolicy.Fail })); Assert.Equal(bytes, File.ReadAllBytes(path));
            Assert.Throws<OperationCanceledException>(() => document.Save(path, cancellationToken: cancelled.Token));
            Assert.Equal(bytes, File.ReadAllBytes(path)); Assert.Single(Directory.GetFiles(folder));
        } finally { Directory.Delete(folder, recursive: true); }
    }

    [Fact]
    public void Invalid_text_paragraphs_page_settings_and_options_fail_without_model_mutation() {
        var document = IWorkPagesDocument.Create();
        Assert.Throws<InvalidOperationException>(() => document.ToBytes());
        Assert.Throws<ArgumentNullException>(() => document.AddRichParagraph(null!));
        Assert.Throws<ArgumentException>(() => document.AddRichParagraph(Array.Empty<IWorkTextRunData>()));
        Assert.Throws<ArgumentException>(() => document.AddRichParagraph(new IWorkTextRunData[] { null! }));
        Assert.Throws<ArgumentException>(() => document.AddParagraph("two\r\nparagraphs"));
        Assert.Throws<ArgumentException>(() => document.AddParagraph("tab\there"));
        Assert.Throws<EncoderFallbackException>(() => document.AddParagraph("invalid\ud800"));
        Assert.Empty(document.Paragraphs);
        Assert.Throws<ArgumentOutOfRangeException>(() => IWorkPagesDocument.Create(new IWorkPagesCreateOptions { Width = OfficeLength.Points(float.NaN) }));
        Assert.Throws<ArgumentOutOfRangeException>(() => IWorkPagesDocument.Create(new IWorkPagesCreateOptions { LeftMargin = OfficeLength.Points(-1) }));
        Assert.Throws<ArgumentException>(() => IWorkPagesDocument.Create(new IWorkPagesCreateOptions { LeftMargin = OfficeLength.Points(400), RightMargin = OfficeLength.Points(300) }));
        document.AddParagraph("valid");
        Assert.Throws<ArgumentOutOfRangeException>(() => document.ToBytes(new() { MaxParagraphs = 0 }));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.ToBytes(new() { MaxTextRuns = 0 }));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.ToBytes(new() { MaxTextCharacters = 0 }));
        Assert.Throws<ArgumentOutOfRangeException>(() => document.ToBytes(new() { MaxOutputBytes = 0 }));
    }

    private static void VerifyRichRuns(IWorkPagesProjection projection, string plain) {
        IWorkTextRun[] runs = projection.Body!.Paragraphs[1].Runs.ToArray();
        Assert.Equal(new[] { "Bold 😀", plain, " — Zażółć café" }, runs.Select(run => run.Text));
        Assert.True(runs[0].Style!.Bold); Assert.True(runs[0].Style!.Italic);
        Assert.True(runs[0].Style!.Underline); Assert.True(runs[0].Style!.Strikethrough);
        Assert.Equal(16, runs[0].Style!.FontSizePoints); Assert.Equal("003366", runs[0].Style!.Color!.Value.ToRgbHex());
        Assert.False(runs[1].Style!.Bold); Assert.False(runs[1].Style!.Italic);
        Assert.False(runs[1].Style!.Underline); Assert.False(runs[1].Style!.Strikethrough);
        Assert.Equal(12, runs[1].Style!.FontSizePoints); Assert.Equal("Arial", runs[1].Style!.FontFamily);
        Assert.Equal("000000", runs[1].Style!.Color!.Value.ToRgbHex());
        Assert.True(runs[2].Style!.Italic); Assert.Equal("Times New Roman", runs[2].Style!.FontFamily);
        Assert.Equal(14, runs[2].Style!.FontSizePoints); Assert.Equal("008000", runs[2].Style!.Color!.Value.ToRgbHex());
    }

    internal static IWorkPagesDocument Example() {
        var document = IWorkPagesDocument.Create();
        document.AddParagraph("OfficeIMO native body document", fontSize: OfficeLength.Points(24));
        document.AddRichParagraph(new[] {
            new IWorkTextRunData("Bold 😀", "Arial", OfficeLength.Points(16), OfficeColor.Parse("003366"), bold: true, italic: true, underline: true, strikethrough: true),
            new IWorkTextRunData(" plain reset", "Arial", OfficeLength.Points(12)), new IWorkTextRunData(" — Zażółć café", "Times New Roman", OfficeLength.Points(14), OfficeColor.Parse("008000"), italic: true)
        });
        document.AddParagraph("");
        for (int index = 1; index <= 80; index++)
            document.AddParagraph("Paragraph " + index.ToString("00", CultureInfo.InvariantCulture) + ": the body flows over pages with editable text.");
        return document;
    }

    private static bool Enabled(W.OnOffType? value) => value is not null && (value.Val?.Value ?? true);
    private static string Text(DocumentFormat.OpenXml.OpenXmlElement element) => string.Concat(element.Descendants<W.Text>().Select(text => text.Text));
    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Documents", "IWorkCorpus", "native-exports", name);
    private static string TemporaryFolder() {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-PagesWriting-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(path); return path;
    }
}
