using DocumentFormat.OpenXml;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_WordAuthoredCachedTocKeepsTextWhenATextBoxTargetIsUnprojected() {
        string path = GetFixtureDoc(Path.Combine("Word", "PremiumGaps", "FieldEvaluation", "word-generated-toc-table-text-box.docx"));
        using WordDocument document = WordDocument.Load(path, new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        string original = WordPartXml.Document(document).OuterXml;
        var options = FootnoteDiagnosticOptions();
        var callerPdfOptions = new PdfCreateOptions { DefaultFont = PdfStandardFont.TimesRoman };
        options.PdfOptions = (callerPdfOptions).KeepingResourcesOf(options.PdfOptions);
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);

        PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "native-bookmark-target-unprojected");
        Assert.Equal(OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.True(result.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        byte[] bytes = result.ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("Word-generated table text-box TOC overview", text, StringComparison.Ordinal);
        Assert.Contains("Word-generated table text-box TOC detail", text, StringComparison.Ordinal);
        PdfDocumentInfo navigation = PdfInspector.Inspect(bytes);
        Assert.Contains(navigation.LinkAnnotations, link => link.DestinationName == "_Toc233703443");
        Assert.Single(navigation.NamedDestinations, target => target.Name == "_Toc233703443");
        Assert.DoesNotContain(navigation.LinkAnnotations, link => link.DestinationName == "_Toc233703444");
        Assert.DoesNotContain(navigation.NamedDestinations, target => target.Name == "_Toc233703444");
        Assert.Equal(bytes, result.ToBytes());
        Assert.Equal(original, WordPartXml.Document(document).OuterXml);
        Assert.Same(callerPdfOptions, options.PdfOptions);
        Assert.Equal(PdfStandardFont.TimesRoman, callerPdfOptions.DefaultFont);
    }

    [Theory]
    [InlineData("table")]
    [InlineData("textbox")]
    [InlineData("header")]
    public void SaveAsPdf_UnprojectedBookmarkLinksKeepStyledTabTextAndOtherNavigation(string owner) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        if (owner == "table") source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text("TARGET").AddBookmark("UnprojectedTarget");
        else if (owner == "textbox") source.AddParagraph(string.Empty).AddTextBox("TARGET", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText }).Paragraphs[0].AddBookmark("UnprojectedTarget");
        else source.PageSetup.Header.AddParagraph("TARGET").AddBookmark("UnprojectedTarget");
        source.AddParagraph("VALIDTARGET").AddBookmark("ValidTarget");
        WordParagraph body = source.AddParagraph(string.Empty);
        body.Edit(p => p.Append(BookmarkFallbackLink("UNSAFE", "BODYTAIL", "UnprojectedTarget")));
        WordParagraph cell = source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
        cell.Edit(p => p.Append(BookmarkFallbackLink("CELL", "CELLTAIL", "UnprojectedTarget")));
        source.AddParagraph(string.Empty).AddBookmarkLink("VALIDLINK", "ValidTarget");
        source.AddParagraph(string.Empty).AddHyperlink("EXTERNAL", new Uri("https://example.test/bookmark-fallback"));
        Assert.Empty(source.ValidateDocument());
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        string original = WordPartXml.Document(document).OuterXml +
            string.Concat(WordPartXml.Headers(document).Select(part => part.OuterXml));
        var options = FootnoteDiagnosticOptions();
        var callerPdfOptions = new PdfCreateOptions {
            DefaultFont = PdfStandardFont.Courier, FontFamily = "Courier",
            ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic()
        };
        options.PdfOptions = callerPdfOptions;
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
        PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code.StartsWith("native-bookmark-target", StringComparison.Ordinal));
        Assert.Equal("native-bookmark-target-unprojected", warning.Code);
        Assert.Equal(OfficeConversionLossKind.Omission, warning.LossKind);
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var bodyPage = pdf.GetPages().Single(page => page.Text.Contains("UNSAFE", StringComparison.Ordinal));
        var letters = FindRichNoteToken(bodyPage.Letters.ToArray(), "UNSAFE");
        Assert.All(letters, letter => {
            Assert.Contains("Courier", letter.FontName, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("Bold", letter.FontName, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(12D, letter.FontSize, 4);
        });
        var linkLetters = FindRichNoteToken(bodyPage.Letters.ToArray(), "BODYTAIL");
        Assert.True(linkLetters[0].StartBaseLine.X > letters[letters.Length - 1].EndBaseLine.X + 1D);
        Assert.Contains(bodyPage.Paths, path => path.IsStroked && path.GetBoundingRectangle() is { } rectangle &&
            rectangle.Left <= letters[0].StartBaseLine.X + .01D &&
            rectangle.Right >= letters[letters.Length - 1].EndBaseLine.X - .01D &&
            rectangle.Top <= letters[0].StartBaseLine.Y && rectangle.Bottom >= letters[0].StartBaseLine.Y - 5D &&
            rectangle.Height < .01D);
        Assert.Contains("CELL", string.Concat(pdf.GetPages().Select(page => page.Text)), StringComparison.Ordinal);
        PdfDocumentInfo navigation = PdfInspector.Inspect(result.ToBytes());
        Assert.DoesNotContain(navigation.LinkAnnotations, link => link.DestinationName == "UnprojectedTarget");
        Assert.Single(navigation.LinkAnnotations, link => link.DestinationName == "ValidTarget");
        Assert.Single(navigation.LinkAnnotations, link => link.Uri == "https://example.test/bookmark-fallback");
        Assert.Equal(2, navigation.LinkAnnotations.Count);
        Assert.Equal(original, WordPartXml.Document(document).OuterXml +
            string.Concat(WordPartXml.Headers(document).Select(part => part.OuterXml)));
        Assert.Equal("Courier", callerPdfOptions.FontFamily);
        Assert.Same(callerPdfOptions, options.PdfOptions);
        Assert.Equal(PdfStandardFont.Courier, callerPdfOptions.DefaultFont);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void SaveAsPdf_BodyAliasesRemainNavigableWhileMissingTargetsReportLoss(bool listItem, bool columns) {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        if (columns) source.Sections[0].ColumnCount = 2;
        WordParagraph target = listItem ? source.AddList(WordListStyle.Bulleted).AddItem("TARGET") : source.AddParagraph("TARGET");
        target.Edit(p => {
            p.InsertAt(new W.BookmarkStart { Id = "20", Name = "FirstTarget" }, 0);
            p.Append(new W.BookmarkEnd { Id = "20" },
                new W.BookmarkStart { Id = "21", Name = "ExtraTarget" }, new W.BookmarkEnd { Id = "21" });
        });
        source.AddParagraph(string.Empty).AddBookmarkLink("FIRSTLINK", "FirstTarget");
        source.AddParagraph(string.Empty).AddBookmarkLink("EXTRALINK", "ExtraTarget");
        source.AddParagraph(string.Empty).AddBookmarkLink("MISSINGLINK", "AbsentTarget");
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        string original = WordPartXml.Document(document).OuterXml;
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-bookmark-target-unprojected");
        Assert.Equal(OfficeConversionLossKind.Omission,
            Assert.Single(result.Warnings, item => item.Code == "native-bookmark-target-missing").LossKind);
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        foreach (string token in new[] { "TARGET", "FIRSTLINK", "EXTRALINK", "MISSINGLINK" }) Assert.Contains(token, text, StringComparison.Ordinal);
        PdfDocumentInfo navigation = PdfInspector.Inspect(result.ToBytes());
        Assert.Equal(2, navigation.LinkAnnotations.Count);
        Assert.Single(navigation.NamedDestinations, item => item.Name == "FirstTarget");
        Assert.Single(navigation.NamedDestinations, item => item.Name == "ExtraTarget");
        Assert.Contains(navigation.LinkAnnotations, link => link.DestinationName == "FirstTarget");
        Assert.Contains(navigation.LinkAnnotations, link => link.DestinationName == "ExtraTarget");
        Assert.Equal(original, WordPartXml.Document(document).OuterXml);
    }

    [Fact]
    public void SaveAsPdf_ReferencedNoteAndFlowBreakBookmarkTargetsRemainNavigable() {
        using WordDocument source = CreateFootnoteDiagnosticDocument();
        WordParagraph target = source.AddParagraph(string.Empty);
        target.Edit(p => p.Append(new W.BookmarkStart { Id = "20", Name = "BeforeBreak" }, RichNoteRun("FIRSTTARGET"),
            new W.BookmarkEnd { Id = "20" }, new W.Run(new W.Break { Type = W.BreakValues.Page }),
            new W.BookmarkStart { Id = "21", Name = "AfterBreak" }, RichNoteRun("SECONDTARGET"), new W.BookmarkEnd { Id = "21" }));
        OpenXmlCompositeElement note = AddRichNoteFixture(source, endnote: false);
        WordParagraph noteTarget = source.AddParagraph("NOTETARGET");
        noteTarget.AddBookmark("SupportedNote");
        noteTarget.Edit(p => p.Append(new W.BookmarkStart { Id = "22", Name = "SupportedNoteAlias" }, new W.BookmarkEnd { Id = "22" }));
        // The bookmarked paragraph moves from the body into the note.
        note.Append(noteTarget.Xml());
        noteTarget.Remove();
        foreach (string name in new[] { "BeforeBreak", "AfterBreak", "SupportedNote", "SupportedNoteAlias" })
            source.AddParagraph(string.Empty).AddBookmarkLink("OPEN" + name.ToUpperInvariant(), name);
        CommitRichNote(source, false, note);
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        string original = WordPartXml.Document(document).OuterXml + WordPartXml.Footnotes(document)!.OuterXml;
        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(FootnoteDiagnosticOptions());
        Assert.DoesNotContain(result.Warnings, item => item.Code.StartsWith("native-bookmark-target", StringComparison.Ordinal));
        byte[] bytes = result.ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        PdfDocumentInfo navigation = PdfInspector.Inspect(bytes);
        foreach ((string name, string token) in new[] { ("BeforeBreak", "FIRSTTARGET"), ("AfterBreak", "SECONDTARGET"),
            ("SupportedNote", "NOTETARGET"), ("SupportedNoteAlias", "NOTETARGET") }) {
            PdfNamedDestination destination = Assert.Single(navigation.NamedDestinations, item => item.Name == name);
            Assert.Single(navigation.LinkAnnotations, link => link.DestinationName == name);
            var page = pdf.GetPages().Single(item => item.Text.Contains(token, StringComparison.Ordinal));
            Assert.Equal(page.Number, destination.PageNumber);
        }
        Assert.Equal(original, WordPartXml.Document(document).OuterXml + WordPartXml.Footnotes(document)!.OuterXml);
    }

    private static W.Hyperlink BookmarkFallbackLink(string first, string second, string name) => new(new W.Run(
        new W.RunProperties(new W.RunFonts { Ascii = "Courier", HighAnsi = "Courier" }, new W.Bold(), new W.FontSize { Val = "24" }, new W.Underline { Val = W.UnderlineValues.Single }),
        new W.Text(first), new W.TabChar(), new W.Text(second))) { Anchor = name };
}
