using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordLoadDeferredInitializationTests {
    [Fact]
    public void ReadingDocumentDoesNotAddUnrelatedPackageParts() {
        using var stream = CreateMinimalDocument();
        using WordDocument document = WordDocument.Load(stream);

        Assert.Null(WordPartXml.Settings(document));
        Assert.Equal(new[] { "Normal" }, GetStyleIds(WordPartXml.Styles(document)));

        WordParagraph paragraph = Assert.Single(document.Paragraphs);
        Assert.Equal("Minimal document", paragraph.Text);

        Assert.Null(WordPartXml.Settings(document));
        Assert.Equal(new[] { "Normal" }, GetStyleIds(WordPartXml.Styles(document)));
    }

    [Fact]
    public void AccessingSettingsCreatesMissingSettingsPart() {
        using var stream = CreateMinimalDocument();
        using WordDocument document = WordDocument.Load(stream);
        Assert.Null(WordPartXml.Settings(document));

        Assert.NotNull(document.Settings);
        Assert.NotNull(WordPartXml.Settings(document));
    }

    [Fact]
    public void SettingsDependentSectionEditCreatesMissingSettingsPart() {
        using var stream = CreateMinimalDocument();
        using WordDocument document = WordDocument.Load(stream);
        Assert.Null(WordPartXml.Settings(document));

        document.Sections[0].PageSetup.DifferentOddAndEvenPages = true;

        Assert.NotNull(WordPartXml.Settings(document)?.GetFirstChild<EvenAndOddHeaders>());
    }

    [Fact]
    public void DisablingDifferentOddAndEvenPagesDoesNotCreateMissingParts() {
        using var stream = CreateMinimalDocument();
        using WordDocument document = WordDocument.Load(stream);
        Assert.Null(WordPartXml.Settings(document));
        Assert.Empty(WordPartXml.Headers(document));
        Assert.Empty(WordPartXml.Footers(document));

        document.Sections[0].PageSetup.DifferentOddAndEvenPages = false;

        Assert.Null(WordPartXml.Settings(document));
        Assert.Empty(WordPartXml.Headers(document));
        Assert.Empty(WordPartXml.Footers(document));
        Assert.False(document.Sections[0].PageSetup.DifferentOddAndEvenPages);
    }

    [Fact]
    public void DisablingDifferentOddAndEvenPagesRemovesExistingSetting() {
        using var stream = CreateMinimalDocument();
        using WordDocument document = WordDocument.Load(stream);
        document.Sections[0].PageSetup.DifferentOddAndEvenPages = true;
        Assert.NotNull(WordPartXml.Settings(document)?.GetFirstChild<EvenAndOddHeaders>());

        document.Sections[0].PageSetup.DifferentOddAndEvenPages = false;

        Assert.Null(WordPartXml.Settings(document)?.GetFirstChild<EvenAndOddHeaders>());
        Assert.False(document.Sections[0].PageSetup.DifferentOddAndEvenPages);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DifferentOddAndEvenPagesRecognizesOneDistinctEvenStory(bool removeHeaderReference) {
        using var stream = CreateMinimalDocument();
        using WordDocument document = WordDocument.Load(stream);
        WordSection section = document.Sections[0];
        section.PageSetup.DifferentOddAndEvenPages = true;

        WordPartXml.EditSectionProperties(section, properties => {
            if (removeHeaderReference) {
                Assert.Single(properties.Elements<HeaderReference>(), reference =>
                    reference.Type?.Value == HeaderFooterValues.Even).Remove();
            } else {
                Assert.Single(properties.Elements<FooterReference>(), reference =>
                    reference.Type?.Value == HeaderFooterValues.Even).Remove();
            }
        });

        Assert.True(section.PageSetup.DifferentOddAndEvenPages);
        Assert.True(Assert.Single(document.Inspect().Sections).DifferentOddAndEvenPages);
    }

    [Fact]
    public void DifferentOddAndEvenPagesRecognizesInheritedEvenStories() {
        using var stream = CreateMinimalDocument();
        using WordDocument document = WordDocument.Load(stream);
        WordSection firstSection = document.Sections[0];
        firstSection.PageSetup.DifferentOddAndEvenPages = true;
        firstSection.PageSetup.EvenPageHeader.AddParagraph("Inherited even header");
        firstSection.PageSetup.EvenPageFooter.AddParagraph("Inherited even footer");

        WordSection inheritedSection = document.AddSection();

        Assert.DoesNotContain(WordPartXml.SectionProperties(inheritedSection).Elements<HeaderReference>(), reference =>
            reference.Type?.Value == HeaderFooterValues.Even);
        Assert.DoesNotContain(WordPartXml.SectionProperties(inheritedSection).Elements<FooterReference>(), reference =>
            reference.Type?.Value == HeaderFooterValues.Even);
        Assert.True(inheritedSection.PageSetup.DifferentOddAndEvenPages);
        WordSectionInfo inheritedSnapshot = document.Inspect().Sections[1];
        Assert.True(inheritedSnapshot.DifferentOddAndEvenPages);
        Assert.Equal("Inherited even header", Assert.Single(inheritedSnapshot.EvenHeader!.Paragraphs).Text);
        Assert.Equal("Inherited even footer", Assert.Single(inheritedSnapshot.EvenFooter!.Paragraphs).Text);

        WordPartXml.EditSettings(document, settings => settings.GetFirstChild<EvenAndOddHeaders>()!.Val = false);

        Assert.False(firstSection.PageSetup.DifferentOddAndEvenPages);
        Assert.False(inheritedSection.PageSetup.DifferentOddAndEvenPages);
        WordSectionInfo disabledSnapshot = document.Inspect().Sections[1];
        Assert.False(disabledSnapshot.DifferentOddAndEvenPages);
        Assert.Equal("Inherited even header", Assert.Single(disabledSnapshot.EvenHeader!.Paragraphs).Text);
        Assert.Equal("Inherited even footer", Assert.Single(disabledSnapshot.EvenFooter!.Paragraphs).Text);

        firstSection.PageSetup.DifferentOddAndEvenPages = true;
        Assert.True(WordPartXml.Settings(document)!.GetFirstChild<EvenAndOddHeaders>()!.Val!.Value);
        Assert.True(inheritedSection.PageSetup.DifferentOddAndEvenPages);

        using var reloadedStream = new MemoryStream(document.ToBytes(), writable: false);
        using WordDocument reloaded = WordDocument.Load(reloadedStream);
        Assert.True(reloaded.Sections[1].PageSetup.DifferentOddAndEvenPages);
        Assert.Equal("Inherited even header", Assert.Single(
            reloaded.Inspect().Sections[1].EvenHeader!.Paragraphs).Text);
    }

    [Fact]
    public void ParagraphOnOffPropertiesHonorExplicitFalseValues() {
        using var stream = CreateMinimalDocument();
        using WordDocument document = WordDocument.Load(stream);
        WordParagraph paragraph = Assert.Single(document.Paragraphs);
        paragraph.Edit(paragraphXml => {
            ParagraphProperties properties = paragraphXml.ParagraphProperties ??= new ParagraphProperties();
            properties.PageBreakBefore = new PageBreakBefore { Val = false };
            properties.KeepNext = new KeepNext { Val = false };
            properties.KeepLines = new KeepLines { Val = false };
            properties.WidowControl = new WidowControl { Val = false };
            properties.BiDi = new BiDi { Val = false };
        });

        Assert.False(paragraph.PageBreakBefore);
        Assert.False(paragraph.KeepWithNext);
        Assert.False(paragraph.KeepLinesTogether);
        Assert.False(paragraph.AvoidWidowAndOrphan);
        Assert.False(paragraph.RightToLeft);

        WordParagraphInfo snapshot = Assert.IsType<WordParagraphInfo>(
            Assert.Single(Assert.Single(document.Inspect().Sections).Elements));
        Assert.False(snapshot.PageBreakBefore);
        Assert.False(snapshot.KeepWithNext);
        Assert.False(snapshot.KeepLinesTogether);
        Assert.False(snapshot.AvoidWidowAndOrphan);
        Assert.False(snapshot.IsRightToLeft);
    }

    [Fact]
    public void InspectionSnapshotPreservesTextHiddenByRunFormatting() {
        using var stream = CreateMinimalDocument();
        using WordDocument document = WordDocument.Load(stream);
        WordParagraph paragraph = Assert.Single(document.Paragraphs);
        paragraph.Edit(paragraphXml => Assert.Single(paragraphXml.Elements<Run>()).RunProperties = new RunProperties(new Vanish()));

        WordParagraphInfo snapshot = Assert.IsType<WordParagraphInfo>(
            Assert.Single(Assert.Single(document.Inspect().Sections).Elements));

        Assert.Equal("Minimal document", snapshot.Text);
        Assert.Equal("Minimal document", Assert.Single(snapshot.Runs).Text);
    }

    [Fact]
    public void BackgroundImageEditCreatesMissingSettingsPartBeforeEditing() {
        using var stream = CreateMinimalDocument();
        using WordDocument document = WordDocument.Load(stream);
        byte[] imageBytes = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP4/w8AAv8B/h10yjMAAAAASUVORK5CYII=");
        using var imageStream = new MemoryStream(imageBytes, writable: false);

        Assert.Null(WordPartXml.Settings(document));

        document.Background.Image(imageStream, "background.png", OfficeLength.Pixels(1), OfficeLength.Pixels(1));

        Assert.NotNull(WordPartXml.Settings(document)?.DisplayBackgroundShape);
        Assert.NotNull(WordPartXml.Document(document).DocumentBackground);
    }

    [Fact]
    public void StyleDependentSettingsEditCreatesMissingStylesPart() {
        using var stream = CreateMinimalDocument(includeStyles: false);
        using WordDocument document = WordDocument.Load(stream);
        Assert.Null(WordPartXml.StylesOrNull(document));

        document.Settings.FontSize = global::OfficeIMO.OfficeLength.Points(13);
        document.Settings.FontFamily = "Aptos";

        Assert.NotNull(WordPartXml.StylesOrNull(document));
        Assert.Equal(13, document.Settings.FontSize?.ToPoints());
        Assert.Equal("Aptos", document.Settings.FontFamily);
        using (var current = new MemoryStream(document.ToBytes(), writable: false))
        using (WordprocessingDocument package = WordprocessingDocument.Open(current, false)) {
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, false)]
    [InlineData(true, true)]
    public void SavingLoadedDocumentPreservesItsStyleCatalog(bool includeStyles, bool nativeInput) {
        using var stream = nativeInput
            ? new MemoryStream(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Documents", "EmptyDocument.docx")))
            : CreateMinimalDocument(includeStyles);
        string? originalStyles;
        string originalText;
        bool hadSettings;
        using (var input = new MemoryStream(stream.ToArray(), writable: false))
        using (WordprocessingDocument source = WordprocessingDocument.Open(input, false)) {
            originalStyles = source.MainDocumentPart!.StyleDefinitionsPart?.Styles?.OuterXml;
            originalText = source.MainDocumentPart.Document.Body!.InnerText;
            hadSettings = source.MainDocumentPart.DocumentSettingsPart != null;
        }
        using WordDocument document = WordDocument.Load(stream);
        byte[] saved = document.ToBytes();

        using var savedStream = new MemoryStream(saved, writable: false);
        using WordprocessingDocument package = WordprocessingDocument.Open(savedStream, false);
        MainDocumentPart mainPart = package.MainDocumentPart!;
        Assert.Equal(originalStyles, mainPart.StyleDefinitionsPart?.Styles?.OuterXml);
        if (!includeStyles) Assert.Null(mainPart.StyleDefinitionsPart);
        Assert.Equal(hadSettings, mainPart.DocumentSettingsPart != null);
        Assert.Equal(originalText, mainPart.Document.Body!.InnerText);
        Assert.Empty(new OpenXmlValidator().Validate(package));
    }

    [Fact]
    public void AddingTableToStylelessDocumentUsesAvailableRelationshipId() {
        using var stream = CreateMinimalDocument(includeStyles: false, settingsUsesFirstRelationshipId: true);
        using WordDocument document = WordDocument.Load(stream);
        document.AddTable(1, 1);

        byte[] saved = document.ToBytes();

        using var savedStream = new MemoryStream(saved, writable: false);
        using WordprocessingDocument package = WordprocessingDocument.Open(savedStream, false);
        MainDocumentPart mainPart = package.MainDocumentPart!;
        Assert.NotNull(mainPart.DocumentSettingsPart);
        Assert.Equal(new[] { "TableGrid", "TableNormal" }, GetTableStyleIds(mainPart));
        Assert.Empty(new OpenXmlValidator().Validate(package));
    }

    [Fact]
    public void PlainParagraphFastPathRemainsEditableAndRoundTrips() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("  plain text  ").Bold();

        Assert.Equal("  plain text  ", paragraph.Text);
        Assert.True(paragraph.Bold);

        using var savedStream = new MemoryStream(document.ToBytes(), writable: false);
        using WordDocument reloaded = WordDocument.Load(savedStream);
        WordParagraph reloadedParagraph = Assert.Single(reloaded.Paragraphs);
        Assert.Equal("  plain text  ", reloadedParagraph.Text);
        Assert.True(reloadedParagraph.Bold);
    }

    [Fact]
    public void NullParagraphTextRetainsEmptyParagraphCompatibility() {
        using WordDocument document = WordDocument.Create();

        WordParagraph paragraph = document.AddParagraph((string)null!);

        Assert.Equal(string.Empty, paragraph.Text);
        Assert.Single(document.Paragraphs);
    }

    private static MemoryStream CreateMinimalDocument(
        bool includeStyles = true,
        bool settingsUsesFirstRelationshipId = false,
        Table? table = null,
        params Style[] additionalStyles) {
        var stream = new MemoryStream();
        using (WordprocessingDocument package = WordprocessingDocument.Create(
                   stream,
                   WordprocessingDocumentType.Document,
                   autoSave: true)) {
            MainDocumentPart mainPart = package.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(
                new Paragraph(new Run(new Text("Minimal document")))));
            if (table != null) mainPart.Document.Body!.Append(table);

            if (settingsUsesFirstRelationshipId) {
                DocumentSettingsPart settingsPart = mainPart.AddNewPart<DocumentSettingsPart>("rId1");
                settingsPart.Settings = new Settings();
            }

            if (includeStyles) {
                StyleDefinitionsPart stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
                stylesPart.Styles = new Styles(
                    new Style(
                        new StyleName { Val = "Normal" }) {
                        Type = StyleValues.Paragraph,
                        StyleId = "Normal",
                        Default = true
                    });
                stylesPart.Styles.Append(additionalStyles);
            }
        }

        stream.Position = 0;
        return stream;
    }

    private static string[] GetStyleIds(MainDocumentPart mainPart) => GetStyleIds(mainPart.StyleDefinitionsPart!.Styles!);

    private static string[] GetStyleIds(Styles styles) {
        return styles
            .Elements<Style>()
            .Select(style => style.StyleId?.Value)
            .Where(styleId => styleId != null)
            .Cast<string>()
            .ToArray();
    }

    private static string[] GetTableStyleIds(MainDocumentPart mainPart) =>
        mainPart.StyleDefinitionsPart!.Styles!
            .Elements<Style>()
            .Where(style => style.Type?.Value == StyleValues.Table)
            .Select(style => style.StyleId!.Value!)
            .OrderBy(styleId => styleId, StringComparer.Ordinal)
            .ToArray();
}
