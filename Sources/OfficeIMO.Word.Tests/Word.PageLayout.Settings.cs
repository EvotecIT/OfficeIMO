using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
#if NET
    [Fact]
    public void Test_ReplacingRemovedRunningStoryDoesNotRebindOldHandles() {
        byte[] bytes;
        using (WordDocument source = WordDocument.Create()) {
            source.PageSetup.Header.AddField(WordFieldType.Page).Text = "old result";
            bytes = source.ToBytes();
        }

        using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
        WordHeader oldHeader = document.PageSetup.Header;
        WordField oldField = Assert.Single(oldHeader.Fields);
        WordHeader.RemoveHeaders(document, OfficeHeaderFooterKind.Default);
        WordHeader replacement = document.PageSetup.Header;
        replacement.AddParagraph("Replacement header");


        Assert.Empty(oldHeader.Paragraphs);
        Assert.Throws<InvalidOperationException>(() => { _ = oldField.Text; });
        Assert.Equal("Replacement header", Assert.Single(replacement.Paragraphs).Text);
    }
#endif

    [Fact]
    public void Test_RemovingMainHeaderKeepsThePartLinkedFromGlossary() {
        const string GlossaryContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml";
        const string HeaderContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
        byte[] bytes;
        using (WordDocument source = WordDocument.Create()) {
            source.PageSetup.Header.AddParagraph("Shared header");
            WordPartView header = Assert.Single(WordPackageXml.Parts(source, WordPackageView.HeaderRelationshipType));
            (WordPartView glossary, _) = WordPackageXml.AddPart(source, WordPackageXml.Main(source).PartName,
                WordPackageXml.GlossaryRelationshipType, GlossaryContentType, "/word/glossary/document.xml",
                Encoding.UTF8.GetBytes(new GlossaryDocument().OuterXml));
            OfficeIMO.Core.Internal.OpenXml.OfficeOpcEditablePackage package = glossary.Package.OwnedPackage;
            using (OfficeIMO.Core.Internal.OpenXml.OfficeOpcEditablePackage.Edit edit = package.BeginEdit()) {
                package.AddRelationship(glossary.PartName, WordPackageView.HeaderRelationshipType, header.PartName,
                    id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
                edit.Commit();
            }
            source._ownedModel!.MarkChanged();
            bytes = source.ToBytes();
        }

        using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
        WordHeader.RemoveHeaders(document, OfficeHeaderFooterKind.Default);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Empty(WordPackageXml.Parts(reopened, WordPackageView.HeaderRelationshipType));
        WordPartView glossaryPart = Assert.Single(WordPackageXml.Parts(reopened, WordPackageXml.GlossaryRelationshipType));
        WordPartView shared = Assert.Single(glossaryPart.ChildParts(), part => part.ContentType == HeaderContentType);
        Assert.Equal("Shared header", WordPackageXml.Root(shared, xml => new Header(xml)).InnerText);
    }

    [Fact]
    public void Test_RunningStoriesReadSimpleAndComplexFieldsInOrder() {
        byte[] bytes;
        using (WordDocument source = WordDocument.Create()) {
            WordHeader header = source.PageSetup.Header;
            header.AddField(WordFieldType.Page).Text = "3";
            header.AddField(WordFieldType.NumPages, advanced: true).Text = "7";
            source.PageSetup.Footer.AddField(WordFieldType.Page, advanced: true).Text = "3";
            bytes = source.ToBytes();
        }

        using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
        var headerFields = document.PageSetup.Header.Fields;
        Assert.Equal(new WordFieldType?[] { WordFieldType.Page, WordFieldType.NumPages }, headerFields.Select(field => field.FieldType));
        Assert.Equal(new[] { "3", "7" }, headerFields.Select(field => field.Text));
        Assert.Equal("3", Assert.Single(document.PageSetup.Footer.Fields).Text);
#if NET
#endif
    }

    [Fact]
    public void Test_EvenStoryEditsKeepDefaultStories() {
        using WordDocument document = WordDocument.Create();
        document.PageSetup.Header.AddParagraph("Default header");
        document.PageSetup.Footer.AddParagraph("Default footer");
        document.PageSetup.EvenPageHeader.AddParagraph("Even header");
        document.PageSetup.EvenPageFooter.AddParagraph("Even footer");
        Assert.True(document.PageSetup.DifferentOddAndEvenPages);
#if NET
#endif

        WordHeader.RemoveHeaders(document, OfficeHeaderFooterKind.Even);
        WordFooter.RemoveFooters(document, OfficeHeaderFooterKind.Even);
#if NET
#endif

        using WordDocument loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal("Default header", Assert.Single(loaded.PageSetup.Header.Paragraphs).Text);
        Assert.Equal("Default footer", Assert.Single(loaded.PageSetup.Footer.Paragraphs).Text);
        Assert.Null(loaded.PageSetup.GetHeader(OfficeHeaderFooterKind.Even));
        Assert.Null(loaded.PageSetup.GetFooter(OfficeHeaderFooterKind.Even));
        Assert.False(loaded.PageSetup.DifferentOddAndEvenPages);
    }

    [Fact]
    public void Test_SectionsAndRunningStoriesKeepTheirHandlesAfterSdkInterop() {
        using WordDocument document = WordDocument.Create();
        WordSection first = document.Sections[0];
        WordParagraph header = first.PageSetup.Header.AddParagraph("First");
        WordSection second = document.AddSection(WordSectionBreakType.Continuous);
        second.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Inches(2);
        WordField footer = second.PageSetup.Footer.AddField(WordFieldType.Page);
        footer.Text = "12";

#if NET
#endif
        Assert.Equal("First", header.Text);
        Assert.Equal(WordSectionBreakType.Continuous, second.BreakType);


        Assert.Same(first, document.Sections[0]);
        Assert.Same(second, document.Sections[1]);
        header.Text = "Updated first";
        footer.Text = "13";
        Assert.Equal("Updated first", Assert.Single(first.PageSetup.Header.Paragraphs).Text);
        Assert.Equal(global::OfficeIMO.OfficeLength.Inches(2), second.PageSetup.Margins.Left);
        Assert.Contains(document.InspectFields(), field => field.LocationKind == WordFieldLocationKind.Footer && field.ResultText == "13");
    }

    [Fact]
    public void Test_DisposedOwnedDocumentKeepsItsSections() {
        using WordDocument document = WordDocument.Create();
        IReadOnlyList<WordSection> sections = document.Sections;
        WordSection second = document.AddSection(WordSectionBreakType.OddPage);
        document.Dispose();

        Assert.Same(sections, document.Sections);
        Assert.Same(second, document.Sections[1]);
        Assert.Equal(WordSectionBreakType.OddPage, second.BreakType);
    }

    [Fact]
    public void Test_SectionEditsReadBackFromTheActiveCompatibilityBranch() {
        byte[] bytes;
        using (WordDocument source = WordDocument.Create()) {
            WordPartXml.EditSectionProperties(source.Sections[0], section => {
                var size = section.GetFirstChild<PageSize>()!;
                var choice = new AlternateContentChoice(new FootnoteProperties(), new EndnoteProperties(), size.CloneNode(true)) {
                    Requires = "w14"
                };
                var fallback = new AlternateContentFallback(size.CloneNode(true));
                size.InsertBeforeSelf(new AlternateContent(choice, fallback));
                size.Remove();
            });
            bytes = source.ToBytes();
        }

        using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
        WordSection edited = document.Sections[0];
        edited.BreakType = WordSectionBreakType.Continuous;
        edited.BreakType = WordSectionBreakType.OddPage;
        Assert.Equal(WordSectionBreakType.OddPage, edited.BreakType);
        edited.PageSetup.Size.Width = OfficeLength.Inches(9);
        Assert.Equal(OfficeLength.Inches(9), edited.PageSetup.Size.Width);
        edited.FootnoteSettings.StartNumber = 5;
        edited.EndnoteSettings.StartNumber = 7;
        Assert.Equal(5, edited.FootnoteSettings.StartNumber);
        Assert.Equal(7, edited.EndnoteSettings.StartNumber);
        edited.FootnoteSettings.StartNumber = null;
        Assert.Null(edited.FootnoteSettings.StartNumber);

        var properties = WordPartXml.Body(document).GetFirstChild<SectionProperties>()!;
        var alternate = Assert.Single(properties.Elements<AlternateContent>());
        var active = alternate.GetFirstChild<AlternateContentChoice>()!;
        Assert.Single(active.ChildElements, node => node.LocalName == "type");
        Assert.Equal(new[] { "pgSz" }, alternate.GetFirstChild<AlternateContentFallback>()!.ChildElements.Select(node => node.LocalName));
    }

    [Fact]
    public void Test_PageNumberInsertionPreservesSectionCompatibilityBranches() {
        byte[] bytes;
        using (WordDocument document = WordDocument.Create()) {
            WordPartXml.EditSectionProperties(document.Sections[0], section => {
                var size = section.GetFirstChild<PageSize>()!;
                var choice = new AlternateContentChoice(size.CloneNode(true)) { Requires = "w14" };
                size.InsertBeforeSelf(new AlternateContent(choice, new AlternateContentFallback(size.CloneNode(true))));
                size.Remove();
            });
            bytes = document.ToBytes();
        }

        using WordDocument edited = WordDocument.Load(new MemoryStream(bytes));
        edited.Sections[0].AddPageNumbering(startNumber: 2);
#if NET
#endif
        bytes = edited.ToBytes();

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        var properties = WordPartXml.Body(reopened).GetFirstChild<SectionProperties>()!;
        Assert.Collection(properties.ChildElements,
            node => {
                var alternate = Assert.IsType<AlternateContent>(node);
                Assert.NotNull(alternate.GetFirstChild<AlternateContentChoice>()?.FirstChild);
                Assert.NotNull(alternate.GetFirstChild<AlternateContentFallback>()?.FirstChild);
            },
            node => Assert.IsType<PageMargin>(node),
            node => Assert.Equal(2, Assert.IsType<PageNumberType>(node).Start!.Value));
    }

    [Fact]
    public void Test_PageNumberInsertionCanUseTheActiveSectionBranch() {
        byte[] bytes;
        using (WordDocument document = WordDocument.Create()) {
            WordPartXml.EditSectionProperties(document.Sections[0], section => {
                var margin = section.GetFirstChild<PageMargin>()!;
                var choice = new AlternateContentChoice(margin.CloneNode(true), new Columns()) { Requires = "w14" };
                var fallback = new AlternateContentFallback(margin.CloneNode(true), new Columns());
                margin.InsertBeforeSelf(new AlternateContent(choice, fallback));
                margin.Remove();
            });
            bytes = document.ToBytes();
        }

        using WordDocument edited = WordDocument.Load(new MemoryStream(bytes));
        edited.Sections[0].AddPageNumbering(startNumber: 2);
        Assert.Equal(2, edited.Sections[0].PageNumberSettings.StartNumber);
#if NET
#endif
        bytes = edited.ToBytes();

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        var properties = WordPartXml.Body(reopened).GetFirstChild<SectionProperties>()!;
        var alternate = Assert.Single(properties.Elements<AlternateContent>());
        Assert.Equal(new[] { "pgMar", "pgNumType", "cols" },
            alternate.GetFirstChild<AlternateContentChoice>()!.ChildElements.Select(node => node.LocalName));
        Assert.Equal(new[] { "pgMar", "cols" },
            alternate.GetFirstChild<AlternateContentFallback>()!.ChildElements.Select(node => node.LocalName));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void LegacyDoc_PageLayoutSettingsPreserveMarginsAndOtherDocumentFlags(bool mirrorMargins, bool gutterAtTop) {
        using WordDocument document = WordDocument.Create();
        document.Settings.MirrorMargins = mirrorMargins;
        document.Settings.GutterAtTop = gutterAtTop;
        document.Sections[0].PageSetup.DifferentOddAndEvenPages = true;
        document.Sections[0].AddEndnoteProperties(WordNumberFormat.Decimal,
            WordEndnotePosition.DocumentEnd, WordNoteNumberRestart.Continuous, startNumber: 1);
        document.Sections[0].PageSetup.Margins.Gutter = global::OfficeIMO.OfficeLength.Points(20D);
        document.AddParagraph("Margin settings");
        // Turned on after the content, which would otherwise be recorded as an insertion.
        document.Settings.TrackRevisions = true;
        byte[] bytes = document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc });

        // Check the MS-DOC wire contract independently of the importer.
        byte[] wordStream = ReadCompoundStream(bytes, "WordDocument");
        byte[] tableStream = ReadCompoundStream(bytes, "1Table");
        int dopOffset = BitConverter.ToInt32(wordStream, 0x192);
        int dopLength = BitConverter.ToInt32(wordStream, 0x196);
        Assert.InRange(dopOffset, 0, tableStream.Length - dopLength);
        Assert.True(dopLength >= (gutterAtTop ? 84 : 56));
        Assert.Equal(mirrorMargins, (tableStream[dopOffset + 6] & 0x20) != 0);
        if (dopLength >= 84) Assert.Equal(gutterAtTop, (tableStream[dopOffset + 83] & 0x80) != 0);

        using var source = new MemoryStream(bytes);
        using WordDocument loaded = WordDocument.Load(source);
        Assert.Equal(mirrorMargins, loaded.Settings.MirrorMargins);
        Assert.Equal(gutterAtTop, loaded.Settings.GutterAtTop);
        Assert.True(loaded.Settings.TrackRevisions);
        Assert.True(loaded.Sections[0].PageSetup.DifferentOddAndEvenPages);
        Assert.Equal(400U, checked((uint)(loaded.Sections[0].PageSetup.Margins.Gutter.GetValueOrDefault().ToTwips())));
        Assert.Equal(EndnotePositionValues.DocumentEnd,
            WordPartXml.SectionProperties(loaded.Sections[0]).GetFirstChild<EndnoteProperties>()!.EndnotePosition!.Val!.Value);
        Assert.Equal("Margin settings", Assert.Single(loaded.Paragraphs).Text);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void PageLayout_ImplicitOnOffValuesRemainEnabledThroughNativeDoc(bool topGutter) {
        using WordDocument document = WordDocument.Create();
        if (topGutter) {
            WordPartXml.EditSettings(document, settings => settings.AddChild(new GutterAtTop(), true));
            Assert.True(document.Settings.GutterAtTop);
        } else {
            WordPartXml.EditSectionProperties(document.Sections[0], properties => properties.AddChild(new GutterOnRight(), true));
            Assert.True(document.Sections[0].RtlGutter);
        }
        document.AddParagraph("Implicit gutter");
        using var source = new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc }));
        using WordDocument loaded = WordDocument.Load(source);
        Assert.Equal(topGutter, loaded.Settings.GutterAtTop);
        Assert.Equal(!topGutter, loaded.Sections[0].RtlGutter);
        loaded.Settings.GutterAtTop = false;
        loaded.Sections[0].RtlGutter = false;
        Assert.False(loaded.Settings.GutterAtTop);
        Assert.False(loaded.Sections[0].RtlGutter);
    }

    [Fact]
    public void PageLayout_RightGutterInsertionRetainsSectionSchemaOrder() {
        using WordDocument document = WordDocument.Create();
        WordPartXml.EditSectionProperties(document.Sections[0], properties => properties.AddChild(new DocGrid { Type = DocGridValues.Lines }, true));
        var validator = new OpenXmlValidator();
        Assert.Empty(validator.Validate(WordPartXml.SectionProperties(document.Sections[0])));
        document.Sections[0].RtlGutter = true;
        Assert.Empty(validator.Validate(WordPartXml.SectionProperties(document.Sections[0])));
    }

    [Theory]
    [InlineData(" true ", true)]
    [InlineData("\t0\n", false)]
    public void PageLayoutSettingsReadOnOffValuesWithSchemaWhitespace(string value, bool expected) {
        using WordDocument document = WordDocument.Create();
        document.Settings.MirrorMargins = true;
        document.GetSettingsRoot().WChild("mirrorMargins").SetAttribute(WordXml.W, "val", value);

        Assert.Equal(expected, document.Settings.MirrorMargins);
    }
}
