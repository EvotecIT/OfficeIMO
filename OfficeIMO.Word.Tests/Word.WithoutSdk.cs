using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;
#if NET

/// <summary>
/// Documents that load without the Open XML SDK read and edit paragraphs, runs, text and basic formatting on OfficeIMO's
/// own Open XML layer. Each test runs the same steps through that path and through the SDK path and expects the same
/// result, or checks how the two meet when a caller mixes OfficeIMO with direct SDK edits.
/// </summary>
public sealed class WordWithoutSdkTests {
    private static readonly XNamespace Wn = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly string Documents = Path.Combine(AppContext.BaseDirectory, "Documents");
    // Whether the last read or save through the helpers below finished without opening the SDK.
    private static bool _lastRunStayedOwned;

    [Fact]
    public void InlineMediaSkipsExtensionListsAndLeavesTheTerminalListLast() {
        byte[] source = CreatePackage(BodyXml("""
            <w:p xmlns:v="urn:schemas-microsoft-com:vml" xmlns:ex="urn:officeimo:extension"
                 xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="ex">
              <w:r><w:t>Before shapes</w:t>
                <mc:AlternateContent>
                  <mc:Choice Requires="ex"><w:pict><v:rect id="inactive"/></w:pict></mc:Choice>
                  <mc:Fallback><w:pict><v:rect id="visible"/></w:pict></mc:Fallback>
                </mc:AlternateContent>
                <ex:extLst><w:pict><v:rect id="opaque"/></w:pict></ex:extLst>
              </w:r>
            </w:p>
            """));
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        Assert.Single(document.Shapes);
        document.Paragraphs[0].AddShape(OfficeLength.Points(50), OfficeLength.Points(30));
        Assert.Equal(2, document.Shapes.Count);
        byte[] saved = document.ToBytes();
        Assert.True(document.IsSdkDeferred);
        Assert.Empty(document.OpenXmlSdkFallbacks);

        XNamespace extension = "urn:officeimo:extension";
        XElement before = Assert.Single(ReadPart(source, "word/document.xml").Descendants(Wn + "r"));
        XElement after = Assert.Single(ReadPart(saved, "word/document.xml").Descendants(Wn + "r"));
        Assert.True(XNode.DeepEquals(before.Element(extension + "extLst"), after.Elements().Last()));
        Assert.True(XNode.DeepEquals(before.Element(Mc + "AlternateContent"), after.Element(Mc + "AlternateContent")));
    }

    [Fact]
    public void InlineControlsSkipExtensionListsAndInactiveCompatibilityBranches() {
        byte[] source = CreatePackage(BodyXml("""
            <w:p xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                 xmlns:ex="urn:officeimo:extension" mc:Ignorable="ex">
              <mc:AlternateContent>
                <mc:Choice Requires="ex"><w:sdt><w:sdtPr><w:tag w:val="hidden"/></w:sdtPr><w:sdtContent/></w:sdt></mc:Choice>
                <mc:Fallback><w:sdt><w:sdtPr><w:tag w:val="shown"/></w:sdtPr><w:sdtContent><w:r><w:t>Old</w:t></w:r></w:sdtContent></w:sdt></mc:Fallback>
              </mc:AlternateContent>
              <ex:extLst><w:sdt><w:sdtPr><w:tag w:val="opaque"/></w:sdtPr><w:sdtContent/></w:sdt></ex:extLst>
            </w:p>
            """));
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        WordStructuredDocumentTag visible = Assert.Single(document.StructuredDocumentTags);
        Assert.Equal("shown", visible.Tag);
        visible.Text = "New";
        document.Paragraphs[0].AddCheckBox(true, tag: "added");
        Assert.Equal(new[] { "shown", "added" }, document.StructuredDocumentTags.Select(control => control.Tag));
        Assert.True(Assert.Single(document.CheckBoxes).IsChecked);
        byte[] saved = document.ToBytes();
        Assert.True(document.IsSdkDeferred);
        Assert.Empty(document.OpenXmlSdkFallbacks);

        XNamespace extension = "urn:officeimo:extension";
        XElement original = Assert.Single(ReadPart(source, "word/document.xml").Descendants(Wn + "p"));
        XElement edited = Assert.Single(ReadPart(saved, "word/document.xml").Descendants(Wn + "p"));
        Assert.True(XNode.DeepEquals(original.Descendants(Mc + "Choice").Single(), edited.Descendants(Mc + "Choice").Single()));
        Assert.True(XNode.DeepEquals(original.Element(extension + "extLst"), edited.Elements().Last()));
        Assert.Equal("New", edited.Descendants(Mc + "Fallback").Single().Descendants(Wn + "t").Single().Value);
    }

    [Fact]
    public void ParagraphBordersSkipExtensionAndInactiveMarkupWhenReadingAndEditing() {
        const string extensions = "urn:officeimo:extension";
        byte[] source = CreatePackage(BodyXml("""
            <w:p><w:pPr xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                       xmlns:ex="urn:officeimo:extension" mc:Ignorable="ex">
              <mc:AlternateContent>
                <mc:Choice Requires="ex"><w:pBdr><w:top w:val="double"/></w:pBdr></mc:Choice>
                <mc:Fallback><w:keepNext/></mc:Fallback>
              </mc:AlternateContent>
              <ex:extLst><w:pBdr><w:top w:val="dashed"/></w:pBdr></ex:extLst>
            </w:pPr><w:r><w:t>New border</w:t></w:r></w:p>
            <w:p><w:pPr xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                       xmlns:ex="urn:officeimo:extension" mc:Ignorable="ex">
              <w:pBdr><w:left w:val="double"/><ex:extLst><w:top w:val="dashed"/></ex:extLst></w:pBdr>
            </w:pPr><w:r><w:t>Existing border</w:t></w:r></w:p>
            """));

        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        WordParagraphBorders added = document.Paragraphs[0].Borders;
        WordParagraphBorders existing = document.Paragraphs[1].Borders;
        Assert.Equal(WordBorder.None, added.Type);
        Assert.Null(added.TopStyle);
        Assert.Null(existing.TopStyle);
        Assert.Equal(WordBorderStyle.Double, existing.LeftStyle);

        added.Type = WordBorder.Shadow;
        existing.TopStyle = WordBorderStyle.Single;
        byte[] saved = document.ToBytes();
        Assert.True(document.IsSdkDeferred);
        Assert.Empty(document.OpenXmlSdkFallbacks);

        XNamespace extension = extensions;
        XElement[] original = ReadPart(source, "word/document.xml").Descendants(Wn + "pPr").ToArray();
        XElement[] edited = ReadPart(saved, "word/document.xml").Descendants(Wn + "pPr").ToArray();
        Assert.Equal(Wn + "pBdr", edited[0].Elements().First().Name);
        Assert.Equal(extension + "extLst", edited[0].Elements().Last().Name);
        Assert.True(XNode.DeepEquals(original[0].Element(extension + "extLst"), edited[0].Element(extension + "extLst")));
        Assert.True(XNode.DeepEquals(original[0].Element(Mc + "AlternateContent"), edited[0].Element(Mc + "AlternateContent")));
        XElement border = edited[1].Element(Wn + "pBdr")!;
        Assert.Equal(new[] { Wn + "top", Wn + "left", extension + "extLst" }, border.Elements().Select(element => element.Name));
        Assert.True(XNode.DeepEquals(original[1].Element(Wn + "pBdr")!.Element(extension + "extLst"),
            border.Element(extension + "extLst")));

        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));
        Assert.Equal(WordBorder.Shadow, reopened.Paragraphs[0].Borders.Type);
        Assert.Equal(WordBorderStyle.Single, reopened.Paragraphs[1].Borders.TopStyle);
    }

    [Fact]
    public void ParagraphOverridesTabsBreaksAndRevisionsEditOnlyVisibleMarkup() {
        byte[] source = CreatePackage(BodyXml("""
            <w:p xmlns:ex="urn:officeimo:extension">
              <w:pPr><ex:extLst><w:keepNext w:val="true"/><w:tabs><w:tab w:val="right" w:pos="90"/></w:tabs></ex:extLst></w:pPr>
              <w:r><w:t>Body</w:t></w:r>
              <ex:extLst><w:r><w:br w:type="page"/></w:r></ex:extLst>
            </w:p>
            """));
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        WordParagraph paragraph = Assert.Single(document.Paragraphs);
        Assert.Null(paragraph.KeepWithNextOverride);
        Assert.Empty(paragraph.TabStops);
        Assert.Null(paragraph.Break);

        paragraph.KeepWithNextOverride = false;
        paragraph.OutlineLevel = 2;
        WordTabStop stop = paragraph.AddTabStop(OfficeLength.Points(22), WordTabAlignment.Center);
        stop.Leader = WordTabLeader.Dot;
        Assert.NotNull(paragraph.AddTab().Tab);
        Assert.Equal(WordBreakType.Column, paragraph.AddBreak(WordBreakType.Column).Break?.BreakType);
        paragraph.AddInsertedText(" visible", "Test Author", new DateTime(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc));
        paragraph.AddText(" last");
        byte[] saved = document.ToBytes();
        Assert.True(document.IsSdkDeferred);

        XNamespace extension = "urn:officeimo:extension";
        XElement original = ReadPart(source, "word/document.xml").Descendants(Wn + "p").First();
        XElement edited = ReadPart(saved, "word/document.xml").Descendants(Wn + "p").First();
        Assert.True(XNode.DeepEquals(original.Element(extension + "extLst"), edited.Elements().Last()));
        Assert.Equal("false", (string?)edited.Element(Wn + "pPr")!.Element(Wn + "keepNext")!.Attribute(Wn + "val"));
        Assert.Equal(" visible", edited.Element(Wn + "ins")!.Descendants(Wn + "t").Single().Value);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));
        WordParagraph restored = reopened.Paragraphs[0];
        Assert.Equal(2, restored.OutlineLevel);
        WordTabStop restoredStop = Assert.Single(restored.TabStops);
        Assert.Equal(WordTabLeader.Dot, restoredStop.Leader);
        Assert.Equal(OfficeLength.Points(22), restoredStop.Position);
    }

    [Fact]
    public void EquationsProjectAndRoundTripWithoutReadingMatchingExtensionNodes() {
        const string omml = """
            <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:ex="urn:officeimo:extension">
              <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
                <mc:Choice Requires="w14"><m:r><m:t>x</m:t></m:r></mc:Choice>
                <mc:Fallback><m:r><m:t>ignored by compatibility</m:t></m:r></mc:Fallback>
              </mc:AlternateContent>
              <ex:extLst><m:r><m:t>ignored by the extension list</m:t></m:r></ex:extLst>
            </m:oMath>
            """;
        Assert.Equal("x", WordMathMarkup.FromOmml(omml).ToPlainText());

        using WordDocument document = WordDocument.Create();
        WordEquation added = document.AddParagraph("Body").AddEquation(omml);
        Assert.Equal("x", added.Text);
        byte[] saved = document.ToBytes();
        Assert.True(document.IsSdkDeferred);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));
        WordEquation equation = Assert.Single(reopened.Equations);
        Assert.Equal("x", equation.Text);
        Assert.Equal("x", equation.ToLatex());
        Assert.IsType<WordSection>(equation.Paragraph.Parent);
        Assert.Equal("Body", Assert.Single(reopened.Paragraphs[0].GetRuns()).Text);
        Assert.Equal("x", Assert.Single(reopened.Paragraphs, paragraph => paragraph.IsEquation).Text);
        Assert.True(reopened.IsSdkDeferred);
    }

    [Fact]
    public void ComplexEquationFieldStaysEditableAndSkipsExtensionFields() {
        byte[] source = CreatePackage(BodyXml("""
            <w:p xmlns:ex="urn:officeimo:extension">
              <w:r><w:fldChar w:fldCharType="begin"/></w:r>
              <w:r><w:instrText xml:space="preserve"> EQ x </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
              <w:r><w:t>visible</w:t></w:r>
              <w:r><w:fldChar w:fldCharType="end"/></w:r>
              <ex:extLst><w:fldSimple w:instr=" EQ hidden "><w:r><w:t>hidden</w:t></w:r></w:fldSimple></ex:extLst>
            </w:p>
            """));
        using WordDocument document = WordDocument.Load(new MemoryStream(source));

        WordEquation equation = Assert.Single(document.Equations);
        Assert.Equal(WordEquationRepresentation.EquationField, equation.Representation);
        Assert.Equal(" EQ x ", equation.FieldInstruction);
        Assert.Equal("visible", Assert.Single(document.Paragraphs).Text);
        equation.Text = "edited";
        Assert.True(document.IsSdkDeferred);

        byte[] saved = document.ToBytes();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));
        Assert.Equal("edited", Assert.Single(reopened.Equations).Text);
        Assert.True(reopened.IsSdkDeferred);
    }

    [Fact]
    public void RemovingACommentThreadLeavesMatchingExtensionMarkersAlone() {
        byte[] source = CreatePackage(BodyXml("""
            <w:p xmlns:ex="urn:officeimo:extension">
              <w:r><w:t>Reviewed text</w:t></w:r>
              <ex:extLst><w:commentRangeStart w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></ex:extLst>
            </w:p>
            """));
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        WordComment comment = Assert.Single(document.Paragraphs).AddComment("Test Author", "TA", "A comment");
        WordComment reply = comment.AddReply("Test Reviewer", "TR", "A reply").MarkResolved();
        Assert.Equal(comment.ParaId, reply.ParentParaId);
        Assert.True(reply.IsResolved);
        Assert.Equal("A reply", Assert.Single(comment.Replies).Text);

        comment.DeleteThread();
        Assert.Empty(document.Comments);
        byte[] saved = document.ToBytes();
        Assert.True(document.IsSdkDeferred);

        XNamespace extension = "urn:officeimo:extension";
        XElement paragraph = ReadPart(saved, "word/document.xml").Descendants(Wn + "p").First();
        Assert.Empty(paragraph.Elements(Wn + "commentRangeStart"));
        XElement preserved = Assert.Single(paragraph.Elements(extension + "extLst"));
        Assert.Equal("1", (string?)Assert.Single(preserved.Elements(Wn + "commentRangeStart")).Attribute(Wn + "id"));
        Assert.Single(preserved.Descendants(Wn + "commentReference"));
    }

    [Fact]
    public void PlainDocumentLoadsReadsEditsAndSavesWithoutTheSdk() {
        byte[] source = CreatePackage(BodyXml(
            "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">Bold </w:t></w:r><w:r><w:t>plain</w:t></w:r></w:p>"
            + "<w:p><w:r><w:t xml:space=\"preserve\">  edges  </w:t></w:r><w:r><w:t>  trimmed  </w:t></w:r></w:p>"));

        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        Assert.True(document.IsSdkDeferred);

        List<WordParagraph> paragraphs = document.Paragraphs;
        Assert.Equal(new[] { "Bold ", "plain", "  edges  ", "trimmed" }, paragraphs.Select(paragraph => paragraph.Text));
        Assert.Equal(new[] { true, false, false, false }, paragraphs.Select(paragraph => paragraph.Bold));

        WordParagraph added = document.AddParagraph("Added");
        added.Italic = true;
        added.FontSize = OfficeLength.Points(12);
        using var saved = new MemoryStream();
        document.Save(saved);

        Assert.True(document.IsSdkDeferred);
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved.ToArray()));
        WordParagraph last = reopened.Paragraphs.Last();
        Assert.Equal("Added", last.Text);
        Assert.True(last.Italic);
        Assert.Equal(12D, last.FontSize?.ToPoints());
    }

    [Fact]
    public void CreatedDocumentsMatchTheSdkPath() {
        var edits = new Dictionary<string, Action<WordDocument>> {
            ["empty"] = _ => { },
            ["standard"] = StandardEdit,
            ["styled"] = document => {
                WordParagraph heading = document.AddParagraph("Heading");
                heading.Style = WordParagraphStyles.Heading1;
                heading.ParagraphAlignment = WordParagraphAlignment.Center;
                document.AddParagraph("Title").Style = WordParagraphStyles.Title;
                document.AddParagraph("Body").Style = WordParagraphStyles.Normal;
            },
            ["many"] = document => {
                for (int index = 0; index < 50; index++) {
                    WordParagraph paragraph = document.AddParagraph("Paragraph " + index);
                    paragraph.Bold = index % 2 == 0;
                    paragraph.FontSize = OfficeLength.Points(10 + index % 5);
                    paragraph.Color = OfficeColor.FromRgb(0x1F, 0x4E, 0x79);
                }
            },
        };
        foreach (KeyValuePair<string, Action<WordDocument>> edit in edits) {
            byte[] sdk = CreateAndSave(withoutSdk: false, edit.Value, out _);
            byte[] owned = CreateAndSave(withoutSdk: true, edit.Value, out bool stayedOwned);
            Assert.True(stayedOwned, edit.Key);
            AssertSamePackage(sdk, owned, "created, " + edit.Key);
        }
    }

    private static byte[] CreateAndSave(bool withoutSdk, Action<WordDocument> edit, out bool stayedOwned) {
        bool previous = WordDocument.DisableOwnedOpenXmlForTesting.Value;
        WordDocument.DisableOwnedOpenXmlForTesting.Value = !withoutSdk;
        try {
            using WordDocument document = WordDocument.Create();
            edit(document);
            using var output = new MemoryStream();
            document.Save(output);
            stayedOwned = document.IsSdkDeferred;
            return output.ToArray();
        } finally {
            WordDocument.DisableOwnedOpenXmlForTesting.Value = previous;
        }
    }

    [Fact]
    public void StylesResolveToTheDocumentsOwnDefinitionsLikeTheSdkPath() {
        const string styles = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
            + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Standard\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"paragraph\" w:styleId=\"berschrift1\"><w:name w:val=\"heading 1\"/><w:basedOn w:val=\"Standard\"/><w:next w:val=\"Standard\"/></w:style>"
            + "</w:styles>";
        const string settings = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"/>";
        byte[] source = CreatePackage(BodyXml("<w:p><w:pPr><w:pStyle w:val=\"berschrift1\"/></w:pPr><w:r><w:t>Kapitel</w:t></w:r></w:p>"),
            extraParts: new Dictionary<string, string> { ["word/styles.xml"] = styles, ["word/settings.xml"] = settings },
            extraContentTypes: "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>"
                + "<Override PartName=\"/word/settings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml\"/>",
            documentRelationships: "<Relationship Id=\"rStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
                + "<Relationship Id=\"rSettings\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings\" Target=\"settings.xml\"/>");
        void Edit(WordDocument document) {
            Assert.Equal(WordParagraphStyles.Heading1, document.Paragraphs[0].Style);
            document.AddParagraph("Weiter").Style = WordParagraphStyles.Heading1;
            document.AddParagraph("Text").Style = WordParagraphStyles.Normal;
        }
        byte[] sdk = EditAndSave(source, false, Edit)!;
        byte[] owned = EditAndSave(source, true, Edit)!;
        Assert.True(_lastRunStayedOwned);
        AssertSamePackage(sdk, owned, "localized styles");
        Assert.Equal(new[] { "berschrift1", "berschrift1", "Standard" },
            ReadPart(owned, "word/document.xml").Descendants(Wn + "pStyle").Select(style => (string?)style.Attribute(Wn + "val")));
    }

    [Fact]
    public void CharacterStylesTheDocumentDefinesApplyLikeTheSdkPath() {
        const string styles = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
            + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"character\" w:styleId=\"Heading1Char\"><w:name w:val=\"Heading 1 Char\"/></w:style>"
            + "</w:styles>";
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:rPr><w:rStyle w:val=\"Heading1Char\"/></w:rPr><w:t>Styled</w:t></w:r></w:p>"),
            extraParts: new Dictionary<string, string> { ["word/styles.xml"] = styles },
            extraContentTypes: "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>",
            documentRelationships: "<Relationship Id=\"rStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
        void Defined(WordDocument document) {
            Assert.Equal(WordCharacterStyles.Heading1Char, document.Paragraphs[0].CharacterStyle);
            document.AddParagraph("More").CharacterStyleId = "Heading1Char";
            document.Paragraphs[0].CharacterStyle = null;
        }
        byte[] sdk = EditAndSave(source, false, Defined)!;
        byte[] owned = EditAndSave(source, true, Defined)!;
        Assert.True(_lastRunStayedOwned);
        AssertSamePackage(sdk, owned, "defined character style");

        // A style the document lacks comes from the same library on both package paths.
        void Missing(WordDocument document) => document.AddParagraph("Heading").CharacterStyle = WordCharacterStyles.Heading2Char;
        AssertSamePackage(EditAndSave(source, false, Missing)!, EditAndSave(source, true, Missing)!, "missing character style");
        Assert.True(_lastRunStayedOwned);
    }

    [Fact]
    public void ReadsMatchTheSdkPathOnTheTestDocuments() {
        int compared = 0;
        foreach (string path in Directory.EnumerateFiles(Documents, "*.docx").OrderBy(file => file, StringComparer.Ordinal)) {
            byte[] bytes = File.ReadAllBytes(path);
            List<string>? sdk = ReadParagraphs(bytes, withoutSdk: false);
            List<string>? owned = ReadParagraphs(bytes, withoutSdk: true);
            if (sdk == null) {
                Assert.Null(owned);
                continue;
            }
            Assert.Equal(sdk, owned);
            if (_lastRunStayedOwned) compared++;
        }
        Assert.True(compared > 20, $"Only {compared} documents were read without the SDK.");
    }

    [Fact]
    public void EditsAndSavesMatchTheSdkPathOnTheTestDocuments() {
        int compared = 0;
        foreach (string path in Directory.EnumerateFiles(Documents, "*.docx").OrderBy(file => file, StringComparer.Ordinal)) {
            byte[] bytes = File.ReadAllBytes(path);
            byte[]? sdk = EditAndSave(bytes, withoutSdk: false);
            byte[]? owned = EditAndSave(bytes, withoutSdk: true);
            if (sdk == null) {
                Assert.Null(owned);
                continue;
            }
            AssertSamePackage(sdk, owned!, Path.GetFileName(path));
            if (_lastRunStayedOwned) compared++;
        }
        // Documents with tables still save through the SDK, so fewer of them count here than for reads.
        Assert.True(compared > 15, $"Only {compared} documents were edited and saved without the SDK.");
    }

    [Fact]
    public void TextSetterKeepsPageBreaksAndWritesTabsAndLineBreaksLikeTheSdkPath() {
        byte[] source = CreatePackage(BodyXml(
            "<w:p><w:r><w:t>one</w:t><w:br w:type=\"page\"/><w:t>two</w:t><w:tab/><w:t>three</w:t></w:r></w:p>"));
        void Edit(WordDocument document) {
            WordParagraph paragraph = Assert.Single(document.Paragraphs);
            Assert.Equal("one\u2028two\tthree", paragraph.Text);
            paragraph.Text = "first\u2028second\tthird\nfourth";
            paragraph.AddText("a\nb");
        }
        AssertSamePackage(EditAndSave(source, false, Edit)!, EditAndSave(source, true, Edit)!, "breaks");
    }

    [Fact]
    public void FormattingMembersMatchTheSdkPath() {
        byte[] source = CreatePackage(BodyXml(
            "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Calibri\"/><w:b w:val=\"0\"/><w:u w:val=\"single\" w:color=\"FF0000\"/><w:sz w:val=\"30\"/>"
            + "<w:highlight w:val=\"green\"/><w:caps/></w:rPr><w:t>formatted</w:t></w:r></w:p><w:p/>"));
        string Read(WordDocument document) => string.Join("|", document.Paragraphs.Select(paragraph =>
            $"{paragraph.Bold},{paragraph.Italic},{paragraph.Underline},{paragraph.Strikethrough},{paragraph.DoubleStrikethrough},"
            + $"{paragraph.FontSize},{paragraph.Color},{paragraph.FontFamily},{paragraph.Highlight},{paragraph.CapsStyle}"));
        void Edit(WordDocument document) {
            Assert.Equal(Read(Open(source, false)), Read(document));
            List<WordParagraph> paragraphs = document.Paragraphs;
            WordParagraph first = paragraphs[0];
            first.Bold = true;
            first.Underline = WordUnderlineStyle.Wave;
            first.DoubleStrikethrough = true;
            first.FontSize = null;
            first.Highlight = null;
            first.CapsStyle = WordCapsStyle.SmallCaps;
            first.FontFamily = "Arial";
            Assert.True(OfficeColor.TryParseHex("336699", out OfficeColor color));
            first.Color = color;
            WordParagraph empty = paragraphs[1];
            empty.Highlight = null;
            empty.Strikethrough = true;
            empty.Text = "now with text";
        }
        AssertSamePackage(EditAndSave(source, false, Edit)!, EditAndSave(source, true, Edit)!, "formatting");
    }

    [Fact]
    public void FormattingSetOnAnSdkDocumentReadsBackThroughTheSdkTypes() {
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:t>Text</w:t></w:r></w:p>"));
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        Body body = document._wordprocessingDocument.MainDocumentPart!.Document!.Body!;
        WordParagraph paragraph = document.Paragraphs[0];
        paragraph.Bold = true;
        paragraph.Hidden = true;
        paragraph.KerningMinimumFontSize = OfficeLength.Points(12);
        paragraph.CharacterScale = 150;
        paragraph.BackgroundColor = OfficeColor.FromRgb(0x11, 0x22, 0x33);
        paragraph.Highlight = WordHighlightColor.Yellow;
        paragraph.CapsStyle = WordCapsStyle.SmallCaps;
        paragraph.FontFamily = "Arial";
        paragraph.Language = "pl-PL";
        paragraph.KeepWithNext = true;
        paragraph.ShadingPattern = WordShadingPattern.Percent10;
        paragraph.LineSpacing = WordLineSpacing.Exact(OfficeLength.Points(14));

        // Elements the handle adds to an SDK document are the SDK's typed classes, as its typed members made them.
        Paragraph sdkParagraph = body.Elements<Paragraph>().Single();
        RunProperties run = sdkParagraph.GetFirstChild<Run>()!.RunProperties!;
        Assert.True(run.Bold!.Val!.Value);
        Assert.True(run.Vanish!.Val!.Value);
        Assert.Equal(24U, run.Kern!.Val!.Value);
        Assert.Equal(150, run.CharacterScale!.Val!.Value);
        Assert.Equal("112233", run.Shading!.Fill!.Value);
        Assert.Equal(ShadingPatternValues.Clear, run.Shading.Val!.Value);
        Assert.Equal(HighlightColorValues.Yellow, run.Highlight!.Val!.Value);
        Assert.NotNull(run.SmallCaps);
        Assert.Equal("Arial", run.RunFonts!.Ascii!.Value);
        Assert.Equal("pl-PL", run.Languages!.Val!.Value);
        ParagraphProperties properties = sdkParagraph.ParagraphProperties!;
        Assert.NotNull(properties.KeepNext);
        Assert.Equal(ShadingPatternValues.Percent10, properties.Shading!.Val!.Value);
        Assert.Equal(LineSpacingRuleValues.Exact, properties.SpacingBetweenLines!.LineRule!.Value);
        Assert.Equal("280", properties.SpacingBetweenLines.Line!.Value);
    }

    [Fact]
    public void RetainedParagraphsPreservePendingEditsWhenThePackageTransitions() {
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:t>Original</w:t></w:r></w:p>"));
        using var output = new MemoryStream();
        using (WordDocument document = WordDocument.Load(new MemoryStream(source))) {
            WordParagraph original = document.Paragraphs[0];
            original.Bold = true;
            WordParagraph before = document.AddParagraph("Added before the SDK opened");
            Assert.True(document.IsSdkDeferred);

            WordprocessingDocument package = document._wordprocessingDocument;
            Assert.False(document.IsSdkDeferred);
            Assert.Single(document.OpenXmlSdkFallbacks);
            Body body = package.MainDocumentPart!.Document!.Body!;
            Assert.Equal("Original", body.Elements<Paragraph>().First().InnerText);
            body.InsertBefore(new Paragraph(new Run(new Text("Added through the SDK"))), body.GetFirstChild<SectionProperties>());

            // Paragraphs handed out before the SDK opened now edit the SDK package.
            before.Italic = true;
            original.Text = "Original, edited";
            document.AddParagraph("Added after the SDK opened").Underline = WordUnderlineStyle.Single;
            document.Save(output);
        }

        using WordDocument reopened = WordDocument.Load(new MemoryStream(output.ToArray()));
        List<WordParagraph> paragraphs = reopened.Paragraphs;
        Assert.Equal(new[] { "Original, edited", "Added before the SDK opened", "Added through the SDK", "Added after the SDK opened" },
            paragraphs.Select(paragraph => paragraph.Text));
        Assert.True(paragraphs[0].Bold);
        Assert.True(paragraphs[1].Italic);
        Assert.Equal(WordUnderlineStyle.Single, paragraphs[3].Underline);
    }

    [Fact]
    public void ParagraphsHandedOutBeforeTheSdkOpenedFollowTheirElementsThroughLaterEdits() {
        byte[] source = CreatePackage(BodyXml(
            "<w:p><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p><w:p><w:r><w:t>C</w:t></w:r></w:p>"));
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        List<WordParagraph> paragraphs = document.Paragraphs;
        Assert.True(document.IsSdkDeferred);

        // Editing one paragraph keeps the other handles on their own elements.
        paragraphs[0].Remove();
        Assert.True(document.IsSdkDeferred);
        Assert.Equal("B", paragraphs[1].Text);
        paragraphs[1].Remove();
        paragraphs[2].Bold = true;

        WordParagraph remaining = Assert.Single(document.Paragraphs);
        Assert.Equal("C", remaining.Text);
        Assert.True(remaining.Bold);

        // A paragraph the SDK inserts in front doesn't take the place of one handed out before.
        Body body = document._wordprocessingDocument.MainDocumentPart!.Document!.Body!;
        body.PrependChild(new Paragraph(new Run(new Text("Inserted"))));
        paragraphs[2].Text = "C, edited";
        Assert.Equal(new[] { "Inserted", "C, edited" }, body.Elements<Paragraph>().Select(paragraph => paragraph.InnerText));
    }

    [Fact]
    public void BookmarkParagraphsKeepTheirBookmarkWhenTheyGetARun() {
        byte[] source = CreatePackage(BodyXml(
            "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"Mark\"/><w:r><w:t>Text</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>"));
        foreach (bool withoutSdk in new[] { false, true }) {
            using WordDocument document = Open(source, withoutSdk);
            WordParagraph bookmark = document.Paragraphs.Single(paragraph => paragraph.IsBookmark);
            bookmark.Bold = true;
            Assert.True(bookmark.IsBookmark, withoutSdk ? "owned" : "SDK");
            Assert.Equal("Mark", bookmark.Bookmark!.Name);
        }
        void Edit(WordDocument document) => document.Paragraphs.Single(paragraph => paragraph.IsBookmark).Text = "Added";
        AssertSamePackage(EditAndSave(source, false, Edit)!, EditAndSave(source, true, Edit)!, "bookmark");
    }

    [Fact]
    public void SaveRepairsEmptyCellsInNoteTablesWithoutOpeningTheSdk() {
        const string footnotes = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:footnotes xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
            + "<w:footnote w:id=\"1\"><w:tbl><w:tr><w:tc/></w:tr></w:tbl><w:p/></w:footnote></w:footnotes>";
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:t>Text</w:t></w:r></w:p>"),
            extraParts: new Dictionary<string, string> { ["word/footnotes.xml"] = footnotes },
            extraContentTypes: "<Override PartName=\"/word/footnotes.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml\"/>",
            documentRelationships: "<Relationship Id=\"rNotes\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes\" Target=\"footnotes.xml\"/>");
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        document.AddParagraph("Added");
        byte[] saved = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XElement cell = Assert.Single(ReadPart(saved, "word/footnotes.xml").Descendants(w + "tc"));
        Assert.Single(cell.Elements(w + "p"));
    }

    [Fact]
    public void SaveKeepsCleanupNumberingAfterTheNumberingInstances() {
        const string numbering = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
            + "<w:abstractNum w:abstractNumId=\"0\"/><w:numIdMacAtCleanup w:val=\"1\"/><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:t>Text</w:t></w:r></w:p>"),
            extraParts: new Dictionary<string, string> { ["word/numbering.xml"] = numbering },
            extraContentTypes: "<Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/>",
            documentRelationships: "<Relationship Id=\"rNumbering\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/>");
        byte[] saved = EditAndSave(source, true, document => document.AddParagraph("Added"))!;
        Assert.Equal(new[] { "abstractNum", "num", "numIdMacAtCleanup" },
            ReadPart(saved, "word/numbering.xml").Root!.Elements().Select(element => element.Name.LocalName));
    }

    [Fact]
    public void SaveKeepsExternalRelationshipTargets() {
        const string external = "<Relationship Id=\"rLink\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"/word/guide.pdf\" TargetMode=\"External\"/>";
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:t>Text</w:t></w:r></w:p>"), documentRelationships: external);
        void Edit(WordDocument document) => document.AddParagraph("Added");
        foreach (bool withoutSdk in new[] { false, true }) {
            XElement link = ReadPart(EditAndSave(source, withoutSdk, Edit)!, "word/_rels/document.xml.rels").Root!.Elements()
                .Single(relationship => (string?)relationship.Attribute("Id") == "rLink");
            Assert.Equal("/word/guide.pdf", (string?)link.Attribute("Target"));
        }
    }

    [Fact]
    public void CharacterLimitCoversEveryXmlPart() {
        string header = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:hdr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:p><w:r><w:t>"
            + new string('x', 4000) + "</w:t></w:r></w:p></w:hdr>";
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:t>Text</w:t></w:r></w:p>").Replace("<w:sectPr>",
                "<w:sectPr><w:headerReference xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" w:type=\"default\" r:id=\"rHeader\"/>"),
            extraParts: new Dictionary<string, string> { ["word/header1.xml"] = header },
            extraContentTypes: "<Override PartName=\"/word/header1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/>",
            documentRelationships: "<Relationship Id=\"rHeader\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/header\" Target=\"header1.xml\"/>");
        // The SDK path rejects the header when it loads it; the owned path must not accept the document instead.
        WordDocument Load(long limit) =>
            WordDocument.Load(new MemoryStream(source), new WordLoadOptions { OpenSettings = new OfficeOpenXmlLoadSettings { MaxCharactersInPart = limit } });
        Assert.Throws<System.Xml.XmlException>(() => Load(2000));
        using WordDocument permitted = Load(8000);
        Assert.True(permitted.IsSdkDeferred);
    }

    [Fact]
    public void ParagraphsStayReadableAfterTheDocumentIsDisposed() {
        byte[] source = CreatePackage(BodyXml(
            "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>"));
        List<WordParagraph> paragraphs;
        WordParagraph added, sameRun;
        using (WordDocument document = WordDocument.Load(new MemoryStream(source))) {
            paragraphs = document.Paragraphs;
            sameRun = document.Paragraphs[1];
            paragraphs[1].Text = "Second, edited";
            added = document.AddParagraph("Added");
            Assert.True(document.IsSdkDeferred);
        }

        // PowerShell formats cmdlet output after the cmdlet disposed its document, and using blocks hand paragraphs out.
        // Formatting read first finds the copy the same way text does.
        Assert.True(paragraphs[0].Bold);
        Assert.Equal("First", paragraphs[0].Text);
        Assert.Equal("Second, edited", paragraphs[1].Text);
        Assert.Equal("Added", added.Text);
        Assert.Equal(WordParagraphAlignment.Center, paragraphs[0].ParagraphAlignment);
        Assert.False(paragraphs[0].KeepWithNext);
        Assert.True(paragraphs[0].IsLastRun);
        Assert.Equal("Second, edited", paragraphs[1].Text);

        // IsLastRun opened the SDK over the copy; edits through another object for the same run land there too.
        sameRun.Bold = true;
        _ = paragraphs[1].IsLastRun;
        Assert.True(paragraphs[1].Bold);
    }

    [Fact]
    public void OwnedSavePreservesCustomPropertiesWithTheSameOutputAsTheSdk() {
        const string custom = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" "
            + "xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"5\" name=\"Ratio\"><vt:r8>1.5</vt:r8></property></Properties>";
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:t>Text</w:t></w:r></w:p>"), extraPackageRelationship:
            "<Relationship Id=\"rCustom\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" Target=\"docProps/custom.xml\"/>",
            extraParts: new Dictionary<string, string> { ["docProps/custom.xml"] = custom },
            extraContentTypes: "<Override PartName=\"/docProps/custom.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.custom-properties+xml\"/>");
        void Edit(WordDocument document) => document.AddParagraph("Added");
        byte[] sdk = EditAndSave(source, false, Edit)!;
        byte[] owned = EditAndSave(source, true, Edit)!;
        AssertSamePackage(sdk, owned, "custom properties");

        using WordDocument loaded = WordDocument.Load(new MemoryStream(source));
        loaded.AddParagraph("Added");
        loaded.Save(new MemoryStream());
        Assert.True(loaded.IsSdkDeferred);
        Assert.Empty(loaded.OpenXmlSdkFallbacks);
    }

    [Fact]
    public void TextDirectionTokensMatchTheSdk() {
        foreach (WordTextDirection direction in Enum.GetValues(typeof(WordTextDirection))) {
            Assert.Equal(((IEnumValue)direction.ToOpenXml()).Value, WordTextDirectionTokens.ToToken(direction));
            Assert.True(WordTextDirectionTokens.TryParse(WordTextDirectionTokens.ToToken(direction), out WordTextDirection parsed));
            Assert.Equal(direction, parsed);
        }
    }

    [Fact]
    public void ThemeColorWritesTheThemeSelectionAndItsCurrentValue() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            Assert.True(document.IsSdkDeferred);
            WordParagraph plain = document.AddParagraph("Plain");
            plain.Color = OfficeColor.Parse("#FF0000");
            plain.ThemeColor = WordThemeColor.Accent1;
            document.AddParagraph("Link: ").AddHyperLink("site", new Uri("https://example.com"));
            document.Paragraphs.Single(paragraph => paragraph.IsHyperLink).ThemeColor = WordThemeColor.Accent2;
            WordParagraph cleared = document.AddParagraph("Cleared");
            cleared.ThemeColor = WordThemeColor.Dark1;
            cleared.ThemeColor = null;

            Assert.Equal(WordThemeColor.Accent1, plain.ThemeColor);
            Assert.True(document.IsSdkDeferred);
            Assert.Empty(document.OpenXmlSdkFallbacks);
            document.Save();
        }

        byte[] package = stream.ToArray();
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement scheme = ReadPart(package, "word/theme/theme1.xml").Root!.Element(a + "themeElements")!.Element(a + "clrScheme")!;
        string ThemeValue(string name) => (string)scheme.Element(a + name)!.Element(a + "srgbClr")!.Attribute("val")!;
        XElement body = ReadPart(package, "word/document.xml").Root!.Element(Wn + "body")!;
        XElement[] paragraphs = body.Elements(Wn + "p").ToArray();

        // The colour element is replaced, and its value caches the theme's colour ahead of the selection.
        XElement plainColor = Assert.Single(paragraphs[0].Descendants(Wn + "color"));
        Assert.Equal(new[] { Wn + "val", Wn + "themeColor" }, plainColor.Attributes().Select(attribute => attribute.Name));
        Assert.Equal(ThemeValue("accent1"), (string)plainColor.Attribute(Wn + "val")!);
        Assert.Equal("accent1", (string)plainColor.Attribute(Wn + "themeColor")!);
        XElement linkColor = Assert.Single(paragraphs[1].Element(Wn + "hyperlink")!.Descendants(Wn + "color"));
        Assert.Equal(ThemeValue("accent2"), (string)linkColor.Attribute(Wn + "val")!);
        Assert.Equal("accent2", (string)linkColor.Attribute(Wn + "themeColor")!);
        Assert.Empty(paragraphs[2].Descendants(Wn + "color"));
    }

    [Fact]
    public void ContentTheOwnedLayerDoesNotModelIsWrittenBackUntouched() {
        const string kept = "<w:customXml w:element=\"kept\"><w:r><w:t>inside</w:t></w:r></w:customXml>";
        byte[] source = CreatePackage(BodyXml("<w:p>" + kept + "<w:r><w:t>after</w:t></w:r></w:p>"));
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        Assert.Equal(new[] { "inside", "after" }, document.Paragraphs.Select(paragraph => paragraph.Text));
        document.Paragraphs[1].Bold = true;
        using var saved = new MemoryStream();
        document.Save(saved);

        Assert.True(document.IsSdkDeferred);
        XElement paragraphElement = ReadPart(saved.ToArray(), "word/document.xml").Descendants(Wn + "p").Single();
        XElement customXml = paragraphElement.Element(Wn + "customXml")!;
        Assert.Equal("kept", (string?)customXml.Attribute(Wn + "element"));
        Assert.Equal("inside", customXml.Value);
    }

    [Fact]
    public void SignatureChainsNamingMissingPartsKeepLoadingThroughTheSdk() {
        byte[] signed = CreatePackage(BodyXml("<w:p/>"), extraPackageRelationship:
            "<Relationship Id=\"rSig\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin\" Target=\"_xmlsignatures/origin.sigs\"/>");
        Assert.Null(TryOpenOwned(signed));
    }

    [Fact]
    public void ValueTokensMatchTheSdk() {
        foreach (WordUnderlineStyle style in Enum.GetValues(typeof(WordUnderlineStyle))) {
            Assert.Equal(((IEnumValue)style.ToOpenXml()).Value, WordUnderlineStyleTokens.ToToken(style));
            Assert.True(WordUnderlineStyleTokens.TryParse(WordUnderlineStyleTokens.ToToken(style), out WordUnderlineStyle parsed));
            Assert.Equal(style, parsed);
        }
        foreach (WordHighlightColor color in Enum.GetValues(typeof(WordHighlightColor))) {
            Assert.Equal(((IEnumValue)color.ToOpenXml()).Value, color.ToOpenXmlToken());
        }
    }

    private static OfficeIMO.Word.OpenXml.WordPackageModel? TryOpenOwned(byte[] bytes) {
        OfficeIMO.Word.OpenXml.WordPackageModel? model = OfficeIMO.Word.OpenXml.WordPackageModel.TryOpen(bytes, 0);
        model?.Dispose();
        return model;
    }

    private static WordDocument Open(byte[] bytes, bool withoutSdk) {
        bool previous = WordDocument.DisableOwnedOpenXmlForTesting.Value;
        WordDocument.DisableOwnedOpenXmlForTesting.Value = !withoutSdk;
        try {
            return WordDocument.Load(new MemoryStream(bytes));
        } finally {
            WordDocument.DisableOwnedOpenXmlForTesting.Value = previous;
        }
    }

    private static List<string>? ReadParagraphs(byte[] bytes, bool withoutSdk) {
        WordDocument document;
        try {
            document = Open(bytes, withoutSdk);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            return null;
        }
        using (document) {
            List<string> paragraphs = document.Paragraphs.Select(paragraph =>
                $"{paragraph.Text}|{paragraph.Bold}|{paragraph.Italic}|{paragraph.Underline}|{paragraph.Strikethrough}|{paragraph.FontSize}"
                + $"|{paragraph.Color}|{paragraph.FontFamily}|{paragraph.Highlight}|{paragraph.CapsStyle}"
                + $"|{paragraph.StyleId}|{paragraph.Style}|{paragraph.ParagraphAlignment}"
                + $"|{paragraph.IndentationBefore}|{paragraph.IndentationAfter}|{paragraph.IndentationFirstLine}|{paragraph.IndentationHanging}"
                + $"|{paragraph.LineSpacingBefore}|{paragraph.LineSpacingAfter}|{paragraph.LineSpacing?.Rule} {paragraph.LineSpacing?.MultipleValue} {paragraph.LineSpacing?.Height}|{paragraph.VerticalCharacterAlignmentOnLine}"
                + $"|{paragraph.KeepWithNext}|{paragraph.KeepLinesTogether}|{paragraph.PageBreakBefore}|{paragraph.AvoidWidowAndOrphan}"
                + $"|{paragraph.BiDi}|{paragraph.TextDirection}|{paragraph.VerticalTextAlignment}"
                + $"|{paragraph.DoNotCheckSpellingOrGrammar}|{paragraph.Spacing}|{paragraph.Outline}|{paragraph.Shadow}|{paragraph.Emboss}"
                + $"|{paragraph.FontFamilyHighAnsi}|{paragraph.FontFamilyEastAsia}|{paragraph.FontFamilyComplexScript}|{paragraph.Language}"
                + $"|{paragraph.CharacterStyleId}|{paragraph.ThemeColor}").ToList();
            _lastRunStayedOwned = document.IsSdkDeferred;
            return paragraphs;
        }
    }

    private static void StandardEdit(WordDocument document) {
        WordParagraph added = document.AddParagraph("Hello world");
        added.Bold = true;
        added.Underline = WordUnderlineStyle.Double;
        added.FontFamily = "Arial";
        WordParagraph second = added.AddText(" second");
        second.Strikethrough = true;
        second.Outline = true;
        second.Shadow = true;
        second.Emboss = true;
        second.Spacing = OfficeLength.Points(1.5);
        second.Language = " pl-PL ";
        second.DoNotCheckSpellingOrGrammar = true;
        second.FontFamilyEastAsia = "MS Mincho";
        second.FontFamilyComplexScript = "Arial";
        second.FontFamilyHighAnsi = null;
        second.Hidden = false;
        second.KerningMinimumFontSize = OfficeLength.Points(12);
        second.CharacterScale = 150;
        second.BackgroundColor = OfficeColor.FromRgb(0x11, 0x22, 0x33);
        second.Highlight = WordHighlightColor.Yellow;
        second.CapsStyle = WordCapsStyle.SmallCaps;
        document.AddParagraph("tab\there\nnext line");
        WordParagraph centered = document.AddParagraph("Centered");
        centered.ParagraphAlignment = WordParagraphAlignment.Center;
        centered.IndentationBefore = OfficeLength.Points(36);
        centered.IndentationFirstLine = OfficeLength.Points(12);
        centered.LineSpacingBefore = OfficeLength.Points(6);
        centered.LineSpacingAfter = OfficeLength.Points(10);
        centered.IndentationAfter = null;
        centered.KeepWithNext = true;
        centered.KeepLinesTogether = true;
        centered.AvoidWidowAndOrphan = false;
        centered.LineSpacing = WordLineSpacing.Multiple(1.5);
        centered.VerticalCharacterAlignmentOnLine = WordVerticalCharacterAlignment.Center;
        centered.VerticalTextAlignment = WordVerticalTextPosition.Superscript;
        WordParagraph rightToLeft = document.AddParagraph("Right to left");
        rightToLeft.BiDi = true;
        rightToLeft.TextDirection = WordTextDirection.TopToBottomRightToLeft;
        rightToLeft.PageBreakBefore = true;
        rightToLeft.LineSpacing = WordLineSpacing.Exact(OfficeLength.Points(14));
        rightToLeft.ShadingFillColor = OfficeColor.FromRgb(0xAA, 0xBB, 0xCC);
        rightToLeft.ShadingPattern = WordShadingPattern.Percent10;
        List<WordParagraph> paragraphs = document.Paragraphs;
        if (paragraphs.Count > 0) {
            paragraphs[0].Italic = true;
            paragraphs[0].Text = paragraphs[0].Text + " edited";
            paragraphs[0].ParagraphAlignment = WordParagraphAlignment.Right;
            paragraphs[0].Style = WordParagraphStyles.Normal;
        }
        if (paragraphs.Count > 1) {
            paragraphs[1].ParagraphAlignment = null;
            paragraphs[1].IndentationHanging = OfficeLength.Points(18);
            paragraphs[1].LineSpacingAfter = null;
            paragraphs[1].LineSpacing = null;
            paragraphs[1].KeepWithNext = false;
            paragraphs[1].BiDi = false;
            paragraphs[1].PageBreakBefore = false;
            paragraphs[1].VerticalTextAlignment = null;
            paragraphs[1].VerticalCharacterAlignmentOnLine = null;
            paragraphs[1].Emboss = false;
            paragraphs[1].Spacing = null;
            paragraphs[1].Language = "";
            paragraphs[1].CharacterStyleId = null;
            paragraphs[1].DoNotCheckSpellingOrGrammar = false;
            paragraphs[1].Hidden = null;
            paragraphs[1].KerningMinimumFontSize = null;
            paragraphs[1].CharacterScale = null;
            paragraphs[1].BackgroundColor = null;
            paragraphs[1].ShadingFillColor = null;
            paragraphs[1].ClearTabStops();
        }
    }

    private static byte[]? EditAndSave(byte[] bytes, bool withoutSdk, Action<WordDocument>? edit = null) {
        WordDocument document;
        try {
            document = Open(bytes, withoutSdk);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            return null;
        }
        using (document) {
            (edit ?? StandardEdit)(document);
            using var output = new MemoryStream();
            document.Save(output);
            _lastRunStayedOwned = document.IsSdkDeferred;
            return output.ToArray();
        }
    }

    private static void AssertSamePackage(byte[] expected, byte[] actual, string name) {
        Dictionary<string, byte[]> expectedParts = ReadParts(expected);
        Dictionary<string, byte[]> actualParts = ReadParts(actual);
        Assert.Equal(expectedParts.Keys.OrderBy(key => key, StringComparer.Ordinal), actualParts.Keys.OrderBy(key => key, StringComparer.Ordinal));
        foreach (KeyValuePair<string, byte[]> part in expectedParts) {
            byte[] other = actualParts[part.Key];
            bool xml = part.Key.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || part.Key.EndsWith(".rels", StringComparison.OrdinalIgnoreCase);
            Dictionary<string, string> expectedIds = GeneratedRelationshipIds(expectedParts, part.Key);
            Dictionary<string, string> actualIds = GeneratedRelationshipIds(actualParts, part.Key);
            // Identical bytes still differ when the same generated identifiers point elsewhere.
            bool sameIds = expectedIds.Count == actualIds.Count && expectedIds.All(id => actualIds.TryGetValue(id.Key, out string? target) && target == id.Value);
            if (part.Value.AsSpan().SequenceEqual(other) && (sameIds || !xml)) continue;
            if (!xml) Assert.Fail($"{name}: binary part {part.Key} differs.");
            string expectedXml = Canonical(part.Value, expectedIds);
            string actualXml = Canonical(other, actualIds);
            if (expectedXml == actualXml) continue;
            int at = 0;
            while (at < expectedXml.Length && at < actualXml.Length && expectedXml[at] == actualXml[at]) at++;
            int from = Math.Max(0, at - 200);
            Assert.Fail($"{name}: {part.Key} differs at {at}.\nSDK:   {Excerpt(expectedXml)}\nOwned: {Excerpt(actualXml)}");
            string Excerpt(string xml) => xml.Substring(Math.Min(from, xml.Length), Math.Min(500, xml.Length - Math.Min(from, xml.Length)));
        }
    }

    // Element and attribute names with their namespaces, values, and text, in document order; attribute order, prefixes,
    // namespace declarations and whitespace-only text between child elements don't count. Revision identifiers are random
    // on both paths, and so are the relationship identifiers the SDK generates for parts it adds: each of those stands for
    // its relationship's type and target, in the relationships part and in every reference from its source part, so a
    // consistent renaming matches and two identifiers that swap targets don't.
    private static readonly System.Text.RegularExpressions.Regex GeneratedRelationshipId = new("^R[0-9a-f]{16}$");
    private static readonly XNamespace PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    private static Dictionary<string, string> GeneratedRelationshipIds(Dictionary<string, byte[]> parts, string partName) {
        var ids = new Dictionary<string, string>(StringComparer.Ordinal);
        string relationshipsPart = partName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) ? partName
            : partName.Substring(0, partName.LastIndexOf('/') + 1) + "_rels/" + partName.Substring(partName.LastIndexOf('/') + 1) + ".rels";
        if (!parts.TryGetValue(relationshipsPart, out byte[]? bytes)) return ids;
        using var stream = new MemoryStream(bytes);
        foreach (XElement relationship in XDocument.Load(stream).Root!.Elements(PackageRelationships + "Relationship")) {
            string id = (string?)relationship.Attribute("Id") ?? string.Empty;
            if (GeneratedRelationshipId.IsMatch(id)) {
                ids[id] = "rel(" + (string?)relationship.Attribute("Type") + " " + (string?)relationship.Attribute("Target") + ")";
            }
        }
        return ids;
    }

    private static readonly XNamespace OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    // A relationship's own identifier, or an attribute in the relationships namespace that refers to one.
    private static bool IsRelationshipReference(XElement element, XAttribute attribute) =>
        attribute.Name.Namespace == OfficeRelationships
        || element.Name == PackageRelationships + "Relationship" && attribute.Name == "Id";

    private static string Canonical(byte[] xml, IReadOnlyDictionary<string, string> generatedIds) {
        XDocument document;
        using (var stream = new MemoryStream(xml)) document = XDocument.Load(stream);
        var builder = new System.Text.StringBuilder();
        void Write(XElement element) {
            builder.Append('<').Append(element.Name.ToString());
            foreach (XAttribute attribute in element.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration)
                         .OrderBy(attribute => attribute.Name.ToString(), StringComparer.Ordinal)) {
                bool revision = attribute.Name.Namespace == Wn && attribute.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal);
                string value = revision ? "*"
                    : IsRelationshipReference(element, attribute) && generatedIds.TryGetValue(attribute.Value, out string? relationship) ? relationship
                    : attribute.Name.Namespace == Mc ? PrefixesAsUris(element, attribute.Value) : attribute.Value;
                builder.Append(' ').Append(attribute.Name.ToString()).Append("=\"").Append(System.Security.SecurityElement.Escape(value)).Append('"');
            }
            builder.Append('>');
            bool layout = element.HasElements;
            foreach (XNode node in element.Nodes()) {
                if (node is XElement child) Write(child);
                else if (node is XText text && (!layout || !string.IsNullOrWhiteSpace(text.Value))) builder.Append(System.Security.SecurityElement.Escape(text.Value));
            }
            builder.Append("</>");
        }
        Write(document.Root!);
        return builder.ToString();
    }

    // Markup compatibility attributes list prefixes; what counts is the namespaces they name.
    private static string PrefixesAsUris(XElement element, string value) => string.Join(" ", value
        .Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
        .Select(token => {
            int colon = token.IndexOf(':');
            string prefix = colon < 0 ? token : token.Substring(0, colon);
            string uri = element.GetNamespaceOfPrefix(prefix)?.NamespaceName ?? prefix;
            return colon < 0 ? uri : uri + token.Substring(colon);
        }));

    private static Dictionary<string, byte[]> ReadParts(byte[] package) {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        return archive.Entries.ToDictionary(entry => entry.FullName, entry => {
            using Stream stream = entry.Open();
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            return buffer.ToArray();
        }, StringComparer.Ordinal);
    }

    private static XDocument ReadPart(byte[] package, string name) {
        using var stream = new MemoryStream(ReadParts(package)[name]);
        return XDocument.Load(stream);
    }

    private static string BodyXml(string body) =>
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        + "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>" + body
        + "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:body></w:document>";

    private static byte[] CreatePackage(string documentXml, string extraPackageRelationship = "",
        Dictionary<string, string>? extraParts = null, string extraContentTypes = "", string documentRelationships = "") {
        using var output = new MemoryStream();
        using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            void Add(string name, string content) {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open());
                writer.Write(content);
            }
            Add("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
                + extraContentTypes + "</Types>");
            Add("_rels/.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>"
                + extraPackageRelationship + "</Relationships>");
            Add("word/document.xml", documentXml);
            if (documentRelationships.Length > 0) {
                Add("word/_rels/document.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + documentRelationships + "</Relationships>");
            }
            foreach (KeyValuePair<string, string> part in extraParts ?? new Dictionary<string, string>()) Add(part.Key, part.Value);
        }
        return output.ToArray();
    }
}
#endif
