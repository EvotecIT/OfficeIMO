using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;
#if NET

/// <summary>
/// Documents read and edit paragraphs, runs, text and basic formatting on OfficeIMO's own Open XML layer, and save
/// what they don't model as it was.
/// </summary>
public sealed class WordWithoutSdkTests {
    private static readonly XNamespace Wn = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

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
        document.Paragraphs[0].AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(50), OfficeLength.Points(30), new WordShapeOptions { Vml = true });
        Assert.Equal(2, document.Shapes.Count);
        byte[] saved = document.ToBytes();

        XNamespace extension = "urn:officeimo:extension";
        XElement before = Assert.Single(PackageEntries.ReadXml(source, "word/document.xml").Descendants(Wn + "r"));
        XElement after = Assert.Single(PackageEntries.ReadXml(saved, "word/document.xml").Descendants(Wn + "r"));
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

        XNamespace extension = "urn:officeimo:extension";
        XElement original = Assert.Single(PackageEntries.ReadXml(source, "word/document.xml").Descendants(Wn + "p"));
        XElement edited = Assert.Single(PackageEntries.ReadXml(saved, "word/document.xml").Descendants(Wn + "p"));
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

        XNamespace extension = extensions;
        XElement[] original = PackageEntries.ReadXml(source, "word/document.xml").Descendants(Wn + "pPr").ToArray();
        XElement[] edited = PackageEntries.ReadXml(saved, "word/document.xml").Descendants(Wn + "pPr").ToArray();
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

        XNamespace extension = "urn:officeimo:extension";
        XElement original = PackageEntries.ReadXml(source, "word/document.xml").Descendants(Wn + "p").First();
        XElement edited = PackageEntries.ReadXml(saved, "word/document.xml").Descendants(Wn + "p").First();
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

        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));
        WordEquation equation = Assert.Single(reopened.Equations);
        Assert.Equal("x", equation.Text);
        Assert.Equal("x", equation.ToLatex());
        Assert.IsType<WordSection>(equation.Paragraph.Parent);
        Assert.Equal("Body", Assert.Single(reopened.Paragraphs[0].GetRuns()).Text);
        Assert.Equal("x", Assert.Single(reopened.Paragraphs, paragraph => paragraph.IsEquation).Text);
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

        byte[] saved = document.ToBytes();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));
        Assert.Equal("edited", Assert.Single(reopened.Equations).Text);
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
        WordComment comment = Assert.Single(document.Paragraphs).AddComment("A comment", "Test Author", "TA");
        WordComment reply = comment.AddReply("A reply", "Test Reviewer", "TR").MarkResolved();
        Assert.Equal(comment.ParaId, reply.ParentParaId);
        Assert.True(reply.IsResolved);
        Assert.Equal("A reply", Assert.Single(comment.Replies).Text);

        comment.DeleteThread();
        Assert.Empty(document.Comments);
        byte[] saved = document.ToBytes();

        XNamespace extension = "urn:officeimo:extension";
        XElement paragraph = PackageEntries.ReadXml(saved, "word/document.xml").Descendants(Wn + "p").First();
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

        IReadOnlyList<WordParagraph> paragraphs = document.Paragraphs;
        Assert.Equal(new[] { "Bold ", "plain", "  edges  ", "trimmed" }, paragraphs.Select(paragraph => paragraph.Text));
        Assert.Equal(new[] { true, false, false, false }, paragraphs.Select(paragraph => paragraph.Bold));

        WordParagraph added = document.AddParagraph("Added");
        added.Italic = true;
        added.FontSize = OfficeLength.Points(12);
        using var saved = new MemoryStream();
        document.Save(saved);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved.ToArray()));
        WordParagraph last = reopened.Paragraphs.Last();
        Assert.Equal("Added", last.Text);
        Assert.True(last.Italic);
        Assert.Equal(12D, last.FontSize?.ToPoints());
    }

    [Fact]
    public void StylesResolveToTheDocumentsOwnLocalizedDefinitions() {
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
        byte[] saved = EditAndSave(source, Edit);
        Assert.Equal(new[] { "berschrift1", "berschrift1", "Standard" },
            PackageEntries.ReadXml(saved, "word/document.xml").Descendants(Wn + "pStyle").Select(style => (string?)style.Attribute(Wn + "val")));
    }

    [Fact]
    public void CharacterStylesTheDocumentDefinesApplyAndMissingOnesComeFromTheLibrary() {
        const string styles = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
            + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
            + "<w:style w:type=\"character\" w:styleId=\"Heading1Char\"><w:name w:val=\"Heading 1 Char\"/></w:style>"
            + "</w:styles>";
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:rPr><w:rStyle w:val=\"Heading1Char\"/></w:rPr><w:t>Styled</w:t></w:r></w:p>"),
            extraParts: new Dictionary<string, string> { ["word/styles.xml"] = styles },
            extraContentTypes: "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>",
            documentRelationships: "<Relationship Id=\"rStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");

        byte[] saved = EditAndSave(source, document => {
            Assert.Equal(WordCharacterStyles.Heading1Char, document.Paragraphs[0].CharacterStyle);
            document.AddParagraph("More").CharacterStyleId = "Heading1Char";
            document.Paragraphs[0].CharacterStyle = null;
            document.AddParagraph("Heading").CharacterStyle = WordCharacterStyles.Heading2Char;
        });

        Assert.Equal(new[] { "Heading1Char", "Heading2Char" },
            PackageEntries.ReadXml(saved, "word/document.xml").Descendants(Wn + "rStyle").Select(style => (string?)style.Attribute(Wn + "val")));
        XElement[] defined = PackageEntries.ReadXml(saved, "word/styles.xml").Root!.Elements(Wn + "style").ToArray();
        XElement own = Assert.Single(defined, style => (string?)style.Attribute(Wn + "styleId") == "Heading1Char");
        Assert.Equal("Heading 1 Char", (string?)own.Element(Wn + "name")?.Attribute(Wn + "val"));
        Assert.Single(defined, style => (string?)style.Attribute(Wn + "styleId") == "Heading2Char");
    }

    [Fact]
    public void TextSetterKeepsPageBreaksAndWritesTabsAndLineBreaks() {
        byte[] source = CreatePackage(BodyXml(
            "<w:p><w:r><w:t>one</w:t><w:br w:type=\"page\"/><w:t>two</w:t><w:tab/><w:t>three</w:t></w:r></w:p>"));

        byte[] saved = EditAndSave(source, document => {
            WordParagraph paragraph = Assert.Single(document.Paragraphs);
            Assert.Equal("one\u2028two\tthree", paragraph.Text);
            paragraph.Text = "first\u2028second\tthird\nfourth";
            paragraph.AddText("a\nb");
        });

        XElement written = Assert.Single(PackageEntries.ReadXml(saved, "word/document.xml").Descendants(Wn + "p"));
        Assert.Equal(new[] { "t:first", "br:page", "t:second", "tab:", "t:third", "br:", "t:fourth", "t:a", "br:", "t:b" },
            written.Elements(Wn + "r").SelectMany(run => run.Elements().Where(child => child.Name != Wn + "rPr"))
                .Select(child => child.Name.LocalName + ":" + (child.Name == Wn + "br" ? (string?)child.Attribute(Wn + "type") : child.Name == Wn + "t" ? child.Value : "")));
    }

    [Fact]
    public void FormattingSetOnADocumentReadsBackThroughTheSdkTypes() {
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:t>Text</w:t></w:r></w:p>"));
        byte[] saved = EditAndSave(source, document => {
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
            paragraph.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(14));
        });

        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(saved), false);
        Paragraph sdkParagraph = package.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Single();
        RunProperties run = sdkParagraph.GetFirstChild<Run>()!.RunProperties!;
        Assert.True(run.Bold!.Val is null || run.Bold.Val.Value);
        Assert.True(run.Vanish!.Val is null || run.Vanish.Val.Value);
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
    public void EveryUnderlineHighlightAndTextDirectionValueSavesASchemaToken() {
        WordUnderlineStyle[] underlines = Enum.GetValues(typeof(WordUnderlineStyle)).Cast<WordUnderlineStyle>().ToArray();
        WordHighlightColor[] highlights = Enum.GetValues(typeof(WordHighlightColor)).Cast<WordHighlightColor>().ToArray();
        WordTextDirection[] directions = Enum.GetValues(typeof(WordTextDirection)).Cast<WordTextDirection>().ToArray();
        byte[] saved;
        using (WordDocument document = WordDocument.Create()) {
            foreach (WordUnderlineStyle underline in underlines) document.AddParagraph("u").UnderlineToken = underline;
            foreach (WordHighlightColor highlight in highlights) document.AddParagraph("h").Highlight = highlight;
            foreach (WordTextDirection direction in directions) document.AddParagraph("d").TextDirection = direction;
            saved = document.ToBytes();
        }

        using (WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(saved), false)) {
            Body body = package.MainDocumentPart!.Document!.Body!;
            Assert.All(body.Descendants<Underline>(), underline => Assert.True(underline.Val!.HasValue, underline.OuterXml));
            Assert.All(body.Descendants<Highlight>(), highlight => Assert.True(highlight.Val!.HasValue, highlight.OuterXml));
            Assert.All(body.Descendants<TextDirection>(), direction => Assert.True(direction.Val!.HasValue, direction.OuterXml));
        }
        using WordDocument reopened = WordDocument.Load(new MemoryStream(saved));
        IReadOnlyList<WordParagraph> paragraphs = reopened.Paragraphs;
        Assert.Equal(underlines, paragraphs.Where(paragraph => paragraph.Text == "u").Select(paragraph => paragraph.UnderlineToken!.Value));
        Assert.Equal(highlights, paragraphs.Where(paragraph => paragraph.Text == "h").Select(paragraph => paragraph.Highlight!.Value));
        Assert.Equal(directions, paragraphs.Where(paragraph => paragraph.Text == "d").Select(paragraph => paragraph.TextDirection!.Value));
    }

    [Fact]
    public void ParagraphsHandedOutFollowTheirElementsThroughLaterEdits() {
        byte[] source = CreatePackage(BodyXml(
            "<w:p><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p><w:p><w:r><w:t>C</w:t></w:r></w:p>"));
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        IReadOnlyList<WordParagraph> paragraphs = document.Paragraphs;

        // Editing one paragraph keeps the other handles on their own elements.
        paragraphs[0].Remove();
        Assert.Equal("B", paragraphs[1].Text);
        paragraphs[1].Remove();
        paragraphs[2].Bold = true;

        WordParagraph remaining = Assert.Single(document.Paragraphs);
        Assert.Equal("C", remaining.Text);
        Assert.True(remaining.Bold);

        // A paragraph inserted in front doesn't take the place of one handed out before.
        document.Paragraphs[0].AddParagraphBeforeSelf().Text = "Inserted";
        paragraphs[2].Text = "C, edited";
        Assert.Equal(new[] { "Inserted", "C, edited" }, document.Paragraphs.Select(paragraph => paragraph.Text));
    }

    [Fact]
    public void BookmarkParagraphsKeepTheirBookmarkWhenTheyGetARun() {
        byte[] source = CreatePackage(BodyXml(
            "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"Mark\"/><w:r><w:t>Text</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>"));
        using WordDocument document = WordDocument.Load(new MemoryStream(source));
        WordParagraph bookmark = document.Paragraphs.Single(paragraph => paragraph.IsBookmark);
        bookmark.Bold = true;
        Assert.True(bookmark.IsBookmark);
        Assert.Equal("Mark", bookmark.Bookmark!.Name);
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
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XElement cell = Assert.Single(PackageEntries.ReadXml(saved, "word/footnotes.xml").Descendants(w + "tc"));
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
        byte[] saved = EditAndSave(source, document => document.AddParagraph("Added"));
        Assert.Equal(new[] { "abstractNum", "num", "numIdMacAtCleanup" },
            PackageEntries.ReadXml(saved, "word/numbering.xml").Root!.Elements().Select(element => element.Name.LocalName));
    }

    [Fact]
    public void SaveKeepsExternalRelationshipTargets() {
        const string external = "<Relationship Id=\"rLink\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"/word/guide.pdf\" TargetMode=\"External\"/>";
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:t>Text</w:t></w:r></w:p>"), documentRelationships: external);
        void Edit(WordDocument document) => document.AddParagraph("Added");
        XElement link = PackageEntries.ReadXml(EditAndSave(source, Edit), "word/_rels/document.xml.rels").Root!.Elements()
            .Single(relationship => (string?)relationship.Attribute("Id") == "rLink");
        Assert.Equal("/word/guide.pdf", (string?)link.Attribute("Target"));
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
        // A header over the limit rejects the document, as the body would.
        WordDocument Load(long limit) =>
            WordDocument.Load(new MemoryStream(source), new WordLoadOptions { PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = limit } });
        Assert.Equal("MaxCharactersInPart", Assert.Throws<OfficeLimitExceededException>(() => Load(2000)).LimitName);
        using WordDocument permitted = Load(8000);
    }

    [Fact]
    public void ParagraphsStayReadableAfterTheDocumentIsDisposed() {
        byte[] source = CreatePackage(BodyXml(
            "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>First</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>"));
        IReadOnlyList<WordParagraph> paragraphs;
        WordParagraph added, sameRun;
        using (WordDocument document = WordDocument.Load(new MemoryStream(source))) {
            paragraphs = document.Paragraphs;
            sameRun = document.Paragraphs[1];
            paragraphs[1].Text = "Second, edited";
            added = document.AddParagraph("Added");
        }

        // PowerShell formats cmdlet output after the cmdlet disposed its document, and using blocks hand paragraphs out.
        // Formatting read first finds the copy the same way text does.
        Assert.True(paragraphs[0].Bold);
        Assert.Equal("First", paragraphs[0].Text);
        Assert.Equal("Second, edited", paragraphs[1].Text);
        Assert.Equal("Added", added.Text);
        Assert.Equal(OfficeAlignment.Center, paragraphs[0].Alignment);
        Assert.False(paragraphs[0].KeepWithNext);
        Assert.True(paragraphs[0].IsLastRun);
        Assert.Equal("Second, edited", paragraphs[1].Text);

        // The copy is for reading: edits after the document is disposed are refused.
        Assert.Throws<ObjectDisposedException>(() => sameRun.Bold = true);
    }

    [Fact]
    public void SavePreservesCustomProperties() {
        const string custom = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" "
            + "xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"5\" name=\"Ratio\"><vt:r8>1.5</vt:r8></property></Properties>";
        byte[] source = CreatePackage(BodyXml("<w:p><w:r><w:t>Text</w:t></w:r></w:p>"), extraPackageRelationship:
            "<Relationship Id=\"rCustom\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" Target=\"docProps/custom.xml\"/>",
            extraParts: new Dictionary<string, string> { ["docProps/custom.xml"] = custom },
            extraContentTypes: "<Override PartName=\"/docProps/custom.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.custom-properties+xml\"/>");
        byte[] saved = EditAndSave(source, document => document.AddParagraph("Added"));
        XElement property = Assert.Single(PackageEntries.ReadXml(saved, "docProps/custom.xml").Root!.Elements());
        Assert.Equal("Ratio", (string?)property.Attribute("name"));
        Assert.Equal("1.5", property.Value);
    }

    [Fact]
    public void ThemeColorWritesTheThemeSelectionAndItsCurrentValue() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            WordParagraph plain = document.AddParagraph("Plain");
            plain.Color = OfficeColor.Parse("#FF0000");
            plain.ThemeColor = OfficeColorRole.Accent1;
            document.AddParagraph("Link: ").AddHyperlink("site", new Uri("https://example.com"));
            document.Paragraphs.Single(paragraph => paragraph.IsHyperlink).ThemeColor = OfficeColorRole.Accent2;
            WordParagraph cleared = document.AddParagraph("Cleared");
            cleared.ThemeColor = OfficeColorRole.Text;
            cleared.ThemeColor = null;

            Assert.Equal(OfficeColorRole.Accent1, plain.ThemeColor);
            document.Save();
        }

        byte[] package = stream.ToArray();
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement scheme = PackageEntries.ReadXml(package, "word/theme/theme1.xml").Root!.Element(a + "themeElements")!.Element(a + "clrScheme")!;
        string ThemeValue(string name) => (string)scheme.Element(a + name)!.Element(a + "srgbClr")!.Attribute("val")!;
        XElement body = PackageEntries.ReadXml(package, "word/document.xml").Root!.Element(Wn + "body")!;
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

        XElement paragraphElement = PackageEntries.ReadXml(saved.ToArray(), "word/document.xml").Descendants(Wn + "p").Single();
        XElement customXml = paragraphElement.Element(Wn + "customXml")!;
        Assert.Equal("kept", (string?)customXml.Attribute(Wn + "element"));
        Assert.Equal("inside", customXml.Value);
    }

    private static byte[] EditAndSave(byte[] bytes, Action<WordDocument> edit) {
        using WordDocument document = WordDocument.Load(new MemoryStream(bytes));
        edit(document);
        using var output = new MemoryStream();
        document.Save(output);
        return output.ToArray();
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
