using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Syntax;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfEditingWorkflowTests {
    [Fact]
    public void Semantic_Block_Editing_Synchronizes_Document_And_Section_Order() {
        RtfDocument document = RtfDocument.Create();
        RtfSection section = document.AddSection();
        RtfParagraph first = section.AddParagraph("First");
        RtfParagraph last = section.AddParagraph("Last");

        RtfParagraph middle = document.AddParagraph("Middle", index: 1);
        document.MoveBlock(0, 2);
        IRtfBlock removed = document.RemoveBlockAt(1);

        Assert.Same(last, removed);
        Assert.Equal(new[] { middle, first }, document.Blocks.Cast<RtfParagraph>());
        Assert.Equal(new[] { middle, first }, section.Blocks.Cast<RtfParagraph>());
        Assert.Equal(new[] { "Middle", "First" }, document.Paragraphs.Select(paragraph => paragraph.ToPlainText()));
        Assert.Equal(new[] { "Middle", "First" }, RtfDocument.Parse(document.ToRtf()).Paragraphs.Select(paragraph => paragraph.ToPlainText()));
    }

    [Fact]
    public void Semantic_Clone_Is_Independent() {
        RtfDocument source = RtfDocument.Create();
        source.AddParagraph("Original").AddText(" styled").Bold();
        source.AddTable(1, 1).Rows[0].Cells[0].AddParagraph("Cell");

        RtfDocument clone = source.Clone();
        clone.ReplaceAll("Original", "Clone");
        clone.AddParagraph("Inserted", index: 1);

        Assert.Equal("Original styled", source.Paragraphs[0].ToPlainText());
        Assert.Equal("Clone styled", clone.Paragraphs[0].ToPlainText());
        Assert.Equal(2, source.Blocks.Count);
        Assert.Equal(3, clone.Blocks.Count);
    }

    [Fact]
    public void Semantic_Clone_Preserves_Detached_Notes_Without_Injecting_A_Body_Reference() {
        RtfDocument source = RtfDocument.Create();
        RtfNote note = source.AddNote(RtfNoteKind.Footnote);
        note.AddParagraph("Detached note");
        source.AddParagraph("Body");

        RtfDocument clone = source.Clone();

        Assert.Equal("Body", Assert.Single(clone.Paragraphs).ToPlainText());
        RtfNote clonedNote = Assert.Single(clone.Notes);
        Assert.NotSame(note, clonedNote);
        Assert.Equal("Detached note", clonedNote.ToPlainText());
        Assert.DoesNotContain(clone.Paragraphs.SelectMany(paragraph => paragraph.Inlines), inline =>
            inline is RtfGeneratedText generatedText && generatedText.Note == clonedNote);
    }

    [Fact]
    public void Semantic_Clone_Preserves_Mixed_Referenced_And_Detached_Note_Placement() {
        RtfDocument source = RtfDocument.Create();
        RtfNote referenced = source.AddNote(RtfNoteKind.Footnote);
        referenced.AddParagraph("Referenced note");
        source.AddParagraph("Body").AddNoteReference(referenced, "1");
        RtfNote detached = source.AddNote(RtfNoteKind.Endnote);
        detached.AddParagraph("Detached note");

        RtfDocument clone = source.Clone();

        Assert.Equal(2, clone.Notes.Count);
        RtfGeneratedText reference = Assert.Single(clone.Paragraphs.SelectMany(paragraph => paragraph.Inlines).OfType<RtfGeneratedText>());
        Assert.Equal("Referenced note", reference.Note?.ToPlainText());
        RtfNote detachedClone = Assert.Single(clone.Notes, note => note.ToPlainText() == "Detached note");
        Assert.DoesNotContain(clone.Paragraphs.SelectMany(paragraph => paragraph.Inlines), inline =>
            inline is RtfGeneratedText generated && generated.Note == detachedClone);
    }

    [Fact]
    public void Semantic_Clone_Separates_Header_References_From_Detached_Notes() {
        RtfDocument source = RtfDocument.Create();
        RtfNote headerNote = source.AddNote(RtfNoteKind.Footnote);
        headerNote.AddParagraph("Header note");
        source.AddHeader().AddParagraph("Header").AddNoteReference(headerNote, "H");
        RtfNote detached = source.AddNote(RtfNoteKind.Endnote);
        detached.AddParagraph("Detached note");
        RtfNote bodyNote = source.AddNote(RtfNoteKind.Footnote);
        bodyNote.AddParagraph("Body note");
        source.AddParagraph("Body").AddNoteReference(bodyNote, "B");

        RtfDocument clone = source.Clone();

        RtfGeneratedText headerReference = Assert.Single(clone.HeaderFooters[0].Paragraphs[0].Inlines.OfType<RtfGeneratedText>());
        Assert.Equal(headerNote.ToPlainText(), headerReference.Note?.ToPlainText());
        RtfGeneratedText bodyReference = Assert.Single(clone.Paragraphs[0].Inlines.OfType<RtfGeneratedText>());
        Assert.Equal("Body note", bodyReference.Note?.ToPlainText());
        RtfNote detachedClone = Assert.Single(clone.Notes, note => note.ToPlainText() == "Detached note");
        Assert.DoesNotContain(clone.Paragraphs.SelectMany(paragraph => paragraph.Inlines), inline =>
            inline is RtfGeneratedText generated && generated.Note == detachedClone);
    }

    [Fact]
    public void Semantic_Clone_Separates_Nested_Header_Notes_From_Detached_Notes() {
        RtfDocument source = RtfDocument.Create();
        RtfNote nestedHeaderNote = source.AddNote(RtfNoteKind.Footnote);
        nestedHeaderNote.AddParagraph("Nested header note");
        RtfNote headerNote = source.AddNote(RtfNoteKind.Footnote);
        headerNote.AddParagraph("Header note").AddNoteReference(nestedHeaderNote, "N");
        source.AddHeader().AddParagraph("Header").AddNoteReference(headerNote, "H");
        RtfNote detached = source.AddNote(RtfNoteKind.Endnote);
        detached.AddParagraph("Detached note");
        source.AddParagraph("Body");

        RtfDocument clone = source.Clone();

        RtfNote detachedClone = Assert.Single(clone.Notes, note => note.ToPlainText() == "Detached note");
        Assert.DoesNotContain(clone.Paragraphs.SelectMany(paragraph => paragraph.Inlines), inline =>
            inline is RtfGeneratedText generated && generated.Note == detachedClone);
        RtfGeneratedText headerReference = Assert.Single(
            clone.HeaderFooters[0].Paragraphs[0].Inlines.OfType<RtfGeneratedText>());
        Assert.Equal(headerNote.ToPlainText(), headerReference.Note?.ToPlainText());
        RtfGeneratedText nestedReference = Assert.Single(
            headerReference.Note!.Paragraphs.SelectMany(paragraph => paragraph.Inlines).OfType<RtfGeneratedText>());
        Assert.Equal("Nested header note", nestedReference.Note?.ToPlainText());
    }

    [Fact]
    public void Semantic_ReplaceText_Replaces_Visible_Text_In_Inline_Results_And_Shapes() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph("Body ");
        paragraph.AddField("PAGE").AddText("Target");
        paragraph.AddObject(RtfObjectKind.Embedded).Result.AddText("Target");
        paragraph.AddShape().AddTextBoxParagraph("Target");

        int replacements = document.ReplaceAll("Target", "Updated");

        Assert.Equal(3, replacements);
        Assert.DoesNotContain("Target", paragraph.ToPlainText(), StringComparison.Ordinal);
        Assert.Equal(3, paragraph.ToPlainText().Split(new[] { "Updated" }, StringSplitOptions.None).Length - 1);
    }

    [Fact]
    public void Semantic_ReplaceText_Matches_A_Regular_Expression_Across_Runs() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph("Order 2026-");
        paragraph.AddText("0042").Bold = true;
        paragraph.AddText(" shipped");

        int replacements = document.ReplaceAll(@"(\d{4})-(\d+)", "$2/$1", new OfficeIMO.OfficeTextSearchOptions {
            MatchMode = OfficeIMO.OfficeTextMatchMode.RegularExpression
        });

        Assert.Equal(1, replacements);
        Assert.Equal("Order 0042/2026 shipped", paragraph.ToPlainText());
        Assert.False(paragraph.Runs[0].Bold);
    }

    [Fact]
    public void Semantic_Document_Append_Remaps_Resources_And_Preserves_Style_And_List_Bindings() {
        RtfDocument destination = RtfDocument.Create();
        destination.AddColor(255, 0, 0);
        destination.AddParagraph("Destination");
        RtfDocument source = RtfDocument.Create();
        int blue = source.AddColor(0, 0, 255);
        int consolas = source.AddFont("Consolas");
        source.AddStyle(5, "Imported style");
        RtfParagraph sourceParagraph = source.AddParagraph();
        sourceParagraph.StyleId = 5;
        sourceParagraph.List(7, 0, RtfListKind.Decimal);
        RtfRun sourceRun = sourceParagraph.AddText("Imported");
        sourceRun.FontId = consolas;
        sourceRun.ForegroundColorIndex = blue;
        sourceRun.StyleId = 5;
        source.AddHeader().AddParagraph("Source header");

        RtfDocumentMergeResult result = destination.AppendDocument(source);
        RtfParagraph imported = Assert.IsType<RtfParagraph>(destination.Blocks[1]);
        RtfRun importedRun = Assert.Single(imported.Runs);

        Assert.Same(destination, result.Value);
        Assert.Equal(1, result.AppendedBlockCount);
        Assert.Equal("Imported", imported.ToPlainText());
        Assert.NotNull(imported.StyleId);
        Assert.NotNull(imported.ListId);
        Assert.Null(imported.ListDefinitionId);
        Assert.Equal(2, importedRun.ForegroundColorIndex);
        Assert.Equal("Consolas", destination.Fonts.Single(font => font.Id == importedRun.FontId).Name);
        Assert.Null(importedRun.StyleId);
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.Code == "RtfMergeStylesFlattened" || diagnostic.Code == "RtfMergeListsFlattened");
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "RtfMergeHeaderFootersOmitted");
        Assert.Throws<RtfConversionLossException>(() => result.Report.ThrowIfLoss());
        Assert.Equal(1, sourceRun.ForegroundColorIndex);
        Assert.Equal(5, sourceRun.StyleId);
    }

    [Fact]
    public void Semantic_Document_Append_Of_Plain_Content_Is_NoLoss() {
        RtfDocument destination = RtfDocument.Create();
        destination.AddParagraph("A");
        RtfDocument source = RtfDocument.Create();
        source.AddParagraph("B");

        RtfDocumentMergeResult result = destination.AppendDocument(source);

        Assert.Equal(new[] { "A", "B" }, destination.Paragraphs.Select(paragraph => paragraph.ToPlainText()));
        Assert.False(result.Report.HasLoss);
        result.Report.ThrowIfLoss();
    }

    [Fact]
    public void Semantic_Document_Append_Reports_Omitted_Section_Layout() {
        RtfDocument destination = RtfDocument.Create();
        destination.AddParagraph("Destination");
        RtfDocument source = RtfDocument.Create();
        RtfSection section = source.AddSection();
        section.ColumnCount = 2;
        section.PageSetup.Landscape = true;
        section.AddParagraph("Source");

        RtfDocumentMergeResult result = destination.AppendDocument(source);

        Assert.Contains(result.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == "RtfMergeSectionLayoutOmitted" &&
            diagnostic.Action == RtfConversionAction.Omitted &&
            diagnostic.Count == 1);
        Assert.Throws<RtfConversionLossException>(() => result.Report.ThrowIfLoss());
    }

    [Fact]
    public void Semantic_Document_Append_Remaps_Attached_Notes_Exactly_Once() {
        RtfDocument destination = RtfDocument.Create();
        destination.AddColor(255, 0, 0);
        RtfDocument source = RtfDocument.Create();
        int blue = source.AddColor(0, 0, 255);
        source.AddColor(0, 255, 0);
        RtfNote note = source.AddNote(RtfNoteKind.Footnote);
        RtfRun noteRun = note.AddParagraph().AddText("Blue note");
        noteRun.ForegroundColorIndex = blue;
        source.AddParagraph("Reference").AddNoteReference(note, "1");

        destination.AppendDocument(source);

        RtfNote imported = Assert.Single(destination.Notes);
        Assert.Equal(2, Assert.Single(Assert.Single(imported.Paragraphs).Runs).ForegroundColorIndex);
        RtfGeneratedText reference = Assert.IsType<RtfGeneratedText>(Assert.Single(destination.Paragraphs[0].Inlines.Skip(1)));
        Assert.Same(imported, reference.Note);
    }

    [Fact]
    public void Rich_Replacement_Crosses_Run_Boundaries_And_Preserves_Unchanged_Suffix_Formatting() {
        RtfParagraph paragraph = new RtfParagraph();
        RtfRun first = paragraph.AddText("Hel").Bold();
        RtfRun second = paragraph.AddText("lo ").Italic();
        RtfRun third = paragraph.AddText("World").Underline();

        int replacements = paragraph.ReplaceAll("Hello", "Hi");

        Assert.Equal(1, replacements);
        Assert.Equal("Hi World", paragraph.ToPlainText());
        Assert.Equal("Hi", first.Text);
        Assert.Equal(" ", second.Text);
        Assert.True(second.Italic);
        Assert.Equal("World", third.Text);
        Assert.True(third.Underline);
    }

    [Fact]
    public void Bookmark_Replacement_Works_Across_Paragraphs() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph first = document.AddParagraph("Before ");
        first.AddBookmarkStart("Patient");
        first.AddText("Old first").Bold();
        RtfParagraph second = document.AddParagraph("Old second");
        second.AddBookmarkEnd("Patient");
        second.AddText(" after");

        bool replaced = document.ReplaceBookmarkText("Patient", "New value");

        Assert.True(replaced);
        Assert.Equal("Before New value", first.ToPlainText());
        Assert.Equal(" after", second.ToPlainText());
        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        Assert.Contains(@"{\*\bkmkstart Patient}New value\par", rtf, StringComparison.Ordinal);
        Assert.Contains(@"{\*\bkmkend Patient} after", rtf, StringComparison.Ordinal);
    }

    [Fact]
    public void Lossless_Root_Structure_Editing_Preserves_Trailing_Bytes() {
        const string source = "{\\rtf1\\ansi\\pard A\\par\\pard B\\par}\r\n";
        RtfLosslessEditor editor = RtfDocument.Parse(source).EditLossless();
        int firstParagraphNode = editor.SyntaxTree.Root.Children
            .Select((node, index) => new { node, index })
            .First(item => item.node is RtfControlWord control && control.Name == "pard").index;
        int originalNodeCount = editor.RootNodeCount;

        editor.AddParagraph("C", index: originalNodeCount);
        editor.MoveRootNodes(originalNodeCount, 3, firstParagraphNode);
        editor.RemoveRootNodes(firstParagraphNode + 3, 3);

        Assert.EndsWith("}\r\n", editor.ToRtf(), StringComparison.Ordinal);
        Assert.Equal(new[] { "C", "B" }, editor.ToDocument().Paragraphs.Select(paragraph => paragraph.ToPlainText()));
    }

    [Fact]
    public void Lossless_Editor_Replaces_Image_And_Header_Content_Without_Touching_Unknown_Syntax() {
        const string source = "{\\rtf1\\ansi{\\header Old header}{\\pict\\pngblip 010203}{\\*\\unknown Keep}\\pard Body\\par}\r\n";
        RtfLosslessEditor editor = RtfDocument.Parse(source).EditLossless();
        var image = new RtfImage(OfficeImageFormat.Jpeg, new byte[] { 0xFF, 0xD8, 0xFF, 0xD9 }) {
            SourceWidth = 1,
            SourceHeight = 1
        };

        Assert.True(editor.ReplaceImage(0, image));
        Assert.Equal(1, editor.ReplaceDestinationContent("header", @"\pard New header\par"));

        string edited = editor.ToRtf();
        Assert.Contains(@"{\pict\jpegblip\picw1\pich1", edited, StringComparison.Ordinal);
        Assert.Contains(@"{\*\unknown Keep}", edited, StringComparison.Ordinal);
        Assert.EndsWith("}\r\n", edited, StringComparison.Ordinal);
        RtfDocument result = editor.ToDocument();
        Assert.Equal("New header", Assert.Single(result.HeaderFooters).ToPlainText());
        Assert.Equal(new byte[] { 0xFF, 0xD8, 0xFF, 0xD9 }, Assert.Single(result.Blocks.OfType<RtfImage>()).Data);
    }
}
