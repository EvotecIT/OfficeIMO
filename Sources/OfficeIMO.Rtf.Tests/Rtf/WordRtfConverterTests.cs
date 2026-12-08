using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public partial class WordRtfConverterTests {
    [Fact]
    public void Word_To_Rtf_Uses_Core_Model_And_RoundTrips_Text_Formatting_And_Hyperlinks() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph();
        paragraph.AddText("Hello ");
        paragraph.AddText("RTF").Bold();
        paragraph.AddText(" at ");
        paragraph.AddHyperLink("OfficeIMO", new Uri("https://github.com/EvotecIT/OfficeIMO"), addStyle: true);

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        using WordDocument roundTrip = RtfDocument.Parse(rtf).Document.ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Equal("Hello RTF at OfficeIMO", rtfParagraph.ToPlainText());
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "RTF" && run.Bold);
        RtfField hyperlinkField = Assert.Single(rtfParagraph.Inlines.OfType<RtfField>());
        Assert.Equal("https://github.com/EvotecIT/OfficeIMO", hyperlinkField.Hyperlink?.ToString());
        Assert.Contains(hyperlinkField.Result.Runs, run => run.Text == "OfficeIMO");
        Assert.Contains(@"HYPERLINK ""https://github.com/EvotecIT/OfficeIMO""", rtf, StringComparison.Ordinal);
        Assert.Equal("Hello RTF at OfficeIMO", string.Concat(roundTrip.Paragraphs.Select(paragraphFromRtf => paragraphFromRtf.Text)));
        WordHyperLink roundTripLink = Assert.Single(roundTrip.HyperLinks);
        Assert.Equal("OfficeIMO", roundTripLink.Text);
        Assert.Equal("https://github.com/EvotecIT/OfficeIMO", roundTripLink.Uri?.ToString());
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Insert_And_Delete_Revisions() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("Before ");
        paragraph.AddInsertedText("Added", "Alice", new DateTime(2026, 1, 1));
        paragraph.AddDeletedText("Removed", "Bob", new DateTime(2026, 1, 2));

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        using WordDocument roundTrip = RtfDocument.Parse(rtf).Document.ToWord();

        Assert.Collection(rtfDocument.RevisionAuthors,
            author => Assert.Equal("Alice", author.Name),
            author => Assert.Equal("Bob", author.Name));
        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Added" && run.RevisionKind == RtfRevisionKind.Inserted && run.RevisionAuthorIndex == 0);
        Assert.Contains(rtfParagraph.Runs, run => run.Text == "Removed" && run.RevisionKind == RtfRevisionKind.Deleted && run.RevisionAuthorIndex == 1);
        Assert.Contains(@"{\*\revtbl{Alice;}{Bob;}}", rtf, StringComparison.Ordinal);
        Assert.Contains(WordPartXml.Document(roundTrip).Body!.Descendants<InsertedRun>(), run => run.Author?.Value == "Alice" && run.InnerText == "Added");
        DeletedRun deletedRun = Assert.Single(WordPartXml.Document(roundTrip).Body!.Descendants<DeletedRun>(), run => run.Author?.Value == "Bob" && run.InnerText == "Removed");
        Assert.Contains(deletedRun.Descendants<DeletedText>(), text => text.Text == "Removed");
        Assert.DoesNotContain(deletedRun.Descendants<Text>(), text => text.Text == "Removed");
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Comments_As_Annotations() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("Comment target");
        paragraph.AddComment("Alice Reviewer", "AR", "Review note");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        using WordDocument roundTrip = RtfDocument.Parse(rtf).Document.ToWord();

        RtfRun run = Assert.Single(Assert.Single(rtfDocument.Paragraphs).Runs);
        Assert.NotNull(run.Note);
        RtfNote note = run.Note!;
        Assert.Equal(RtfNoteKind.Annotation, note.Kind);
        Assert.Equal("Alice Reviewer", note.Author);
        Assert.Equal("Review note", note.ToPlainText());
        Assert.Contains(@"{\*\atnauthor Alice Reviewer}", rtf, StringComparison.Ordinal);
        WordComment comment = Assert.Single(roundTrip.Comments);
        Assert.Equal("Alice Reviewer", comment.Author);
        Assert.Equal("Review note", comment.Text);
    }

    [Fact]
    public void Word_To_Rtf_Bridge_Carries_Rich_Comment_Paragraphs_As_Annotations() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("Comment target");
        paragraph.AddComment("Alice Reviewer", "AR", "placeholder");

        using WordDocument edited = WordPackageXml.EditSavedAndLoad(word, package => {
            Comment comment = Assert.Single(package.MainDocumentPart!.WordprocessingCommentsPart!.Comments!.Elements<Comment>());
            comment.RemoveAllChildren();
            comment.Append(
                new Paragraph(
                    new Run(new Text("First ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                    new Run(new RunProperties(new Bold()), new Text("bold"))),
                new Paragraph(
                    new Run(new RunProperties(new Italic()), new Text("Second"))));
        });

        RtfDocument rtfDocument = edited.ToRtf();

        RtfNote note = Assert.Single(Assert.Single(rtfDocument.Paragraphs).Runs).Note!;
        Assert.Equal(RtfNoteKind.Annotation, note.Kind);
        Assert.Equal("Alice Reviewer", note.Author);
        Assert.Collection(note.Paragraphs,
            first => {
                Assert.Equal("First bold", first.ToPlainText());
                Assert.Contains(first.Runs, run => run.Text == "bold" && run.Bold);
            },
            second => {
                Assert.Equal("Second", second.ToPlainText());
                Assert.Contains(second.Runs, run => run.Text == "Second" && run.Italic);
            });
    }

    [Fact]
    public void Rtf_To_Word_Bridge_Carries_Rich_Annotations_As_Comments() {
        RtfDocument rtfDocument = RtfDocument.Create();
        RtfParagraph paragraph = rtfDocument.AddParagraph();
        RtfRun run = paragraph.AddText("Comment target");
        var note = new RtfNote(RtfNoteKind.Annotation) {
            Author = "Alice Reviewer",
            Created = new DateTime(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc)
        };
        RtfParagraph first = note.AddParagraph("First ");
        first.AddText("bold").Bold();
        RtfParagraph second = note.AddParagraph();
        second.AddText("Second").Italic();
        run.Note(note);

        using WordDocument word = rtfDocument.ToWord();

        WordComment wordComment = Assert.Single(word.Comments);
        Assert.Equal("Alice Reviewer", wordComment.Author);
        Comment comment = Assert.Single(WordPartXml.Comments(word)!.Elements<Comment>());
        List<Paragraph> commentParagraphs = comment.Elements<Paragraph>().ToList();
        Assert.Collection(commentParagraphs,
            firstParagraph => {
                Assert.Equal("First bold", string.Concat(firstParagraph.Descendants<Text>().Select(text => text.Text)));
                Assert.Contains(firstParagraph.Elements<Run>(), item => item.InnerText == "bold" && item.RunProperties?.Bold != null);
            },
            secondParagraph => {
                Assert.Equal("Second", string.Concat(secondParagraph.Descendants<Text>().Select(text => text.Text)));
                Assert.Contains(secondParagraph.Elements<Run>(), item => item.InnerText == "Second" && item.RunProperties?.Italic != null);
            });
    }

    [Fact]
    public void Rtf_To_Word_Keeps_Text_Authors_Dates_And_Anchors_For_Each_Imported_Comment() {
        var expected = new[] {
            (Target: "First target", Author: "Alice Reviewer", Text: "First note", Created: new DateTime(2026, 1, 2, 3, 4, 0)),
            (Target: "Second target", Author: "Bob Editor", Text: "Second note", Created: new DateTime(2026, 2, 3, 4, 5, 0)),
            (Target: "Third target", Author: "Alice Reviewer", Text: "Third note", Created: new DateTime(2026, 3, 4, 5, 6, 0))
        };
        RtfDocument source = RtfDocument.Create();
        foreach (var item in expected) {
            var note = new RtfNote(RtfNoteKind.Annotation) { Author = item.Author, Created = item.Created };
            note.AddParagraph(item.Text);
            source.AddParagraph().AddText(item.Target).Note(note);
        }

        using WordDocument converted = RtfDocument.Parse(source.ToRtf().Value).Document.ToWord();
        using var stream = new MemoryStream();
        converted.Save(stream);
        stream.Position = 0;
        using WordDocument word = WordDocument.Load(stream);

        Dictionary<string, WordComment> commentsById = word.Comments.ToDictionary(comment => comment.Id!, StringComparer.Ordinal);
        Assert.Equal(expected.Length, commentsById.Count);
        List<Paragraph> bodyParagraphs = WordPartXml.Body(word).Elements<Paragraph>()
            .Where(paragraph => paragraph.Descendants<CommentReference>().Any())
            .ToList();
        Assert.Equal(expected.Length, bodyParagraphs.Count);
        for (int index = 0; index < expected.Length; index++) {
            Paragraph paragraph = bodyParagraphs[index];
            string id = Assert.Single(paragraph.Descendants<CommentReference>()).Id!.Value!;
            Assert.Equal(id, Assert.Single(paragraph.Elements<CommentRangeStart>()).Id!.Value);
            Assert.Equal(id, Assert.Single(paragraph.Elements<CommentRangeEnd>()).Id!.Value);
            Assert.Equal(expected[index].Target, string.Concat(paragraph.Descendants<Text>().Select(text => text.Text)));

            WordComment comment = commentsById[id];
            Assert.Equal(expected[index].Text, comment.Text);
            Assert.Equal(expected[index].Author, comment.Author);
            Assert.Equal(expected[index].Created, comment.DateTime);
        }
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Tab_Stops_And_Tab_Text() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("Name");
        paragraph.AddTabStop(OfficeLength.Emus(1440L * 635));
        paragraph.AddTabStop(OfficeLength.Emus(2880L * 635), WordTabAlignment.Right, WordTabLeader.Dot);
        paragraph.AddText("\tAmount");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        using WordDocument roundTrip = RtfDocument.Parse(rtf).Document.ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Equal("Name\tAmount", rtfParagraph.ToPlainText());
        Assert.Collection(rtfParagraph.TabStops,
            tabStop => {
                Assert.Equal(1440, tabStop.PositionTwips);
                Assert.Equal(RtfTabAlignment.Left, tabStop.Alignment);
                Assert.Equal(RtfTabLeader.None, tabStop.Leader);
            },
            tabStop => {
                Assert.Equal(2880, tabStop.PositionTwips);
                Assert.Equal(RtfTabAlignment.Right, tabStop.Alignment);
                Assert.Equal(RtfTabLeader.Dots, tabStop.Leader);
            });
        Assert.Contains(@"\tx1440", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\tldot\tqr\tx2880", rtf, StringComparison.Ordinal);
        Assert.Equal("Name\tAmount", Assert.Single(RtfDocument.Parse(rtf).Document.Paragraphs).ToPlainText());

        WordParagraph roundTripParagraph = Assert.Single(roundTrip.Paragraphs.GroupBy(item => item.ParagraphNode).Select(group => group.First()));
        Assert.Equal(2, roundTripParagraph.TabStops.Count);
        Assert.Equal(OfficeLength.Points(72), roundTripParagraph.TabStops[0].Position);
        Assert.Equal(WordTabAlignment.Right, roundTripParagraph.TabStops[1].Alignment);
        Assert.Equal(WordTabLeader.Dot, roundTripParagraph.TabStops[1].Leader);
    }

    [Fact]
    public void Word_Rtf_Bridge_Carries_Explicit_Breaks() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("Before");
        paragraph.AddBreak();
        paragraph.AddText("Line");
        paragraph.AddBreak(WordBreakType.Page);
        paragraph.AddText("Page");
        paragraph.AddBreak(WordBreakType.Column);
        paragraph.AddText("Column");

        RtfDocument rtfDocument = word.ToRtf();
        string rtf = word.ToRtf().ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        using WordDocument roundTrip = RtfDocument.Parse(rtf).Document.ToWord();

        RtfParagraph rtfParagraph = Assert.Single(rtfDocument.Paragraphs);
        Assert.Contains(rtfParagraph.Inlines, inline => inline is RtfBreak { Kind: RtfBreakKind.Line });
        Assert.Contains(rtfParagraph.Inlines, inline => inline is RtfBreak { Kind: RtfBreakKind.Page });
        Assert.Contains(rtfParagraph.Inlines, inline => inline is RtfBreak { Kind: RtfBreakKind.Column });
        Assert.Equal("Before" + Environment.NewLine + "Line\fPage\vColumn",
            Assert.Single(RtfDocument.Parse(rtf).Document.Paragraphs).ToPlainText());

        IReadOnlyList<WordBreak> breaks = roundTrip.Breaks;
        Assert.Contains(breaks, item => item.BreakType == null);
        Assert.Contains(breaks, item => item.BreakType == WordBreakType.Page);
        Assert.Contains(breaks, item => item.BreakType == WordBreakType.Column);
    }

    [Fact]
    public void Rtf_Word_Bridge_Degrades_Soft_Breaks_To_Closest_Word_Breaks() {
        RtfDocument document = RtfDocument.Create();
        RtfParagraph paragraph = document.AddParagraph("Before");
        paragraph.AddSoftLineBreak();
        paragraph.AddText("SoftLine");
        paragraph.AddSoftPageBreak();
        paragraph.AddText("SoftPage");

        using WordDocument word = document.ToWord();

        IReadOnlyList<WordBreak> breaks = word.Breaks;
        Assert.Contains(breaks, item => item.BreakType == null);
        Assert.Contains(breaks, item => item.BreakType == WordBreakType.Page);
    }


}
