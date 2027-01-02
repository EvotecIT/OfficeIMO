using System;
using System.IO;
using System.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public class WordMergeChangesTests {
    private static readonly byte[] OnePixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    [Fact]
    public void MergeChanges_KeepsBothPeoplesWork() {
        byte[] ancestor = Base();
        byte[] local = Edit(ancestor, document => {
            Find(document, "One").Text = "One, mine";
            Find(document, "Two").AddParagraphAfterSelf().Text = "My paragraph";
            document.Tables[0].Rows[0].Cells[0].Paragraphs[0].Text = "My cell";
            Find(document, "Four").AddFootnote("My note");
        });
        byte[] incoming = Edit(ancestor, document => {
            Find(document, "Three").Remove();
            Find(document, "Five").AddFootnote("Their note");
            Find(document, "Five").AddParagraphAfterSelf().AddImage(OnePixel);
            document.Tables[0].Rows[1].Cells[1].Paragraphs[0].Text = "Their cell";
            WordList list = document.AddList(WordListStyle.Numbered);
            list.AddItem("Their list item");
            Find(document, "Two").AddComment("Their comment", "Ann", "A");
        });

        using WordDocument merged = Open(Merge(ancestor, local, incoming));
        string[] text = merged.Paragraphs.Select(paragraph => paragraph.Text).Where(value => value.Length > 0).Distinct().ToArray();
        Assert.Equal(new[] { "One, mine", "Two", "My paragraph", "Four", "Five", "Six", "Their list item" }, text);
        Assert.Equal("My cell", merged.Tables[0].Rows[0].Cells[0].Paragraphs[0].Text);
        Assert.Equal("Their cell", merged.Tables[0].Rows[1].Cells[1].Paragraphs[0].Text);
        Assert.Equal(new[] { "My note", "Their note" }, merged.Footnotes.Select(note => string.Concat(note.Paragraphs!.Select(paragraph => paragraph.Text)).Trim()).OrderBy(value => value, StringComparer.Ordinal));
        Assert.Equal("Their comment", Assert.Single(merged.Comments).Text);
        Assert.Equal(OnePixel, Assert.Single(merged.Images).ToBytes());
        Assert.Empty(merged.ValidateDocument());

        Same(local, Merge(ancestor, local, ancestor));
        Same(incoming, Merge(ancestor, ancestor, incoming));
        Same(local, Merge(ancestor, local, local));
    }

    [Fact]
    public void MergeChanges_JoinsTheFirstCommentsAndNotesOfTwoReviewers() {
        byte[] ancestor;
        using (WordDocument document = WordDocument.Create()) {
            foreach (string text in new[] { "One", "Two", "Three" }) document.AddParagraph(text);
            ancestor = document.ToBytes();
        }
        byte[] local = Edit(ancestor, document => {
            Find(document, "One").AddComment("Mine", "Ann", "A");
            Find(document, "Three").AddFootnote("My note");
        });
        byte[] incoming = Edit(ancestor, document => {
            Find(document, "Two").AddComment("Theirs", "Ben", "B");
            Find(document, "Two").AddFootnote("Their note");
        });
        using WordDocument merged = Open(Merge(ancestor, local, incoming));
        Assert.Equal(new[] { "Mine", "Theirs" }, merged.Comments.Select(comment => comment.Text).OrderBy(text => text, StringComparer.Ordinal));
        Assert.Equal(new[] { "Their note", "My note" }, merged.Footnotes.Select(note => string.Concat(note.Paragraphs!.Select(paragraph => paragraph.Text)).Trim()));
        Assert.Empty(merged.ValidateDocument());
    }

    [Fact]
    public void MergeChanges_FollowsFarApartChangesInALongTextWithoutIds() {
        byte[] ancestor;
        using (WordDocument document = WordDocument.Create()) {
            for (int index = 0; index < 3000; index++) document.AddParagraph("Paragraph number " + index + " of a long text");
            ancestor = document.ToBytes();
        }
        byte[] local = Edit(ancestor, document => {
            Find(document, "Paragraph number 10 of a long text").Text = "Mine";
            for (int index = 0; index < 100; index++) document.Paragraphs[document.Paragraphs.Count - 1].Remove();
        });
        byte[] incoming = Edit(ancestor, document => Find(document, "Paragraph number 2000 of a long text").Text = "Theirs");
        using WordDocument merged = Open(Merge(ancestor, local, incoming));
        Assert.Equal(("Mine", "Theirs", 2900), (merged.Paragraphs[10].Text, merged.Paragraphs[2000].Text, merged.Paragraphs.Count));
    }

    [Fact]
    public void MergeChanges_ListsEveryConflictAndNamesIt() {
        byte[] ancestor = Base();
        byte[] local = Edit(ancestor, document => {
            Find(document, "One").Text = "Mine";
            Find(document, "Three").Remove();
            Find(document, "Six").AddParagraphAfterSelf().Text = "My ending";
        });
        byte[] incoming = Edit(ancestor, document => {
            Find(document, "One").Text = "Theirs";
            Find(document, "Three").Text = "Three, edited";
            document.Tables[0].Rows[0].Cells[0].Paragraphs[0].Text = "Only theirs";
        });
        OfficeMergeConflict[] conflicts = Assert.Throws<OfficeMergeConflictException>(() => Merge(ancestor, local, incoming)).Conflicts.ToArray();
        Assert.Equal(2, conflicts.Length);
        Assert.Single(conflicts, conflict => (conflict.Location, conflict.Kind, conflict.Ancestor, conflict.Local, conflict.Incoming)
            == ("paragraph 1", OfficeMergeConflictKind.BothChanged, "One", "Mine", "Theirs"));
        Assert.Single(conflicts, conflict => (conflict.Kind, conflict.Ancestor, conflict.Local, conflict.Incoming)
            == (OfficeMergeConflictKind.DeletedAndChanged, "Three", null, "Three, edited"));

        // Two texts at the same place have no order of their own.
        byte[] mine = Edit(ancestor, document => Find(document, "Two").AddParagraphAfterSelf().Text = "Mine"),
            theirs = Edit(ancestor, document => Find(document, "Two").AddParagraphAfterSelf().Text = "Theirs");
        Assert.Equal(("Mine", "Theirs"), Assert.Throws<OfficeMergeConflictException>(() => Merge(ancestor, mine, theirs)).Conflicts
            .Select(conflict => (conflict.Local, conflict.Incoming)).Single());
    }

    [Fact]
    public void MergeChanges_LooksPastTheWayWordSavesTheSameText() {
        byte[] ancestor = Base();
        // Word splits runs by editing session, numbers paragraphs and notes again, and marks the last cursor position.
        byte[] resaved = RewriteDocumentXml(ancestor, xml => System.Text.RegularExpressions.Regex.Replace(xml, "<w:t[^>]*>Four</w:t>", "<w:t>Fo</w:t></w:r><w:proofErr w:type=\"spellStart\"/><w:r><w:t>ur</w:t>"));
        Assert.NotEqual(ancestor, resaved);
        byte[] local = Edit(ancestor, document => Find(document, "Four").Text = "Four, mine");
        using WordDocument merged = Open(Merge(ancestor, local, resaved));
        Assert.Contains(merged.Paragraphs, paragraph => paragraph.Text == "Four, mine");
    }

    private static byte[] Base() {
        using WordDocument document = WordDocument.Create();
        foreach (string text in new[] { "One", "Two", "Three", "Four" }) document.AddParagraph(text);
        document.AddTable(2, 2);
        foreach (string text in new[] { "Five", "Six" }) document.AddParagraph(text);
        return document.ToBytes();
    }

    private static byte[] RewriteDocumentXml(byte[] source, Func<string, string> change) {
        using var stream = new MemoryStream();
        stream.Write(source, 0, source.Length);
        using (var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            System.IO.Compression.ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            string changed = change(xml);
            Assert.NotEqual(xml, changed);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
            writer.Write(changed);
        }
        return stream.ToArray();
    }

    private static WordParagraph Find(WordDocument document, string text) => document.Paragraphs.First(paragraph => paragraph.Text == text);

    private static WordDocument Open(byte[] document) => WordDocument.Load(new MemoryStream(document));

    private static byte[] Edit(byte[] source, Action<WordDocument> edit) {
        using WordDocument document = Open(source);
        edit(document);
        return document.ToBytes();
    }

    private static byte[] Merge(byte[] ancestor, byte[] local, byte[] incoming) {
        using WordDocument start = WordDocument.Load(new MemoryStream(ancestor), new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }), mine = Open(local), theirs = Open(incoming);
        using WordDocument merged = mine.MergeChanges(start, theirs);
        return merged.ToBytes();
    }

    private static void Same(byte[] expected, byte[] actual) {
        using WordDocument left = Open(expected), right = Open(actual);
        Assert.Empty(WordDocumentComparer.Compare(left, right).Findings);
    }
}
